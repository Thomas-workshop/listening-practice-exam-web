# -*- coding: utf-8 -*-
"""
听力题目生成器 Web 服务
- 通道 1：POST /api/upload/doc    上传 Word 文档 (.docx)
- 通道 2：POST /api/upload/audio  上传听力录音 (.mp3/.wav/.m4a)
- 通道 3：GET  /api/download/html 生成并下载 HTML

原程序 generator.py 保持零改动，由本服务在独立工作目录中以子进程方式调用。
"""
import os
import re
import shutil
import subprocess
import sys
import time
import uuid
from pathlib import Path

from fastapi import FastAPI, File, Form, Header, HTTPException, UploadFile
from fastapi.responses import FileResponse, JSONResponse
from fastapi.staticfiles import StaticFiles

ROOT = Path(__file__).resolve().parent
GENERATOR = ROOT / "generator.py"
WORK_ROOT = ROOT / "work"
OUTPUT_NAME = "PEP小学英语上学期期末考试样题.html"
AUDIO_SUBDIR = "听力录音"
MAIN_AUDIO_NAME = "听力录音.mp3"

MAX_DOC_BYTES = 50 * 1024 * 1024
MAX_AUDIO_BYTES = 100 * 1024 * 1024
SESSION_TTL_SECONDS = 24 * 3600

app = FastAPI(title="听力题目生成器")
app.mount("/static", StaticFiles(directory=str(ROOT / "static")), name="static")


def _check_access_code(x_access_code: str | None):
    expected = os.environ.get("ACCESS_CODE", "").strip()
    if expected and x_access_code != expected:
        raise HTTPException(status_code=401, detail="访问码错误")


def _check_sid(x_session_id: str | None) -> str:
    sid = (x_session_id or "").strip()
    if not re.fullmatch(r"[A-Za-z0-9_-]{1,64}", sid):
        raise HTTPException(status_code=400, detail="会话 ID 无效，请刷新页面")
    return sid


def _safe_set_name(raw: str | None) -> str:
    name = (raw or "试卷1").strip() or "试卷1"
    name = re.sub(r'[\\/:*?"<>|]', "_", name).strip(" .")
    return name[:60] or "试卷1"


def _safe_filename(raw: str) -> str:
    name = Path(raw or "").name
    name = re.sub(r'[\\/:*?"<>|]', "_", name).strip(" .")
    return name[:120] or "upload.bin"


def _session_dir(sid: str) -> Path:
    return WORK_ROOT / sid


def _exam_dir(sid: str, set_name: str) -> Path:
    return _session_dir(sid) / "题目" / _safe_set_name(set_name)


def _cleanup_expired():
    """清理超过 24 小时未使用的会话目录（仅清理本服务自建的 work 目录）。"""
    if not WORK_ROOT.exists():
        return
    now = time.time()
    for d in WORK_ROOT.iterdir():
        if not d.is_dir():
            continue
        try:
            if now - d.stat().st_mtime > SESSION_TTL_SECONDS:
                shutil.rmtree(d, ignore_errors=True)
        except OSError:
            pass


def _status(sid: str) -> dict:
    base = _session_dir(sid) / "题目"
    sets = []
    if base.exists():
        for sub in sorted(base.iterdir()):
            if not sub.is_dir():
                continue
            docs = [f.name for f in sub.glob("*.docx") if not f.name.startswith("~$")]
            audio_dir = sub / AUDIO_SUBDIR
            audios = [f.name for f in audio_dir.iterdir() if f.is_file()] if audio_dir.exists() else []
            sets.append({"name": sub.name, "docs": docs, "audios": audios})
    return {"sets": sets}


@app.get("/")
async def index():
    return FileResponse(str(ROOT / "static" / "index.html"))


@app.get("/api/status")
async def status(x_session_id: str | None = Header(default=None),
                 x_access_code: str | None = Header(default=None)):
    _check_access_code(x_access_code)
    sid = _check_sid(x_session_id)
    _cleanup_expired()
    return JSONResponse(_status(sid))


@app.post("/api/upload/doc")
async def upload_doc(file: UploadFile = File(...),
                     set_name: str = Form("试卷1"),
                     x_session_id: str | None = Header(default=None),
                     x_access_code: str | None = Header(default=None)):
    """通道 1：上传 Word 文档（.docx）"""
    _check_access_code(x_access_code)
    sid = _check_sid(x_session_id)
    filename = _safe_filename(file.filename or "")
    if not filename.lower().endswith(".docx"):
        raise HTTPException(status_code=400, detail="请上传 .docx 格式的 Word 文档")

    data = await file.read(MAX_DOC_BYTES + 1)
    if len(data) > MAX_DOC_BYTES:
        raise HTTPException(status_code=413, detail="文档超过 50MB 上限")
    if not data:
        raise HTTPException(status_code=400, detail="上传的文档为空")

    exam_dir = _exam_dir(sid, set_name)
    audio_dir = exam_dir / AUDIO_SUBDIR
    audio_dir.mkdir(parents=True, exist_ok=True)
    # 同一套题只保留一份 docx，避免重复上传导致解析到旧文件
    for old in exam_dir.glob("*.docx"):
        old.unlink(missing_ok=True)
    dest = exam_dir / filename
    dest.write_bytes(data)
    return JSONResponse({"ok": True, "channel": "doc", "set": exam_dir.name,
                         "filename": filename, "status": _status(sid)})


@app.post("/api/upload/audio")
async def upload_audio(file: UploadFile = File(...),
                       set_name: str = Form("试卷1"),
                       audio_name: str = Form("听力录音"),
                       x_session_id: str | None = Header(default=None),
                       x_access_code: str | None = Header(default=None)):
    """通道 2：上传听力录音。audio_name=听力录音 时作为整卷主音频，其余按题内音频名匹配。"""
    _check_access_code(x_access_code)
    sid = _check_sid(x_session_id)
    filename = _safe_filename(file.filename or "")
    ext = Path(filename).suffix.lower()
    if ext not in (".mp3", ".wav", ".m4a"):
        raise HTTPException(status_code=400, detail="音频仅支持 .mp3 / .wav / .m4a")

    data = await file.read(MAX_AUDIO_BYTES + 1)
    if len(data) > MAX_AUDIO_BYTES:
        raise HTTPException(status_code=413, detail="音频超过 100MB 上限")
    if not data:
        raise HTTPException(status_code=400, detail="上传的音频为空")

    exam_dir = _exam_dir(sid, set_name)
    audio_dir = exam_dir / AUDIO_SUBDIR
    audio_dir.mkdir(parents=True, exist_ok=True)
    key = _safe_set_name(audio_name)
    # 原程序固定查找「听力录音.mp3」作为整卷主音频
    if key == "听力录音":
        dest = audio_dir / MAIN_AUDIO_NAME
        if ext != ".mp3":
            # 统一按 mp3 命名以匹配原程序；若浏览器无法解码请改传 mp3
            pass
    else:
        dest = audio_dir / f"{key}{ext}"
    dest.write_bytes(data)
    return JSONResponse({"ok": True, "channel": "audio", "set": exam_dir.name,
                         "filename": dest.name, "status": _status(sid)})


@app.get("/api/download/html")
async def download_html(x_session_id: str | None = Header(default=None),
                        x_access_code: str | None = Header(default=None)):
    """通道 3：调用原程序生成 HTML 并提供下载"""
    _check_access_code(x_access_code)
    sid = _check_sid(x_session_id)
    session_dir = _session_dir(sid)
    docs = list((session_dir / "题目").glob("*/*.docx")) if (session_dir / "题目").exists() else []
    if not docs:
        raise HTTPException(status_code=400, detail="请先通过通道 1 上传 Word 文档")

    # 每次生成使用独立的临时工作目录，避免并发请求互相干扰
    job_dir = WORK_ROOT / f"job_{uuid.uuid4().hex}"
    try:
        job_dir.mkdir(parents=True, exist_ok=True)
        shutil.copytree(session_dir / "题目", job_dir / "题目")
        shutil.copy2(GENERATOR, job_dir / "generator.py")

        proc = subprocess.run(
            [sys.executable, "generator.py"],
            cwd=str(job_dir),
            stdin=subprocess.DEVNULL,   # 跳过原程序的自毁时间交互，直接不启用
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=300,
        )
        out_html = job_dir / OUTPUT_NAME
        if proc.returncode != 0 or not out_html.exists():
            tail = (proc.stderr or proc.stdout)[-1000:]
            raise HTTPException(status_code=500, detail=f"生成失败：{tail}")

        # 把结果移出 job_dir 再清理，保证 FileResponse 读取时文件仍存在
        result = session_dir / "last_result.html"
        shutil.copy2(out_html, result)
        return FileResponse(
            path=str(result),
            media_type="text/html; charset=utf-8",
            filename=f"听力测试_{time.strftime('%Y%m%d_%H%M%S')}.html",
        )
    except subprocess.TimeoutExpired:
        raise HTTPException(status_code=504, detail="生成超时，请检查文档内容或稍后重试")
    finally:
        shutil.rmtree(job_dir, ignore_errors=True)


if __name__ == "__main__":
    import uvicorn
    port = int(os.environ.get("PORT", "8000"))
    uvicorn.run(app, host="0.0.0.0", port=port)
