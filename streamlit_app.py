# -*- coding: utf-8 -*-
"""
听力题目生成器 · Streamlit 在线版
- 通道 ①：上传 Word 文档 (.docx)
- 通道 ②：批量上传听力录音（整卷主录音 + 多个分题单放录音）
- 通道 ③：生成并下载 HTML

原程序 generator.py 保持零改动，在独立工作目录中以子进程方式调用。
"""
import os
import re
import shutil
import subprocess
import sys
import time
import uuid
from pathlib import Path

import streamlit as st

ROOT = Path(__file__).resolve().parent
GENERATOR = ROOT / "generator.py"
WORK_ROOT = ROOT / "work"
OUTPUT_NAME = "PEP小学英语上学期期末考试样题.html"
AUDIO_SUBDIR = "听力录音"
MAIN_AUDIO_NAME = "听力录音.mp3"
MAX_DOC_BYTES = 50 * 1024 * 1024
MAX_AUDIO_BYTES = 100 * 1024 * 1024


def safe_name(raw, default="试卷1"):
    name = (raw or default).strip() or default
    name = re.sub(r'[\\/:*?"<>|]', "_", name).strip(" .")
    return name[:80] or default


def session_dir():
    if "exam_sid" not in st.session_state:
        st.session_state["exam_sid"] = "s-" + uuid.uuid4().hex[:16]
    return WORK_ROOT / st.session_state["exam_sid"]


def exam_dir():
    return session_dir() / "题目" / safe_name(st.session_state.get("set_name", "试卷1"))


def required_audio_keys(docx_path):
    """读取 Word 文档中所有【录音链接】键名，便于用户核对音频文件名。"""
    try:
        if str(ROOT) not in sys.path:
            sys.path.insert(0, str(ROOT))
        import generator
        parser = generator.QuestionParser(docx_path)
        parser.parse()
        return sorted(parser.audio_files)
    except Exception:
        return []


def save_uploads():
    """把上传的文件落盘到原程序约定的目录结构。"""
    sdir = session_dir()
    edir = exam_dir()
    adir = edir / AUDIO_SUBDIR
    adir.mkdir(parents=True, exist_ok=True)

    doc = st.session_state.get("doc_upload")
    if doc is not None:
        if doc.size > MAX_DOC_BYTES:
            st.error("文档超过 50MB 上限")
        else:
            for old in edir.glob("*.docx"):
                old.unlink(missing_ok=True)
            (edir / safe_name(doc.name, "paper.docx")).write_bytes(doc.getvalue())

    audios = st.session_state.get(f"audio_upload_{st.session_state.get('audio_version', 0)}") or []
    if audios:
        for a in audios:
            ext = Path(a.name).suffix.lower()
            if ext not in (".mp3", ".wav", ".m4a"):
                st.error(f"{a.name}：仅支持 .mp3 / .wav / .m4a")
                continue
            if a.size > MAX_AUDIO_BYTES:
                st.error(f"{a.name}：超过 100MB 上限")
                continue
            stem = safe_name(Path(a.name).stem, "audio")
            # 整卷主录音固定命名为「听力录音.mp3」（原程序硬编码查找）
            if stem == "听力录音":
                if ext != ".mp3":
                    st.warning(f"{a.name}：整卷主录音建议使用 .mp3，否则原程序可能按 mp3 查找失败")
                dest = adir / MAIN_AUDIO_NAME
            else:
                dest = adir / f"{stem}{ext}"
            dest.write_bytes(a.getvalue())
        st.session_state.pop("gen_result", None)

    return sdir, edir, adir


def generate_html(sdir):
    job_dir = WORK_ROOT / f"job_{uuid.uuid4().hex}"
    try:
        job_dir.mkdir(parents=True, exist_ok=True)
        shutil.copytree(sdir / "题目", job_dir / "题目")
        shutil.copy2(GENERATOR, job_dir / "generator.py")
        proc = subprocess.run(
            [sys.executable, "generator.py"],
            cwd=str(job_dir),
            stdin=subprocess.DEVNULL,  # 跳过原程序的自毁时间交互
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=300,
        )
        out = job_dir / OUTPUT_NAME
        if proc.returncode != 0 or not out.exists():
            return None, (proc.stderr or proc.stdout)[-1000:]
        return out.read_bytes(), None
    except subprocess.TimeoutExpired:
        return None, "生成超时，请压缩音频或检查文档内容后重试"
    finally:
        shutil.rmtree(job_dir, ignore_errors=True)


st.set_page_config(page_title="听力题目生成器", page_icon="🎧", layout="wide")
st.title("🎧 听力题目生成器 · 在线版")
st.caption("两个上传通道（Word 文档 + 多个听力录音） → 一个下载通道（HTML 文件）")

expected_code = os.environ.get("ACCESS_CODE", "").strip()
if expected_code:
    entered = st.text_input("访问码", type="password", placeholder="请输入访问码")
    if entered != expected_code:
        st.info("请输入正确访问码后使用")
        st.stop()

with st.sidebar:
    st.subheader("套题设置")
    set_name = st.text_input("套题名", value="试卷1",
                             help="页面顶部显示的标题，填成与线下文件夹同名即可一致")
    st.session_state["set_name"] = set_name
    st.caption("多套题请填不同套题名，分别上传后再生成。")

col1, col2 = st.columns(2)

with col1:
    st.subheader("通道 ① 上传 Word 文档")
    st.file_uploader("选择 .docx 试题文档（≤50MB，可含图片表格）",
                     type=["docx"], key="doc_upload")
with col2:
    st.subheader("通道 ② 上传听力录音（可多选）")
    st.file_uploader("一次选中全部录音：整卷「听力录音.mp3」+ 所有分题单放录音",
                     type=["mp3", "wav", "m4a"],
                     key=f"audio_upload_{st.session_state.get('audio_version', 0)}",
                     accept_multiple_files=True)
    st.caption("文件名请与线下「听力录音」文件夹里的保持一致；分题音频名需与文档【录音链接】后的名字一致（不含扩展名）。")

sdir, edir, adir = save_uploads()

docs = sorted(f.name for f in edir.glob("*.docx") if not f.name.startswith("~$"))
audios = sorted(f.name for f in adir.iterdir() if f.is_file())

# 显示文档要求的音频键名，并标出缺失项，方便核对
if docs:
    keys = required_audio_keys(edir / docs[0])
    if keys:
        stored = {Path(a).stem for a in audios}
        missing = [k for k in keys if k not in stored]
        st.info("文档【录音链接】要求的音频：" + "、".join(keys)
                + ("　｜　⚠ 尚未上传：" + "、".join(missing) if missing else "　｜　✓ 已全部上传"))

st.info(f"当前套题「{edir.name}」：文档 {docs or '未上传'} ｜ 已存音频 {audios or '无'}")
if audios:
    if st.button("清空已上传的音频"):
        shutil.rmtree(adir, ignore_errors=True)
        adir.mkdir(parents=True, exist_ok=True)
        st.session_state["audio_version"] = st.session_state.get("audio_version", 0) + 1
        st.session_state.pop("gen_result", None)
        st.rerun()

st.divider()
st.subheader("通道 ③ 生成并下载 HTML")

if st.button("生成 HTML", type="primary"):
    if not docs:
        st.error("请先通过通道 ① 上传 Word 文档")
    else:
        with st.spinner("正在生成 HTML，音频较大时可能需要几十秒…"):
            data, err = generate_html(sdir)
        if err:
            st.error(f"生成失败：{err}")
        else:
            st.session_state["gen_result"] = data
            st.success(f"生成成功（{len(data) / 1024:.1f} KB）")

if "gen_result" in st.session_state:
    st.download_button(
        label="⬇ 点击下载 HTML 文件",
        data=st.session_state["gen_result"],
        file_name=f"听力测试_{time.strftime('%Y%m%d_%H%M%S')}.html",
        mime="text/html",
        type="primary",
    )
