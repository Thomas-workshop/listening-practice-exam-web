# -*- coding: utf-8 -*-
"""
听力题目生成器 · Streamlit 在线版
- 通道 ①：上传 Word 文档 (.docx)
- 通道 ②：上传听力录音 (.mp3/.wav/.m4a)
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
    return name[:60] or default


def session_dir():
    if "exam_sid" not in st.session_state:
        st.session_state["exam_sid"] = "s-" + uuid.uuid4().hex[:16]
    return WORK_ROOT / st.session_state["exam_sid"]


def exam_dir():
    return session_dir() / "题目" / safe_name(st.session_state.get("set_name", "试卷1"))


def save_uploads():
    """把 file_uploader 中的文件落盘到原程序约定的目录结构。"""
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

    audio = st.session_state.get("audio_upload")
    if audio is not None:
        ext = Path(audio.name).suffix.lower()
        if ext not in (".mp3", ".wav", ".m4a"):
            st.error("音频仅支持 .mp3 / .wav / .m4a")
        elif audio.size > MAX_AUDIO_BYTES:
            st.error("音频超过 100MB 上限")
        else:
            key = safe_name(st.session_state.get("audio_key", "听力录音"), "听力录音")
            dest = adir / MAIN_AUDIO_NAME if key == "听力录音" else adir / f"{key}{ext}"
            dest.write_bytes(audio.getvalue())

    # 切换套题名时清理旧提示
    st.session_state.pop("gen_result", None)
    return sdir, edir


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
st.caption("两个上传通道（Word 文档 + 听力录音） → 一个下载通道（HTML 文件）")

expected_code = os.environ.get("ACCESS_CODE", "").strip()
if expected_code:
    entered = st.text_input("访问码", type="password", placeholder="请输入访问码")
    if entered != expected_code:
        st.info("请输入正确访问码后使用")
        st.stop()

with st.sidebar:
    st.subheader("套题设置")
    set_name = st.text_input("套题名", value="试卷1")
    st.session_state["set_name"] = set_name
    st.caption("多套题请填不同套题名，分别上传后再生成。")

col1, col2 = st.columns(2)

with col1:
    st.subheader("通道 ① 上传 Word 文档")
    st.file_uploader("选择 .docx 试题文档（≤50MB，可含图片表格）",
                     type=["docx"], key="doc_upload")
with col2:
    st.subheader("通道 ② 上传听力录音")
    st.file_uploader("选择音频（.mp3 / .wav / .m4a，≤100MB，整卷推荐 mp3）",
                     type=["mp3", "wav", "m4a"], key="audio_upload")
    st.text_input("音频键名", value="听力录音", key="audio_key",
                  help="整卷录音保持「听力录音」；分题音频请填文档【录音链接】中的名称")

sdir, edir = save_uploads()

docs = sorted(f.name for f in edir.glob("*.docx") if not f.name.startswith("~$"))
audios = sorted(f.name for f in (edir / AUDIO_SUBDIR).glob("*") if f.is_file()) if (edir / AUDIO_SUBDIR).exists() else []
st.info(f"当前套题「{edir.name}」：文档 {docs or '未上传'} ｜ 音频 {audios or '未上传'}")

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
