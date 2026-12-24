#-*- coding: utf-8 -*-
"""
听力题目生成器 v9.4.9
- 终极修复：重做按键彻底清空全卷（及题号导航栏）的所有红绿对错标记
- 图片统一强制 2cm×2cm（允许变形）
"""
import sys
import re
import base64
import json
import os
import subprocess
import time
import traceback
from pathlib import Path
from docx import Document
from docx.oxml.ns import qn
from docx.table import Table
from docx.text.paragraph import Paragraph

BASE_DIR = Path("题目")
OUTPUT_FILE = Path("PEP小学英语上学期期末考试样题.html")
AUDIO_SUBDIR_NAME = "听力录音"

NS_W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
NS_A = 'http://schemas.openxmlformats.org/drawingml/2006/main'
NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
NS_V = 'urn:schemas-microsoft-com:vml'

DEL_START_PREFIX = '//__DELDOC_START__'
DEL_END_TAG = '//__DELDOC_END__'
STATUS_FILENAME = 'trial_status.js'
PID_FILENAME = 'trial.pid'
LOG_FILENAME = 'trial_log.txt'
UNIT_SECONDS = {'分钟': 60, '小时': 3600, '天': 86400, '星期': 7*86400, '周': 7*86400, '月': 30*86400, '年': 365*86400}

HIGHLIGHT_MAP = {
    'yellow': 'FFFF00', 'green': '00FF00', 'cyan': '00FFFF', 'magenta': 'FF00FF',
    'blue': '0000FF', 'red': 'FF0000', 'darkBlue': '000080', 'darkCyan': '008080',
    'darkGreen': '008000', 'darkMagenta': '800080', 'darkRed': '800000',
    'darkYellow': '808000', 'darkGray': '808080', 'lightGray': 'C0C0C0',
    'black': '000000', 'white': 'FFFFFF',
}


def _write_pid_file(pid_path):
    try: Path(pid_path).write_text(str(os.getpid()), encoding="utf-8")
    except Exception: pass


def _read_pid_file(pid_path):
    try:
        p = Path(pid_path)
        if not p.exists(): return None
        txt = p.read_text(encoding="utf-8").strip()
        return int(txt) if txt else None
    except Exception: return None


def _is_process_alive(pid):
    if pid is None or pid <= 0: return False
    if os.name == "nt":
        try:
            out = subprocess.check_output(["tasklist", "/FI", f"PID eq {pid}", "/NH"],
                                          stderr=subprocess.DEVNULL, text=True, creationflags=0x08000000)
            return str(pid) in out
        except Exception: return True
    else:
        try:
            os.kill(pid, 0); return True
        except ProcessLookupError: return False
        except PermissionError: return True
        except Exception: return True


def _natural_key(s):
    return [int(p) if p.isdigit() else p.lower() for p in re.split(r'(\d+)', s)]


def _scan_blocks(html_text, doc_type):
    prefix = f'{DEL_START_PREFIX}{doc_type}:'
    blocks = []; idx = 0
    while True:
        start_idx = html_text.find(prefix, idx)
        if start_idx == -1: break
        end_idx = html_text.find(DEL_END_TAG, start_idx)
        if end_idx == -1: break
        end_idx += len(DEL_END_TAG)
        colon_end = start_idx + len(prefix)
        desc_end = html_text.find('__', colon_end)
        desc = html_text[colon_end:desc_end].strip() if desc_end != -1 and desc_end <= end_idx else ''
        blocks.append((start_idx, end_idx, desc)); idx = end_idx
    blocks.sort(key=lambda x: _natural_key(x[2]), reverse=True)
    return blocks


def _count_blocks(html_text, doc_type):
    prefix = f'{DEL_START_PREFIX}{doc_type}:'
    cnt = 0; idx = 0
    while True:
        idx = html_text.find(prefix, idx)
        if idx == -1: break
        cnt += 1; idx += len(prefix)
    return cnt


def _extract_uids_from_block(block_text):
    uids = re.findall(r'uid:"([^"]+)"', block_text)
    if not uids: uids = re.findall(r'uid:&quot;([^&]+)&quot;', block_text)
    return uids


def _write_status_file(status_path, deleted_uids, finished, start_time, total_seconds,
                       next_delete_ts, choice_count=0, op_count=0, last_choice='', last_op=''):
    try:
        payload = {'deleted_uids': deleted_uids, 'finished': bool(finished),
                   'start_time': start_time, 'total_seconds': total_seconds,
                   'next_delete_ts': next_delete_ts, 'now': time.time(),
                   'choice_count': choice_count, 'op_count': op_count,
                   'last_choice': last_choice, 'last_op': last_op,
                   'version': int(time.time() * 1000)}
        js = 'window.__TRIAL_STATUS__ = ' + json.dumps(payload, ensure_ascii=False) + ';\n'
        Path(status_path).write_text(js, encoding='utf-8')
    except Exception: pass


def run_deletion_watcher(delay_secs, interval_secs, html_path, log_path, pid_path,
                         status_path, total_blocks):
    delay_secs = max(0.0, float(delay_secs))
    interval_secs = max(1.0, float(interval_secs))
    log_path = Path(log_path); pid_path = Path(pid_path)
    html_path = Path(html_path); status_path = Path(status_path)
    try: log_path.parent.mkdir(parents=True, exist_ok=True)
    except Exception: pass
    _write_pid_file(pid_path)

    def log(msg):
        try:
            with open(log_path, "a", encoding="utf-8") as f:
                f.write(f"[{time.strftime('%Y-%m-%d %H:%M:%S')}] {msg}\n")
        except Exception: pass

    start_ts = time.time()
    first_ts = start_ts + delay_secs
    total_seconds = delay_secs + total_blocks * interval_secs
    log("=" * 72); log(f"自毁程序启动 PID={os.getpid()}")

    def sleep_until(target_ts):
        while True:
            remain = target_ts - time.time()
            if remain <= 0: return
            try: time.sleep(min(2.0, remain))
            except Exception: time.sleep(1.0)

    all_deleted_uids = []; round_no = 0; finished = False
    choice_count = 0; op_count = 0
    _write_status_file(status_path, all_deleted_uids, False, start_ts, total_seconds,
                       first_ts, 0, 0, '', '')
    try:
        sleep_until(first_ts); target_ts = first_ts
        while True:
            round_no += 1
            if not html_path.exists(): break
            try:
                raw_bytes = html_path.read_bytes(); html_text = raw_bytes.decode("utf-8")
            except Exception: break
            size_before = len(raw_bytes)
            choice_blocks = _scan_blocks(html_text, 'choice')
            op_blocks = _scan_blocks(html_text, 'op')
            round_deleted = []; round_uids = []
            if choice_blocks:
                first_desc = choice_blocks[0][2]
                same_blocks = [b for b in choice_blocks if b[2] == first_desc]
                same_blocks.sort(key=lambda x: x[0], reverse=True)
                for s, e, _ in same_blocks:
                    block_text = html_text[s:e]
                    round_uids.extend(_extract_uids_from_block(block_text))
                    html_text = html_text[:s] + html_text[e:]
                round_deleted.append(('choice', first_desc)); choice_count += 1
            op_blocks_now = _scan_blocks(html_text, 'op')
            if op_blocks_now:
                first_desc = op_blocks_now[0][2]
                same_blocks = [b for b in op_blocks_now if b[2] == first_desc]
                same_blocks.sort(key=lambda x: x[0], reverse=True)
                for s, e, _ in same_blocks:
                    block_text = html_text[s:e]
                    round_uids.extend(_extract_uids_from_block(block_text))
                    html_text = html_text[:s] + html_text[e:]
                round_deleted.append(('op', first_desc)); op_count += 1
            if not round_deleted:
                finished = True
                _write_status_file(status_path, all_deleted_uids, True, start_ts,
                                   total_seconds, 0, choice_count, op_count, '', '')
                break
            seen = set(); dedup = []
            for u in round_uids:
                if u not in seen: seen.add(u); dedup.append(u)
            all_deleted_uids.extend(dedup)
            try:
                new_bytes = html_text.encode("utf-8"); html_path.write_bytes(new_bytes)
            except Exception: break
            c_after = _count_blocks(html_text, 'choice')
            o_after = _count_blocks(html_text, 'op')
            if c_after == 0 and o_after == 0: finished = True
            target_ts += interval_secs
            next_delete_ts = target_ts if not finished else 0
            _write_status_file(status_path, all_deleted_uids, finished, start_ts,
                               total_seconds, next_delete_ts, choice_count, op_count, '', '')
            if finished: break
            sleep_until(target_ts)
    finally:
        if not finished:
            _write_status_file(status_path, all_deleted_uids, True, start_ts,
                               total_seconds, 0, choice_count, op_count, '', '')
        try:
            if pid_path.exists(): pid_path.unlink()
        except Exception: pass


def start_deletion_watcher(delay_secs, interval_secs, html_path, log_path, pid_path,
                           status_path, total_blocks):
    old_pid = _read_pid_file(pid_path)
    if old_pid is not None and _is_process_alive(old_pid):
        print(f"检测到已有自毁进程在运行（PID={old_pid}）")
        return False
    script = Path(__file__).resolve()
    cmd = [sys.executable, str(script), "--watcher",
           str(delay_secs), str(interval_secs),
           str(Path(html_path).resolve()), str(Path(log_path).resolve()),
           str(Path(pid_path).resolve()), str(Path(status_path).resolve()),
           str(int(total_blocks))]
    kwargs = {"stdout": subprocess.DEVNULL, "stderr": subprocess.DEVNULL, "stdin": subprocess.DEVNULL}
    if sys.platform.startswith("win"):
        DETACHED_PROCESS = 0x00000008
        CREATE_NEW_PROCESS_GROUP = 0x00000200
        kwargs["creationflags"] = DETACHED_PROCESS | CREATE_NEW_PROCESS_GROUP
    else:
        kwargs["start_new_session"] = True
    subprocess.Popen(cmd, **kwargs)
    return True


def _parse_duration_input(raw):
    if raw is None: return None
    s = raw.strip()
    if not s: return None
    m = re.match(r'^([\d.]+)\s*(分钟|小时|天|星期|周|月|年)?\s*$', s)
    if not m: return None
    try: value = float(m.group(1))
    except ValueError: return None
    unit = m.group(2) or '分钟'
    if unit not in UNIT_SECONDS or value <= 0: return None
    return value * UNIT_SECONDS[unit]


def _ask_duration(prompt_text):
    try: raw = input(prompt_text)
    except EOFError: return None, None
    s = raw.strip()
    if not s: return None, None
    secs = _parse_duration_input(s)
    if secs is None:
        print(f"  无法解析：{raw!r}，按不启用处理。")
        return None, None
    return secs, s


def _format_seconds(secs):
    if secs < 60: return f"{secs:.0f} 秒"
    if secs < 3600: return f"{secs/60:.2f} 分钟"
    if secs < 86400: return f"{secs/3600:.2f} 小时"
    return f"{secs/86400:.2f} 天"


def image_to_datauri(image_part, ext_hint=None):
    blob = image_part.blob
    content_type = getattr(image_part, 'content_type', '') or ''
    if 'png' in content_type: mime = 'image/png'
    elif 'jpeg' in content_type or 'jpg' in content_type: mime = 'image/jpeg'
    elif 'gif' in content_type: mime = 'image/gif'
    elif 'bmp' in content_type: mime = 'image/bmp'
    elif 'emf' in content_type or 'wmf' in content_type: mime = 'image/png'
    else:
        ext = (ext_hint or '').lower()
        mime = {'.png': 'image/png', '.jpg': 'image/jpeg', '.jpeg': 'image/jpeg',
                '.gif': 'image/gif', '.bmp': 'image/bmp', '.emf': 'image/png',
                '.wmf': 'image/png'}.get(ext, 'image/png')
    return f"data:{mime};base64,{base64.b64encode(blob).decode('ascii')}"


def escape_html(s):
    if not s: return ''
    return s.replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')


def natural_sort_key(path):
    stem = path.stem if hasattr(path, 'stem') else str(path)
    parts = re.split(r'(\d+)', stem)
    return [int(p) if p.isdigit() else p.lower() for p in parts]


def load_audio_as_base64(audio_path):
    if not audio_path or not Path(audio_path).exists(): return None
    with open(audio_path, 'rb') as f: data = f.read()
    ext = Path(audio_path).suffix.lower().lstrip('.')
    mime = {'mp3': 'audio/mpeg', 'wav': 'audio/wav', 'm4a': 'audio/mp4'}.get(ext, 'audio/mpeg')
    return f"data:{mime};base64,{base64.b64encode(data).decode('ascii')}"


def iter_block_items(parent):
    from docx.document import Document as _Doc
    if isinstance(parent, _Doc): parent_elm = parent.element.body
    else: parent_elm = parent._tc
    for child in parent_elm.iterchildren():
        if child.tag == qn('w:p'): yield Paragraph(child, parent)
        elif child.tag == qn('w:tbl'): yield Table(child, parent)


def _read_run_style(run_element):
    style = {}
    rPr = run_element.find(qn('w:rPr'))
    if rPr is None:
        return style
    color_el = rPr.find(qn('w:color'))
    if color_el is not None:
        val = color_el.get(qn('w:val'))
        if val and val.lower() not in ('auto', '000000'):
            style['color'] = '#' + val.upper()
    hl_el = rPr.find(qn('w:highlight'))
    if hl_el is not None:
        val = hl_el.get(qn('w:val'))
        if val and val.lower() != 'none':
            rgb = HIGHLIGHT_MAP.get(val, val.upper() if len(val) == 6 else None)
            if rgb:
                style['bg'] = '#' + rgb
    if 'bg' not in style:
        shd_el = rPr.find(qn('w:shd'))
        if shd_el is not None:
            fill = shd_el.get(qn('w:fill'))
            if fill and fill.lower() not in ('auto', 'ffffff'):
                style['bg'] = '#' + fill.upper()
    return style


def _style_to_css(style):
    if not style: return ''
    parts = []
    if style.get('color'): parts.append(f"color:{style['color']}")
    if style.get('bg'): parts.append(f"background:{style['bg']}")
    return ';'.join(parts)


def _html_with_style(text, style):
    if not text: return ''
    safe = escape_html(text)
    css = _style_to_css(style)
    if not css: return safe
    return f'<span style="{css}">{safe}</span>'


class ParagraphParser:
    def __init__(self, para, part):
        self.para = para
        self.part = part

    def _extract_images_from_element(self, element):
        images = []
        try:
            for drawing in element.findall('.//{%s}drawing' % NS_W):
                for blip in drawing.findall('.//{%s}blip' % NS_A):
                    rid = blip.get('{%s}embed' % NS_R) or blip.get('{%s}link' % NS_R)
                    if rid and rid in self.part.rels:
                        rel = self.part.rels[rid]
                        if "image" in rel.target_ref:
                            try:
                                ext = Path(rel.target_ref).suffix.lower()
                                images.append(image_to_datauri(rel.target_part, ext))
                            except Exception: pass
        except Exception: pass
        try:
            for imagedata in element.findall('.//{%s}imagedata' % NS_V):
                rid = imagedata.get('{%s}id' % NS_R)
                if rid and rid in self.part.rels:
                    rel = self.part.rels[rid]
                    if "image" in rel.target_ref:
                        try:
                            ext = Path(rel.target_ref).suffix.lower()
                            images.append(image_to_datauri(rel.target_part, ext))
                        except Exception: pass
        except Exception: pass
        return images

    def parse(self):
        segments = []; full_text_parts = []
        for child in self.para._element:
            tag = child.tag
            if tag == qn('w:r'):
                style = _read_run_style(child)
                run_text_parts = []
                for sub in child:
                    sub_tag = sub.tag
                    if sub_tag == qn('w:t'):
                        txt = sub.text or ''
                        if txt: run_text_parts.append(txt)
                    elif sub_tag == qn('w:br') or sub_tag == qn('w:cr'):
                        run_text_parts.append('\n')
                    elif sub_tag == qn('w:tab'):
                        run_text_parts.append('\t')
                run_text = ''.join(run_text_parts)
                if run_text:
                    segments.append(('text', run_text, style))
                    full_text_parts.append(run_text)
                imgs = self._extract_images_from_element(child)
                for img in imgs:
                    segments.append(('image', img, {}))
            elif tag == qn('w:hyperlink'):
                for run in child.findall('.//{%s}r' % NS_W):
                    style = _read_run_style(run)
                    run_text_parts = []
                    for sub in run:
                        if sub.tag == qn('w:t'):
                            txt = sub.text or ''
                            if txt: run_text_parts.append(txt)
                    run_text = ''.join(run_text_parts)
                    if run_text:
                        segments.append(('text', run_text, style))
                        full_text_parts.append(run_text)
                    imgs = self._extract_images_from_element(run)
                    for img in imgs:
                        segments.append(('image', img, {}))
        html_parts = []
        for seg in segments:
            seg_type = seg[0]; content = seg[1]
            style = seg[2] if len(seg) > 2 else {}
            if seg_type == 'text':
                html_parts.append(_html_with_style(content, style))
            else:
                # ★ 图片统一 2cm × 2cm，允许变形拉伸
                html_parts.append(f'<div class="img-box" style="width:2cm; height:2cm; display:inline-flex; align-items:center; justify-content:center; border:1px solid #94a3b8; border-radius:4px; margin:4px; overflow:hidden; background:#fff; vertical-align:middle;"><img src="{content}" style="width:2cm !important; height:2cm !important; object-fit:fill !important; margin:0; padding:0; border:none; display:block;"></div>')
        return {
            'text': ''.join(full_text_parts).strip(),
            'raw_text': ''.join(full_text_parts),
            'html': ''.join(html_parts),
            'segments': segments,
            'images': [seg[1] for seg in segments if seg[0] == 'image'],
        }



class QuestionParser:
    def __init__(self, docx_path):
        self.docx_path = Path(docx_path)
        self.doc = Document(docx_path)
        self.title = self._get_title()
        self.sections = []
        self.audio_files = set()

    def _get_title(self):
        for para in self.doc.paragraphs:
            text = para.text.strip()
            if text: return text
        return self.docx_path.stem

    def _parse_all_paragraphs(self):
        result = []
        for block in iter_block_items(self.doc):
            if isinstance(block, Paragraph):
                try:
                    pp = ParagraphParser(block, block.part)
                    info = pp.parse(); info['type'] = 'paragraph'
                    result.append(info)
                except Exception as e:
                    print(f"段落解析失败：{e}")
                    result.append({'type': 'paragraph', 'text': block.text or '',
                                   'raw_text': block.text or '',
                                   'html': escape_html(block.text or ''),
                                   'segments': [('text', block.text or '', {})], 'images': []})
            elif isinstance(block, Table):
                table_info = self._table_to_html_and_text(block)
                result.append({'type': 'table',
                               'text': table_info['text'],
                               'raw_text': table_info['text'],
                               'html': table_info['html'],
                               'segments': [('html', table_info['html'], {})],
                               'images': []})
        return result

    def _table_to_html_and_text(self, table):
        html_rows = []
        text_rows = []
        for row in table.rows:
            cells_html = []
            cells_text = []
            for cell in row.cells:
                cell_html_parts = []
                cell_text_parts = []
                for para in cell.paragraphs:
                    if not para.text.strip(): continue
                    try:
                        pp = ParagraphParser(para, para.part)
                        info = pp.parse()
                        cell_html_parts.append(info['html'])
                        cell_text_parts.append(info['text'])
                    except Exception:
                        cell_html_parts.append(escape_html(para.text))
                        cell_text_parts.append(para.text)
                cells_html.append(f'<td>{"<br>".join(cell_html_parts)}</td>')
                cells_text.append(' '.join(cell_text_parts))
            html_rows.append(f'<tr>{"".join(cells_html)}</tr>')
            text_rows.append(' | '.join(cells_text))
        html = ('<table class="doc-table" border="1" cellpadding="6" cellspacing="0" '
                'style="border-collapse:collapse;width:100%;margin:10px 0;">'
                + ''.join(html_rows) + '</table>')
        return {'html': html, 'text': '\n'.join(text_rows)}

    def parse(self):
        paragraphs = self._parse_all_paragraphs()
        current_section = None
        current_question = None
        pending_analysis = []
        pending_answer = []
        pending_options = {}
        pending_title_imgs = []
        question_title_parts = []
        order_answer_seq = []
        parent_title = ''
        parent_title_html = ''
        _in_analysis_mode = [False]
        _in_answer_mode = [False]
        _analysis_buf = []
        _answer_buf = []

        def flush_question():
            nonlocal pending_analysis, pending_answer, pending_options
            nonlocal pending_title_imgs, question_title_parts
            if current_question is None:
                pending_analysis = []; pending_answer = []
                pending_options = {}; pending_title_imgs = []
                question_title_parts = []
                _analysis_buf.clear(); _answer_buf.clear()
                _in_analysis_mode[0] = False
                _in_answer_mode[0] = False
                return
            current_question['options'] = {}
            for letter in sorted(pending_options.keys()):
                opt = pending_options[letter]
                current_question['options'][letter] = {
                    'text': opt.get('text', ''),
                    'textHtml': opt.get('textHtml', ''),
                    'images': opt.get('images', []),
                }
            text_parts = []; html_parts = []
            for idx, part in enumerate(question_title_parts):
                t = part.get('text', '')
                h = part.get('html', '')
                if not t.strip(): continue
                if idx == 0:
                    text_parts.append(t.strip())
                    html_parts.append(h.strip())
                else:
                    text_parts[-1] += ' ' + t.strip()
                    html_parts[-1] += ' ' + h.strip()
            current_question['title'] = ' '.join(text_parts).strip()
            current_question['title_html'] = ' '.join(html_parts)
            if pending_title_imgs:
                current_question['images'] = pending_title_imgs[:]
            analysis_text_parts = []
            analysis_html_parts = []
            if _analysis_buf:
                analysis_html_parts.extend(_analysis_buf)
                for h in _analysis_buf:
                    t = re.sub(r'<[^>]+>', '', h).strip()
                    if t: analysis_text_parts.append(t)
            if pending_analysis:
                for a in pending_analysis:
                    if a.get('text'): analysis_text_parts.append(a['text'])
                    if a.get('html'): analysis_html_parts.append(a['html'])
            if analysis_text_parts:
                current_question['analysis'] = '<br>'.join(analysis_text_parts)
                current_question['analysis_html'] = '<br>'.join(analysis_html_parts)
            all_answer = []
            if _answer_buf:
                for h in _answer_buf:
                    t = re.sub(r'<[^>]+>', '', h).strip()
                    if t: all_answer.append(t)
            all_answer.extend(pending_answer)
            if not current_question.get('correct'):
                for part in all_answer:
                    m = re.search(r'([A-H√×])', part)
                    if m:
                        current_question['correct'] = m.group(1); break
                if not current_question.get('correct'):
                    for a in analysis_text_parts:
                        m = re.search(r'([A-H√×])', a)
                        if m:
                            current_question['correct'] = m.group(1); break
            pending_analysis = []; pending_answer = []
            pending_options = {}; pending_title_imgs = []
            question_title_parts = []
            _analysis_buf.clear(); _answer_buf.clear()
            _in_analysis_mode[0] = False
            _in_answer_mode[0] = False

        ORDER_TYPES = ('listening_order', 'order', 'order_match', 'listening_short_order')
        NON_SELECT_TYPES = ('non_select_small', 'non_select_synth', 'non_select', 'listening_fill')
        SECTION_LEVEL_ANALYSIS = ('listening_order', 'order', 'order_match',
                                  'listening_short_order', 'non_select_synth', 'listening_fill',
                                  'listening_reading', 'listening_judge',
                                  'judge_reading', 'choice_reading')

        def new_section(title, title_html, sec_type, has_listening=False):
            sec = {
                'index': len(self.sections),
                'title': title, 'title_html': title_html,
                'type': sec_type, 'questions': [],
                'has_listening': has_listening,
                'section_images': [], 'section_tables': [], 'section_intro': '',
                'section_intro_html': '',
                'subheadings': [], 'audio_link': None,
                'analysis': '', 'analysis_html': '',
                '_in_analysis': False,
            }
            self.sections.append(sec)
            return sec

        for p in paragraphs:
            text = p['text']; html = p['html']
            segments = p['segments']; imgs = p['images']
            if not text and not imgs and not html.strip():
                if _in_analysis_mode[0]:
                    _analysis_buf.append('<br>')
                elif _in_answer_mode[0]:
                    _answer_buf.append('<br>')
                continue

            if _in_analysis_mode[0] or _in_answer_mode[0]:
                if _in_analysis_mode[0]:
                    if ('【参考答案】' in text or '【答案】' in text):
                        _in_analysis_mode[0] = False
                        _in_answer_mode[0] = True
                        ans_text = re.sub(r'【(参考答案|答案)】', '', text).strip()
                        if ans_text:
                            _answer_buf.append(escape_html(ans_text))
                        continue
                    if re.match(r'^\d+\s*[、．.、]', text):
                        _in_analysis_mode[0] = False
                    elif re.match(r'^[一二三四五六七八九十]+\s*[、．.]', text):
                        _in_analysis_mode[0] = False
                    elif re.match(r'^[（(][一二三四五六七八九十]+[）)]', text):
                        _in_analysis_mode[0] = False
                    elif '【录音链接】' in text:
                        _in_analysis_mode[0] = False
                    else:
                        _analysis_buf.append(html if html.strip() else escape_html(text))
                        continue
                if _in_answer_mode[0]:
                    if '【解析】' in text:
                        _in_answer_mode[0] = False
                        _in_analysis_mode[0] = True
                        analysis_text = text.split('【解析】', 1)[1].strip()
                        if analysis_text:
                            html_after = html.split('【解析】', 1)[1].strip() if '【解析】' in html else ''
                            _analysis_buf.append(html_after if html_after else escape_html(analysis_text))
                        continue
                    if re.match(r'^\d+\s*[、．.、]', text):
                        _in_answer_mode[0] = False
                    elif re.match(r'^[一二三四五六七八九十]+\s*[、．.]', text):
                        _in_answer_mode[0] = False
                    elif re.match(r'^[（(][一二三四五六七八九十]+[）)]', text):
                        _in_answer_mode[0] = False
                    elif '【录音链接】' in text:
                        _in_answer_mode[0] = False
                    else:
                        _answer_buf.append(html if html.strip() else escape_html(text))
                        continue

            section_match = re.match(r'^([一二三四五六七八九十]+)\s*[、．.]', text)
            if section_match:
                flush_question(); current_question = None
                order_answer_seq = []
                clean_title = re.sub(r'【[^】]*】', '', text).strip()
                clean_title = re.sub(r'\s+', ' ', clean_title)
                clean_html = re.sub(r'【[^】]*】', '', html)
                parent_title = clean_title
                parent_title_html = clean_html
                current_section = new_section(clean_title, clean_html,
                                              self._detect_section_type(text),
                                              has_listening=('【听力】' in text) or ('听力' in text))
                continue

            sub_match = re.match(r'^[（(]([一二三四五六七八九十]+)[）)]', text)
            if sub_match and current_section is not None:
                flush_question(); current_question = None
                sub_type = current_section['type']
                if '【判断】' in text and '【阅读】' in text: sub_type = 'judge_reading'
                elif '【选择】' in text and '【阅读】' in text: sub_type = 'choice_reading'
                elif '【选择】' in text: sub_type = 'choice'
                elif '【听力】' in text and '【选择】' in text: sub_type = 'listening_choice'
                elif '【听力】' in text and '【排序】' in text: sub_type = 'listening_order'
                elif '【排序】' in text: sub_type = 'order'
                elif '【非选】' in text and '【小题】' in text: sub_type = 'non_select_small'
                elif '【非选】' in text and '【综合】' in text: sub_type = 'non_select_synth'
                elif '【非选】' in text: sub_type = 'non_select'
                clean_sub = re.sub(r'【[^】]*】', '', text).strip()
                clean_sub_html = re.sub(r'【[^】]*】', '', html).strip()
                current_section = new_section(clean_sub, clean_sub_html, sub_type,
                                              has_listening=('【听力】' in text))
                current_section['parent_title'] = parent_title
                current_section['parent_title_html'] = parent_title_html
                continue

            # ★★★ 关键：SECTION_LEVEL_ANALYSIS 全部支持累积（含 non_select_synth 等）
            if (current_section is not None
                    and current_section['type'] in SECTION_LEVEL_ANALYSIS
                    and current_section.get('_in_analysis')):
                if ('【参考答案】' not in text and '【答案】' not in text
                        and '【录音链接】' not in text):
                    if html.strip():
                        prev_h = current_section.get('analysis_html', '') or ''
                        current_section['analysis_html'] = prev_h + ('<br>' + html if prev_h else html)
                        prev_t = current_section.get('analysis', '') or ''
                        current_section['analysis'] = prev_t + ('\n' + text if prev_t else text)
                    continue

            if current_section is not None and current_section['type'] in ORDER_TYPES:
                order_match = re.match(r'^(\d+)\s*[、．.、]\s*([A-H\s]+)\s*$', text)
                if order_match:
                    q_num = int(order_match.group(1))
                    letters_str = order_match.group(2)
                    letters = re.findall(r'[A-H]', letters_str)
                    if len(letters) >= 2:
                        already = any(q['id'] == q_num for q in current_section['questions'])
                        if already: continue
                        flush_question()
                        current_question = {'id': q_num, 'section_index': current_section['index'],
                                            'title': '', 'title_html': '', 'options': {},
                                            'correct': '', 'analysis': '', 'analysis_html': '',
                                            'audio_link': None, 'images': []}
                        for letter in letters:
                            current_question['options'][letter] = {'text': '', 'textHtml': '', 'images': []}
                        current_section['questions'].append(current_question)
                        current_question['title'] = f"{q_num}."
                        current_question['title_html'] = f"{q_num}."
                        continue

            question_match = re.match(r'^(\d+)\s*[、．.、]\s*', text)
            is_non_select = (current_section is not None
                             and current_section['type'] in NON_SELECT_TYPES)
            if (not question_match and is_non_select):
                m_fb = re.match(r'^\s*(\d+)\s*[.．、,，:：]', text)
                if m_fb:
                    question_match = m_fb
                elif text.strip() and imgs:
                    if current_section['questions']:
                        last_id = current_section['questions'][-1]['id']
                        next_id = last_id + 1
                    else:
                        next_id = 51
                    flush_question()
                    current_question = {'id': next_id, 'section_index': current_section['index'],
                                        'title': '', 'title_html': '', 'options': {},
                                        'correct': '', 'analysis': '', 'analysis_html': '',
                                        'audio_link': None, 'images': []}
                    current_section['questions'].append(current_question)
                    title_clean = text.strip()
                    question_title_parts.append({'text': f"{next_id}. {title_clean}",
                                                 'html': f"{next_id}. {html}",
                                                 'is_num': True})
                    for img in imgs:
                        if img not in pending_title_imgs:
                            pending_title_imgs.append(img)
                    continue

            if (question_match and current_section is not None
                    and current_section['type'] not in ORDER_TYPES):
                flush_question()
                q_num = int(question_match.group(1))
                current_question = {'id': q_num, 'section_index': current_section['index'],
                                    'title': '', 'title_html': '', 'options': {},
                                    'correct': '', 'analysis': '', 'analysis_html': '',
                                    'audio_link': None, 'images': []}
                current_section['questions'].append(current_question)

                if is_non_select:
                    title_clean = re.sub(r'^\s*\d+\s*[.．、,，:：]\s*', '', text).strip()
                    if title_clean:
                        question_title_parts.append({'text': f"{q_num}. {title_clean}",
                                                     'html': f"{q_num}. {html}",
                                                     'is_num': True})
                    else:
                        question_title_parts.append({'text': f"{q_num}.",
                                                     'html': f"{q_num}.", 'is_num': True})
                    for img in imgs:
                        if img not in pending_title_imgs:
                            pending_title_imgs.append(img)
                    continue

                title_segs = self._split_title_and_options(segments, pending_options)
                first_text_added = False
                for item in title_segs['title_segments']:
                    s_type, s_content, s_style = item[0], item[1], (item[2] if len(item) > 2 else {})
                    if s_type == 'text':
                        t = re.sub(r'【[^】]*】', '', s_content).strip()
                        if not t: continue
                        t_html = _html_with_style(t, s_style)
                        if not first_text_added:
                            m2 = re.match(r'^(\d+)\s*[、．.、]\s*(.*)', t)
                            if m2:
                                num_part = m2.group(1) + '.'
                                rest = m2.group(2).strip()
                                question_title_parts.append({'text': num_part, 'html': num_part, 'is_num': True})
                                if rest:
                                    rest_html = _html_with_style(rest, s_style)
                                    question_title_parts.append({'text': rest, 'html': rest_html, 'is_num': False})
                            else:
                                question_title_parts.append({'text': t, 'html': t_html, 'is_num': False})
                            first_text_added = True
                        else:
                            question_title_parts.append({'text': t, 'html': t_html, 'is_num': False})
                    elif s_type == 'image':
                        pending_title_imgs.append(s_content)
                for img in title_segs['extra_images']:
                    if img not in pending_title_imgs: pending_title_imgs.append(img)
                continue

            if p['type'] == 'table' and current_section is not None:
                current_section['section_tables'].append(html)
                continue

            audio_match = re.search(r'【录音链接】\s*(\S+)', text)
            if audio_match:
                audio_name = audio_match.group(1).strip()
                SECTION_PAGE_TYPES = ('listening_order', 'listening_short_order',
                                      'listening_reading', 'listening_judge',
                                      'listening_fill', 'non_select_synth',
                                      'order', 'order_match')
                if (current_section is not None
                        and current_section['type'] in SECTION_PAGE_TYPES):
                    current_section['audio_link'] = audio_name
                elif current_question is not None:
                    current_question['audio_link'] = audio_name
                elif current_section is not None:
                    current_section['audio_link'] = audio_name
                self.audio_files.add(audio_name)
                continue

            if '【解析】' in text:
                section_type = current_section['type'] if current_section else None
                if section_type in SECTION_LEVEL_ANALYSIS:
                    clean_html = html.replace('【解析】', '').strip()
                    prev_h = current_section.get('analysis_html', '') or ''
                    if clean_html:
                        current_section['analysis_html'] = prev_h + ('<br>' + clean_html if prev_h else clean_html)
                    prev_t = current_section.get('analysis', '') or ''
                    clean_text = text.replace('【解析】', '').strip()
                    if clean_text:
                        current_section['analysis'] = prev_t + ('\n' + clean_text if prev_t else clean_text)
                    current_section['_in_analysis'] = True
                else:
                    analysis_text = text.split('【解析】', 1)[1].strip()
                    if analysis_text:
                        html_after = html.split('【解析】', 1)[1].strip() if '【解析】' in html else ''
                        _analysis_buf.append(html_after if html_after else escape_html(analysis_text))
                    _in_analysis_mode[0] = True
                continue

            if '【参考答案】' in text or '【答案】' in text:
                ans_text = re.sub(r'【(参考答案|答案)】', '', text).strip()
                section_type = current_section['type'] if current_section else None
                
                # 排序题（带字母顺序）
                if current_section and current_section['type'] in ORDER_TYPES:
                    letters = re.findall(r'[A-H]', ans_text)
                    if letters:
                        order_answer_seq = letters
                        for i, q in enumerate(current_section['questions']):
                            if i < len(letters): q['correct'] = letters[i]
                            
                # 判断题（带对错）
                elif current_section and current_section['type'] in ('judge_reading', 'listening_judge'):
                    chars = re.findall(r'[√×✓✗]', ans_text)
                    if chars and current_question is not None:
                        current_question['correct'] = chars[0]
                        
                # 普通选择题（带字母）
                else:
                    m = re.search(r'([A-H√×])', ans_text)
                    if m and current_question is not None and not current_question.get('correct'):
                        current_question['correct'] = m.group(1)
                        
                if section_type not in SECTION_LEVEL_ANALYSIS:
                    if ans_text:
                        _answer_buf.append(escape_html(ans_text))
                    _in_answer_mode[0] = True
                    _in_analysis_mode[0] = False
                continue

            if current_section is not None and current_question is None:
                if imgs:
                    for img in imgs:
                        if img not in current_section['section_images']:
                            current_section['section_images'].append(img)
                if text.strip() and not imgs and not re.match(r'^[（(][一二三四五六七八九十]+[）)]', text):
                    current_section['section_intro'] += (text if text else '')
                    current_section['section_intro_html'] += (html if html else escape_html(text))
                continue

            if current_question is not None:
                if is_non_select:
                    if text:
                        clean_text = re.sub(r'【[^】]*】', '', text).strip()
                        if clean_text:
                            question_title_parts.append({'text': clean_text, 'html': html, 'is_num': False})
                    for img in imgs:
                        if img not in pending_title_imgs:
                            pending_title_imgs.append(img)
                    continue

                standalone_opt = self._try_parse_standalone_option(text, imgs, pending_options)
                if standalone_opt:
                    continue

                split_result = self._split_title_and_options(segments, pending_options)
                if split_result['has_options']:
                    for item in split_result['title_segments']:
                        s_type, s_content, s_style = item[0], item[1], (item[2] if len(item) > 2 else {})
                        if s_type == 'text':
                            t = re.sub(r'【[^】]*】', '', s_content).strip()
                            if t:
                                question_title_parts.append({'text': t, 'html': _html_with_style(t, s_style), 'is_num': False})
                        elif s_type == 'image':
                            if s_content not in pending_title_imgs: pending_title_imgs.append(s_content)
                    for img in split_result['extra_images']:
                        if img not in pending_title_imgs: pending_title_imgs.append(img)
                else:
                    if text:
                        clean_text = re.sub(r'【[^】]*】', '', text).strip()
                        if clean_text:
                            question_title_parts.append({'text': clean_text, 'html': html, 'is_num': False})
                    for img in imgs:
                        if img not in pending_title_imgs: pending_title_imgs.append(img)
                continue

        flush_question()

        if order_answer_seq:
            for sec in self.sections:
                if sec['type'] in ORDER_TYPES:
                    for i, q in enumerate(sec['questions']):
                        if i < len(order_answer_seq): q['correct'] = order_answer_seq[i]

        return self.title, self.sections

    def _try_parse_standalone_option(self, text, imgs, pending_options):
        if not text or not text.strip():
            return False
        s = text.lstrip()
        if not s: return False
        letter_count = len(re.findall(r'[A-H]', s))
        if letter_count >= 2: return False
        m = re.match(r'^([A-H])\s*[、．.\uFF0E：:]\s*(.*)$', s)
        if m:
            letter = m.group(1); content = m.group(2).strip()
            if letter in pending_options:
                if content:
                    prev = pending_options[letter].get('text', '')
                    pending_options[letter]['text'] = (prev + ' ' + content).strip() if prev else content
                    prev_h = pending_options[letter].get('textHtml', '')
                    pending_options[letter]['textHtml'] = (prev_h + ' ' + escape_html(content)).strip() if prev_h else escape_html(content)
                if imgs:
                    pending_options[letter].setdefault('images', []).extend(imgs)
            else:
                pending_options[letter] = {'text': content, 'textHtml': escape_html(content),
                                            'images': list(imgs) if imgs else []}
            return True
        if s[0] in '、．.\uFF0E：:':
            if not pending_options: return False
            letters = sorted(pending_options.keys())
            last_letter = letters[-1]
            if last_letter < 'H':
                next_letter = chr(ord(last_letter) + 1)
                content = s[1:].strip()
                if next_letter not in pending_options:
                    pending_options[next_letter] = {'text': content, 'textHtml': escape_html(content),
                                                     'images': list(imgs) if imgs else []}
                return True
        m2 = re.match(r'^([A-H])\s+(.+)$', s)
        if m2:
            letter = m2.group(1); content = m2.group(2).strip()
            if letter in pending_options:
                if content:
                    prev = pending_options[letter].get('text', '')
                    pending_options[letter]['text'] = (prev + ' ' + content).strip() if prev else content
                    prev_h = pending_options[letter].get('textHtml', '')
                    pending_options[letter]['textHtml'] = (prev_h + ' ' + escape_html(content)).strip() if prev_h else escape_html(content)
                if imgs:
                    pending_options[letter].setdefault('images', []).extend(imgs)
            else:
                pending_options[letter] = {'text': content, 'textHtml': escape_html(content),
                                            'images': list(imgs) if imgs else []}
            return True
        return False

    def _split_title_and_options(self, segments, pending_options):
        if not segments:
            return {'title_segments': [], 'extra_images': [], 'has_options': False}
        text_items = []
        all_images = []
        for seg in segments:
            seg_type = seg[0]; content = seg[1]
            style = seg[2] if len(seg) > 2 else {}
            if seg_type == 'text':
                text_items.append((content, style))
            else:
                all_images.append(content)
        all_text = ''.join(t for t, _ in text_items)
        pattern = re.compile(r'([A-H])\s*[、．.\uFF0E：:]\s*')
        matches = list(pattern.finditer(all_text))
        if len(matches) < 2:
            pattern2 = re.compile(r'(?<![A-Za-z])([A-H])\s+(?=\S)')
            matches2 = list(pattern2.finditer(all_text))
            if len(matches2) >= 2 and len(matches2) > len(matches):
                matches = matches2; pattern = pattern2
        if not matches:
            return {'title_segments': list(segments), 'extra_images': [], 'has_options': False}
        is_option_line = len(matches) >= 2
        if len(matches) == 1:
            m = matches[0]
            content_after = all_text[m.end():].strip()
            if len(content_after) <= 30: is_option_line = True
        if not is_option_line:
            return {'title_segments': list(segments), 'extra_images': [], 'has_options': False}
        first_letter_pos = matches[0].start()
        title_items = []
        option_items = []
        cursor = 0
        for content, style in text_items:
            end = cursor + len(content)
            if end <= first_letter_pos:
                title_items.append((content, style))
            elif cursor >= first_letter_pos:
                option_items.append((content, style))
            else:
                split_at = first_letter_pos - cursor
                tp = content[:split_at]; op = content[split_at:]
                if tp: title_items.append((tp, style))
                if op: option_items.append((op, style))
            cursor = end
        self._assign_options_from_items(option_items, all_images, pending_options)
        title_segments = [('text', t, s) for t, s in title_items]
        return {'title_segments': title_segments, 'extra_images': [], 'has_options': True}

    def _assign_options_from_items(self, option_items, all_images, pending_options):
        if not option_items:
            return
        all_text = ''.join(t for t, _ in option_items)
        char_styles = []
        for content, style in option_items:
            for _ in content:
                char_styles.append(style)
        pattern = re.compile(r'([A-H])\s*[、．.\uFF0E：:]\s*')
        matches = list(pattern.finditer(all_text))
        if len(matches) < 2:
            pattern2 = re.compile(r'(?<![A-Za-z])([A-H])\s+(?=\S)')
            matches2 = list(pattern2.finditer(all_text))
            if len(matches2) >= 2 and len(matches2) > len(matches):
                matches = matches2; pattern = pattern2
        if not matches: return
        for i, m in enumerate(matches):
            letter = m.group(1)
            start = m.end()
            end = matches[i + 1].start() if i + 1 < len(matches) else len(all_text)
            content = all_text[start:end]
            style = char_styles[start] if start < len(char_styles) else {}
            stripped = content.strip()
            if letter not in pending_options:
                pending_options[letter] = {'text': '', 'textHtml': '', 'images': []}
            if stripped:
                prev = pending_options[letter].get('text', '')
                pending_options[letter]['text'] = (prev + ' ' + stripped).strip() if prev else stripped
                prev_h = pending_options[letter].get('textHtml', '')
                new_h = _html_with_style(stripped, style)
                pending_options[letter]['textHtml'] = (prev_h + ' ' + new_h).strip() if prev_h else new_h
        if all_images:
            letters_in_order = [m.group(1) for m in matches]
            n = len(letters_in_order)
            if len(all_images) == n:
                for letter, img in zip(letters_in_order, all_images):
                    pending_options.setdefault(letter, {'text': '', 'textHtml': '', 'images': []})
                    pending_options[letter].setdefault('images', []).append(img)
            else:
                for i, img in enumerate(all_images):
                    letter = letters_in_order[i % n]
                    pending_options.setdefault(letter, {'text': '', 'textHtml': '', 'images': []})
                    pending_options[letter].setdefault('images', []).append(img)

    def _detect_section_type(self, text):
        if '【听力】' in text and '【短文排序】' in text: return 'listening_short_order'
        if '【听力】' in text and '【短文理解】' in text: return 'listening_reading'
        if '【听力】' in text and '【短文判断】' in text: return 'listening_judge'
        if '【听力】' in text and '【短文填空】' in text: return 'listening_fill'
        if '【听力】' in text and '【选择】' in text: return 'listening_choice'
        if '【听力】' in text and '【排序】' in text: return 'listening_order'
        if '【听力】' in text: return 'listening'
        if '【判断】' in text and '【阅读】' in text: return 'judge_reading'
        if '【选择】' in text and '【阅读】' in text: return 'choice_reading'
        if '【选择】' in text: return 'choice'
        if '【排序】' in text and '【配对】' in text: return 'order_match'
        if '【排序】' in text: return 'order'
        if '【非选】' in text and '【小题】' in text: return 'non_select_small'
        if '【非选】' in text and '【综合】' in text: return 'non_select_synth'
        if '【非选】' in text: return 'non_select'
        return 'general'



def _get_label(title, parent_title):
    sub = ''
    m_sub = re.match(r'^[（(]([一二三四五六七八九十]+)[）)]', title or '')
    if m_sub:
        sub = m_sub.group(1)
    cn = ''
    m = re.match(r'^([一二三四五六七八九十]+)', title or '')
    if m:
        cn = m.group(1)
    else:
        m = re.match(r'^([一二三四五六七八九十]+)', parent_title or '')
        if m:
            cn = m.group(1)
    if cn and sub:
        return f"{cn}({sub})"
    if cn:
        return cn
    return ''


def build_exam_set_data(sections, audio_base64):
    sections_data = []
    questions_data = []
    ORDER_TYPES = ('listening_order', 'order', 'order_match', 'listening_short_order')
    SAME_PAGE_TYPES = ('judge_reading', 'choice_reading',
                       'non_select_synth', 'non_select_small', 'non_select',
                       'listening_reading', 'listening_judge', 'listening_fill')

    for sec in sections:
        sec_type = sec['type']
        parent_title = sec.get('parent_title', '')
        parent_title_html = sec.get('parent_title_html', '')

        if sec_type in ORDER_TYPES:
            first_q = sec['questions'][0] if sec['questions'] else None
            if first_q:
                order_questions = []
                for q in sec['questions']:
                    order_questions.append({
                        'id': q['id'],
                        'options': {l: {'text': '', 'textHtml': '', 'images': []} for l in sorted(q['options'].keys())},
                        'correct': q['correct'],
                    })
                ids = [q['id'] for q in sec['questions']]
                rng = f"{min(ids)}-{max(ids)}" if ids else str(first_q['id'])
                label = _get_label(sec['title'], parent_title)
                display_label = label if label else rng
                questions_data.append({
                    'id': first_q['id'], 'displayLabel': display_label,
                    'sectionIndex': sec['index'], 'sectionType': sec_type,
                    'sectionTitle': sec['title'], 'sectionTitleHtml': sec['title_html'],
                    'parentTitle': parent_title, 'parentTitleHtml': parent_title_html,
                    'title': '', 'titleHtml': '',
                    'options': {}, 'correct': '', 'analysis': '', 'analysisHtml': '',
                    'audioLink': sec.get('audio_link'), 'images': [],
                    'orderQuestions': order_questions,
                    'isSectionPage': True,
                    'sectionImages': sec.get('section_images', []),
                    'sectionTables': sec.get('section_tables', []),
                    'sectionIntro': sec.get('section_intro', ''),
                    'sectionIntroHtml': sec.get('section_intro_html', ''),
                    'subheadings': sec.get('subheadings', []),
                    'sectionAnalysis': sec.get('analysis', ''),
                    'sectionAnalysisHtml': sec.get('analysis_html', ''),
                })
        elif sec_type in SAME_PAGE_TYPES:
            page_questions = []
            for q in sec['questions']:
                opts = {}
                if sec_type in ('judge_reading', 'listening_judge'):
                    opts = {'√': {'text': '正确', 'textHtml': '正确', 'images': []},
                            '×': {'text': '错误', 'textHtml': '错误', 'images': []}}
                else:
                    for letter in sorted(q['options'].keys()):
                        opt = q['options'][letter]
                        if isinstance(opt, dict):
                            opts[letter] = {
                                'text': opt.get('text', ''),
                                'textHtml': opt.get('textHtml', opt.get('text', '')),
                                'images': opt.get('images', []),
                            }
                        else:
                            opts[letter] = {'text': str(opt), 'textHtml': str(opt), 'images': []}
                page_questions.append({
                    'id': q['id'], 'title': q.get('title', ''),
                    'titleHtml': q.get('title_html', ''),
                    'options': opts, 'correct': q.get('correct', ''),
                    'images': q.get('images', []),
                    'analysis': q.get('analysis', ''),
                    'analysisHtml': q.get('analysis_html', ''),
                })
            ids = [q['id'] for q in sec['questions']]
            label = _get_label(sec['title'], parent_title)
            if label:
                display_label = label
            elif ids:
                display_label = f"{min(ids)}-{max(ids)}" if len(ids) > 1 else str(ids[0])
            else:
                display_label = '本大题'
            if not page_questions:
                if sec_type in ('non_select_small', 'non_select_synth', 'non_select',
                                'listening_reading', 'listening_judge', 'listening_fill'):
                    page_questions.append({
                        'id': sec['index'] * 100 + 1,
                        'title': '', 'titleHtml': '',
                        'options': {}, 'correct': '', 'images': [],
                        'analysis': sec.get('analysis', ''),
                        'analysisHtml': sec.get('analysis_html', ''),
                    })
                else:
                    continue
            questions_data.append({
                'id': page_questions[0]['id'], 'displayLabel': display_label,
                'sectionIndex': sec['index'], 'sectionType': sec_type,
                'sectionTitle': sec['title'], 'sectionTitleHtml': sec['title_html'],
                'parentTitle': parent_title, 'parentTitleHtml': parent_title_html,
                'title': '', 'titleHtml': '',
                'options': {}, 'correct': '',
                'analysis': '',
                'analysisHtml': '',
                'audioLink': sec.get('audio_link'), 'images': [],
                'orderQuestions': page_questions,
                'isSectionPage': True,
                'sectionImages': sec.get('section_images', []),
                'sectionTables': sec.get('section_tables', []),
                'sectionIntro': sec.get('section_intro', ''),
                'sectionIntroHtml': sec.get('section_intro_html', ''),
                'subheadings': sec.get('subheadings', []),
                'sectionAnalysis': sec.get('analysis', ''),
                'sectionAnalysisHtml': sec.get('analysis_html', ''),
            })
        else:
            for q in sec['questions']:
                options_out = {}
                for letter in sorted(q['options'].keys()):
                    opt = q['options'][letter]
                    if isinstance(opt, dict):
                        options_out[letter] = {
                            'text': opt.get('text', ''),
                            'textHtml': opt.get('textHtml', opt.get('text', '')),
                            'images': opt.get('images', []),
                        }
                    else:
                        options_out[letter] = {'text': str(opt), 'textHtml': str(opt), 'images': []}
                questions_data.append({
                    'id': q['id'], 'displayLabel': str(q['id']),
                    'sectionIndex': sec['index'], 'sectionType': sec_type,
                    'sectionTitle': sec['title'], 'sectionTitleHtml': sec['title_html'],
                    'parentTitle': parent_title, 'parentTitleHtml': parent_title_html,
                    'title': q.get('title', ''), 'titleHtml': q.get('title_html', ''),
                    'options': options_out, 'correct': q.get('correct', ''),
                    'analysis': q.get('analysis', ''),
                    'analysisHtml': q.get('analysis_html', ''),
                    'audioLink': q.get('audio_link'), 'images': q.get('images', []),
                    'isSectionPage': False,
                })

        sections_data.append({
            'index': sec['index'], 'title': sec['title'], 'titleHtml': sec['title_html'],
            'type': sec_type, 'hasListening': sec.get('has_listening', False),
            'questionCount': len(sec['questions']), 'audioLink': sec.get('audio_link'),
            'analysis': sec.get('analysis', ''),
        })

    return {'sections': sections_data, 'questions': questions_data, 'audioMap': audio_base64}


def scan_exam_sets(base_dir):
    base_dir = Path(base_dir)
    if not base_dir.exists(): return []
    exam_sets = []
    for sub in sorted([d for d in base_dir.iterdir() if d.is_dir()], key=natural_sort_key):
        docx_files = sorted([f for f in sub.glob("*.docx") if not f.name.startswith("~$")], key=natural_sort_key)
        if not docx_files: continue
        exam_sets.append({'name': sub.name, 'docx_path': docx_files[0],
                          'audio_dir': (sub / AUDIO_SUBDIR_NAME) if (sub / AUDIO_SUBDIR_NAME).exists() else None})
    return exam_sets


def parse_one_exam_set(exam_set):
    docx_path = exam_set['docx_path']; audio_dir = exam_set['audio_dir']
    print(f"\n解析「{exam_set['name']}」：{docx_path.name}")
    parser = QuestionParser(docx_path)
    title, sections = parser.parse()
    print(f"   标题：{title}")
    print(f"   大题：{len(sections)} 个")
    for sec in sections:
        print(f"   - [{sec['type']}] {sec['title'][:50]} ({len(sec['questions'])} 小题)  audio={sec.get('audio_link')}")
    audio_base64 = {}
    if audio_dir:
        listen_all = audio_dir / "听力录音.mp3"
        if listen_all.exists():
            audio_base64['听力录音'] = load_audio_as_base64(listen_all)
            print(f"   [OK] 听力录音.mp3")
        for name in parser.audio_files:
            if name == '听力录音': continue
            found = None
            for ext in ['.mp3', '.MP3', '.wav', '.m4a']:
                p = audio_dir / f"{name}{ext}"
                if p.exists(): found = p; break
            if found:
                audio_base64[name] = load_audio_as_base64(found)
                print(f"   [OK] {found.name}  key={name!r}")
    return {'name': exam_set['name'], 'title': title, 'sections': sections, 'audio_map': audio_base64}



class HTMLGenerator:
    def __init__(self, exam_sets_data): self.exam_sets_data = exam_sets_data
    def generate(self): return self._build_html(self.exam_sets_data)

    def _build_html(self, exam_sets_data):
        sets_json = json.dumps(exam_sets_data, ensure_ascii=False)
        first_title = OUTPUT_FILE.stem if OUTPUT_FILE.stem else '听力练习系统'

        return f'''<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>{escape_html(first_title)}</title>
<style>
:root {{
    --color-right: #dc2626;
    --color-wrong: #10b981;
    --bg-right: #fee2e2;
    --bg-wrong: #d1fae5;
}}
* {{ margin:0; padding:0; box-sizing:border-box; font-family:system-ui,"微软雅黑",sans-serif; }}
body {{ background:#f0f2f5; padding:12px; }}
.container {{ max-width:1000px; margin:0 auto; background:#fff; padding:16px; border-radius:20px; box-shadow:0 6px 16px rgba(0,0,0,0.06); min-height:80vh; }}

/* ★ 全局铁律：所有图片统一 2cm × 2cm，允许变形拉伸 */
img {{
    width: 2cm !important;
    height: 2cm !important;
    object-fit: fill !important;
    display: inline-block !important;
    vertical-align: middle;
    margin: 4px;
    border: 1px solid #94a3b8 !important;
    border-radius: 4px;
    background: #fff;
    box-sizing: border-box;
    max-width: none !important;
    max-height: none !important;
    min-width: 0 !important;
    min-height: 0 !important;
}}
/* 外框也统一为 2cm，保证加了边框后不超尺寸 */
.img-box {{
    width: 2cm !important;
    height: 2cm !important;
    display: inline-flex !important;
    align-items: center;
    justify-content: center;
    border: 1px solid #94a3b8 !important;
    border-radius: 4px;
    margin: 4px;
    vertical-align: middle;
    background: #fff;
    overflow: hidden;
    box-sizing: border-box;
}}
.img-box img {{
    width: 2cm !important;
    height: 2cm !important;
    object-fit: fill !important;
    margin: 0 !important;
    border: none !important;
    border-radius: 0 !important;
    display: block !important;
}}


.home-page {{ padding: 20px 8px; }}
.home-title {{ font-size: 22px; font-weight: 700; color: #1e293b; text-align: center; margin-bottom: 28px; line-height: 1.5; padding: 0 12px; }}
.home-cards {{ display: grid; grid-template-columns: repeat(2, 1fr); gap: 14px; max-width: 640px; margin: 0 auto; }}
.home-card {{ border-radius: 18px; padding: 26px 18px; text-align: center; color: #fff; cursor: pointer; transition: 0.2s; background: linear-gradient(135deg, #a78bfa, #8b5cf6); box-shadow: 0 6px 16px rgba(139, 92, 246, 0.35); user-select: none; }}
.home-card:hover {{ transform: translateY(-4px); box-shadow: 0 10px 24px rgba(139, 92, 246, 0.5); }}
.home-card .card-icon {{ font-size: 40px; margin-bottom: 8px; line-height: 1; }}
.home-card .card-title {{ font-size: 18px; font-weight: 700; margin-bottom: 6px; }}
.home-card .card-sub {{ font-size: 13px; opacity: 0.9; }}
.home-card.card-sets {{ background: linear-gradient(135deg, #60a5fa, #3b82f6); box-shadow: 0 6px 16px rgba(59, 130, 246, 0.35); }}
.home-card.card-wrong {{ background: linear-gradient(135deg, #f87171, #dc2626); box-shadow: 0 6px 16px rgba(220, 38, 38, 0.35); }}
.home-card.card-trash {{ background: linear-gradient(135deg, #94a3b8, #64748b); box-shadow: 0 6px 16px rgba(100, 116, 139, 0.35); }}
.page-header {{ display: flex; align-items: center; gap: 12px; padding: 12px 16px; background: #f8fafc; border-radius: 14px; margin-bottom: 16px; flex-wrap: wrap; }}
.page-header h2 {{ flex: 1; font-size: 18px; color: #1e293b; min-width: 0; word-break: break-word; }}
.page-header button {{ padding: 8px 14px; border-radius: 20px; border: none; font-size: 13px; font-weight: 600; cursor: pointer; background: #7c3aed; color: #fff; }}
.btn-danger {{ background: #dc2626 !important; }}
.cat-list {{ display: flex; flex-direction: column; gap: 10px; max-width: 640px; margin: 0 auto; }}
.cat-item {{ display: flex; align-items: center; gap: 8px; padding: 14px 16px; background: #f8fafc; border-radius: 14px; border: 1px solid #e2e8f0; }}
.cat-name {{ flex: 1; cursor: pointer; font-size: 15px; font-weight: 600; color: #1e293b; padding: 4px 0; }}
.cat-count {{ font-size: 12px; background: #ddd6fe; color: #6d28d9; padding: 2px 10px; border-radius: 12px; margin-left: 6px; font-weight: 600; }}
.btn-del-cat {{ background: #fee2e2 !important; color: #b91c1c !important; padding: 6px 10px !important; font-size: 14px !important; }}
.trash-list {{ display: flex; flex-direction: column; gap: 8px; max-width: 700px; margin: 0 auto; }}
.trash-item {{ display: flex; align-items: center; gap: 12px; padding: 12px 16px; background: #f8fafc; border-radius: 14px; border: 1px solid #e2e8f0; }}
.trash-info {{ flex: 1; min-width: 0; }}
.trash-label {{ font-size: 15px; font-weight: 600; color: #1e293b; margin-bottom: 4px; }}
.trash-meta {{ font-size: 12px; color: #64748b; }}
.btn-restore {{ background: #16a34a !important; color: #fff !important; padding: 8px 14px !important; font-size: 13px !important; border-radius: 20px; border: none; cursor: pointer; font-weight: 600; }}
.exam-header {{ display: flex; align-items: center; gap: 10px; padding: 12px 16px; background: #f8fafc; border-radius: 14px; margin-bottom: 14px; flex-wrap: wrap; }}
.exam-header .title {{ flex: 1; font-size: 18px; font-weight: 700; color: #1e293b; min-width: 0; word-break: break-word; }}
.exam-header .mode-badge {{ font-size: 12px; padding: 3px 10px; border-radius: 12px; background: #ddd6fe; color: #6d28d9; font-weight: 600; white-space: nowrap; }}
.exam-header button {{ padding: 8px 14px; border-radius: 20px; border: none; font-size: 13px; font-weight: 600; cursor: pointer; background: #7c3aed; color: #fff; }}
.toolbar {{ display: flex; flex-wrap: wrap; gap: 5px; padding: 8px 12px; background: #f8fafc; border-radius: 30px; margin-bottom: 14px; align-items: center; }}
.toolbar .nav-group {{ display: flex; gap: 5px; align-items: center; margin-left: auto; }}
.toolbar button {{ padding: 5px 10px; border-radius: 18px; border: none; font-size: 12px; font-weight: 600; cursor: pointer; transition: 0.15s; white-space: nowrap; display:inline-flex; align-items:center; gap:4px; }}
.toolbar button:hover {{ transform: translateY(-1px); filter: brightness(1.08); }}
.toolbar button:disabled {{ opacity: 0.4; cursor: not-allowed; transform: none; filter: none; }}
.btn-play {{ background: #16a34a; color: #fff; }}
.btn-play.playing {{ background: #dc2626; }}
.btn-single {{ background: #f59e0b; color: #fff; }}
.btn-submit {{ background: #eab308; color: #fff; }}
.btn-analysis {{ background: #0891b2; color: #fff; }}
.btn-reset {{ background: #6b7280; color: #fff; }}
.btn-mode-practice {{ background: #3b82f6; color: #fff; }}
.btn-mode-test {{ background: #9333ea; color: #fff; }}
.btn-prev, .btn-next {{ background: #2563eb; color: #fff; }}
.btn-prev:disabled, .btn-next:disabled {{ background: #cbd5e1; }}
.btn-wrong-add {{ background: #d97706; color: #fff; }}
.btn-wrong-remove {{ background: #dc2626; color: #fff; }}
.btn-load {{ background: #16a34a; color: #fff; }}
.btn-unload {{ background: #0891b2; color: #fff; }}
.btn-delete {{ background: #be123c; color: #fff; }}
.progress-info {{ font-size: 12px; color: #475569; font-weight: 600; padding: 0 6px; white-space: nowrap; }}
.vq-source {{ background: #e0e7ff; color: #3730a3; padding: 6px 14px; border-radius: 10px; font-size: 13px; font-weight: 600; margin-bottom: 10px; display: flex; gap: 10px; align-items: center; flex-wrap: wrap; border-left: 4px solid #6366f1; }}
.vq-source .vq-badge {{ background: #6366f1; color: #fff; padding: 2px 10px; border-radius: 10px; font-size: 12px; }}
.vq-source .vq-set {{ background: #fff; color: #3730a3; padding: 2px 10px; border-radius: 10px; font-size: 12px; }}
.section-banner {{ background: #dbeafe; padding: 12px 18px; border-radius: 12px; margin-bottom: 14px; color: #1e40af; line-height: 1.6; border-left: 5px solid #3b82f6; font-size: 15px; font-weight: 600; }}
.sub-banner {{ background: #fef3c7; padding: 10px 16px; border-radius: 10px; margin: 12px 0; color: #92400e; line-height: 1.5; border-left: 4px solid #f59e0b; font-size: 14px; font-weight: 600; }}
.section-intro {{ background: #f8fafc; padding: 14px 18px; border-radius: 12px; margin-bottom: 14px; line-height: 1.8; font-size: 15px; color: #1e293b; border-left: 4px solid #10b981; white-space: pre-wrap; }}
.question-title {{ background: #f1f5f9; padding: 14px 18px; border-radius: 12px; margin-bottom: 14px; border-left: 5px solid #2563eb; line-height: 1.8; font-size: 16px; color: #1e293b; }}
.question-images {{ margin: 12px 0; text-align: center; }}
.options {{ display: flex; flex-wrap: wrap; gap: 10px; }}
.option {{ display: flex; align-items: center; gap: 10px; padding: 12px 16px; border: 2px solid #e2e8f0; border-radius: 14px; cursor: pointer; transition: 0.2s; background: #fff; min-height: 60px; flex: 1 1 auto; max-width: 32%; box-sizing: border-box; user-select: none; }}
.option:hover {{ border-color: #93c5fd; background: #f0f9ff; }}
.option.selected {{ border-color: #3b82f6; background: #dbeafe; }}
.option.right {{ border-color: var(--color-right) !important; background: var(--bg-right) !important; }}
.option.right .letter {{ background: var(--color-right) !important; color: #fff !important; }}
.option.wrong {{ border-color: var(--color-wrong) !important; background: var(--bg-wrong) !important; }}
.option.wrong .letter {{ background: var(--color-wrong) !important; color: #fff !important; }}
.option .letter {{ width: 30px; height: 30px; border-radius: 50%; background: #e2e8f0; display: flex; align-items: center; justify-content: center; font-weight: bold; flex-shrink: 0; font-size: 15px; }}
.option.selected .letter {{ background: #3b82f6; color: #fff; }}
.option .opt-content {{ flex: 1; display: flex; align-items: center; gap: 8px; flex-wrap: wrap; }}
.option .opt-text {{ font-size: 14px; line-height: 1.4; }}
.analysis {{ background: #fef3c7; padding: 16px; border-radius: 12px; margin-top: 16px; display: none; line-height: 1.7; }}
.analysis.show {{ display: block; }}
.sec-analysis {{ background: #fef3c7; padding: 14px 18px; border-radius: 12px; margin: 14px 0; line-height: 1.8; font-size: 14px; color: #78350f; border-left: 4px solid #f59e0b; }}
.sec-analysis-title {{ font-weight: 700; margin-bottom: 6px; }}
.q-analysis {{ background: #fef3c7; padding: 10px 14px; border-radius: 8px; margin: 6px 0 0 68px; line-height: 1.6; font-size: 13px; color: #78350f; }}
.q-analysis-title {{ font-weight: 700; }}
.question-nav {{ display: flex; flex-direction: column; gap: 6px; margin-top: 20px; padding: 12px; background: #f8fafc; border-radius: 14px; border: 1px solid #e2e8f0; }}
.question-nav .nav-title {{ text-align: center; font-size: 13px; color: #64748b; font-weight: 600; margin-bottom: 4px; }}
.question-nav .nav-row {{ display: flex; gap: 6px; justify-content: center; flex-wrap: wrap; }}
.question-nav .nav-btn {{ min-width: 38px; height: 38px; padding: 0 10px; border-radius: 10px; border: 1px solid #cbd5e1; background: #fff; color: #1e293b; font-size: 13px; font-weight: 600; cursor: pointer; transition: 0.15s; }}
.question-nav .nav-btn:hover {{ background: #dbeafe; border-color: #3b82f6; transform: translateY(-1px); }}
.question-nav .nav-btn.current {{ background: #2563eb; color: #fff; border-color: #2563eb; box-shadow: 0 3px 10px rgba(37,99,235,0.4); }}
.question-nav .nav-btn.answered {{ background: #fef3c7; border-color: #f59e0b; color: #92400e; }}
.question-nav .nav-btn.nav-right {{ background: var(--color-right) !important; color: #fff !important; border-color: var(--color-right) !important; }}
.question-nav .nav-btn.nav-wrong {{ background: var(--color-wrong) !important; color: #fff !important; border-color: var(--color-wrong) !important; }}
.section-images {{ display: flex; flex-wrap: wrap; gap: 12px; justify-content: center; margin: 16px 0; padding: 12px; background: #f8fafc; border-radius: 14px; border: 1px dashed #cbd5e1; }}
.section-images .img-wrap {{ display: flex; flex-direction: column; align-items: center; gap: 6px; padding: 6px; background: #fff; border-radius: 10px; border: 1px solid #e2e8f0; }}
.section-images .img-label {{ font-size: 13px; font-weight: bold; color: #1e40af; background: #dbeafe; padding: 2px 10px; border-radius: 10px; }}
.order-list {{ background: #f8fafc; border-radius: 16px; padding: 8px 16px; margin-top: 12px; border: 1px solid #e2e8f0; }}
.order-row {{ display: flex; align-items: flex-start; justify-content: center; gap: 14px; padding: 14px 8px; border-bottom: 1px solid #e2e8f0; flex-wrap: wrap; }}
.order-row:last-child {{ border-bottom: none; }}
.order-row .q-num {{ min-width: 56px; height: 44px; padding: 0 8px; border-radius: 22px; background: #dbeafe; display: flex; align-items: center; justify-content: center; font-weight: bold; color: #1e40af; flex-shrink: 0; font-size: 16px; }}
.order-row .q-content {{ flex: 1; min-width: 0; }}
.order-row .q-text {{ font-size: 15px; color: #1e293b; margin-bottom: 8px; line-height: 1.6; }}
.order-row .options-row {{ display: flex; gap: 10px; flex-wrap: wrap; }}
.order-btn {{ width: 48px; height: 48px; border-radius: 12px; border: 2px solid #cbd5e1; background: #fff; font-size: 17px; font-weight: bold; cursor: pointer; transition: 0.2s; color: #1e293b; }}
.order-btn:hover {{ border-color: #3b82f6; background: #dbeafe; }}
.order-btn.selected {{ background: #3b82f6; color: #fff; border-color: #3b82f6; box-shadow: 0 4px 12px rgba(59,130,246,0.4); }}
.order-btn.right {{ background: var(--color-right) !important; color: #fff !important; border-color: var(--color-right) !important; }}
.order-btn.wrong {{ background: var(--color-wrong) !important; color: #fff !important; border-color: var(--color-wrong) !important; }}
.reading-opt {{ display: inline-flex; align-items: center; gap: 8px; padding: 8px 14px; border-radius: 12px; border: 2px solid #cbd5e1; background: #fff; cursor: pointer; transition: 0.2s; font-size: 14px; font-weight: 500; color: #1e293b; user-select: none; margin: 4px 6px 4px 0; }}
.reading-opt:hover {{ border-color: #3b82f6; background: #f0f9ff; }}
.reading-opt.selected {{ background: #3b82f6; color: #fff; border-color: #3b82f6; }}
.reading-opt.right {{ background: var(--color-right) !important; color: #fff !important; border-color: var(--color-right) !important; }}
.reading-opt.wrong {{ background: var(--color-wrong) !important; color: #fff !important; border-color: var(--color-wrong) !important; }}
.reading-opt .letter {{ width: 24px; height: 24px; border-radius: 50%; background: #e2e8f0; color: #1e293b; display: flex; align-items: center; justify-content: center; font-weight: bold; font-size: 13px; flex-shrink: 0; }}
.reading-opt.selected .letter {{ background: #fff; color: #3b82f6; }}
.reading-opt.right .letter {{ background: #fff; color: var(--color-right); }}
.reading-opt.wrong .letter {{ background: #fff; color: var(--color-wrong); }}


.doc-table {{ border-collapse: collapse; width: 100%; margin: 10px 0; background: #fff; border-radius: 10px; overflow: hidden; }}
.doc-table td {{ border: 1px solid #cbd5e1; padding: 8px 12px; font-size: 14px; color: #1e293b; vertical-align: top; }}
.doc-table tr:first-child td {{ background: #f1f5f9; font-weight: 600; }}
.empty-tip {{ text-align: center; padding: 60px 20px; color: #94a3b8; font-size: 15px; }}
.audio-player {{ display: none; }}
.synth-article {{ background: #fefce8; padding: 16px 20px; border-radius: 12px; margin: 12px 0; line-height: 2; font-size: 15px; color: #1e293b; border: 1px dashed #facc15; }}
.non-select-list {{ display: flex; flex-direction: column; gap: 12px; margin-top: 8px; }}
.non-select-card {{ background: #f8fafc; border: 1px solid #e2e8f0; border-radius: 14px; padding: 14px 18px; display: flex; align-items: flex-start; gap: 12px; }}
.non-select-card .q-num {{ min-width: 48px; height: 40px; padding: 0 8px; border-radius: 20px; background: #dbeafe; display: flex; align-items: center; justify-content: center; font-weight: bold; color: #1e40af; flex-shrink: 0; font-size: 15px; }}
.non-select-card .q-body {{ flex: 1; min-width: 0; }}
.non-select-card .q-text {{ font-size: 15px; line-height: 1.8; color: #1e293b; }}
.non-select-card .q-imgs {{ margin-top: 8px; text-align: center; }}
.grp-title {{ background: #e0e7ff; color: #3730a3; padding: 8px 14px; border-radius: 10px; font-weight: 700; font-size: 14px; margin: 14px 0 8px 0; border-left: 4px solid #6366f1; }}
.grp-list {{ display: flex; flex-wrap: wrap; gap: 8px; padding: 8px 4px 12px 4px; }}
.grp-item {{ padding: 6px 14px; background: #fff; border: 1px solid #cbd5e1; border-radius: 10px; cursor: pointer; font-size: 14px; font-weight: 600; color: #1e293b; transition: 0.15s; }}
.grp-item:hover {{ background: #dbeafe; border-color: #3b82f6; transform: translateY(-1px); }}
.q-inline {{ display: flex; flex-direction: row; align-items: flex-start; gap: 12px; margin-bottom: 16px; }}
.q-inline-num {{ font-weight: 700; font-size: 18px; color: #1e40af; align-self: center; flex-shrink: 0; min-width: 42px; text-align: right; }}
.q-inline-body {{ flex: 1; min-width: 0; }}
@media (max-width: 600px) {{
    .option {{ max-width: 100%; }}
    .order-btn {{ width: 40px; height: 40px; font-size: 15px; }}
    .home-title {{ font-size: 18px; }}
    .home-card {{ padding: 20px 12px; }}
    .home-card .card-icon {{ font-size: 32px; }}
    .home-card .card-title {{ font-size: 15px; }}
    .question-nav .nav-btn {{ min-width: 34px; height: 34px; font-size: 12px; }}
    .toolbar {{ border-radius: 16px; }}
    .toolbar .nav-group {{ margin-left: 0; width: 100%; justify-content: center; margin-top: 4px; }}
    .q-inline {{ flex-direction: column; gap: 4px; }}
    .q-inline-num {{ padding-top: 0; text-align: left; }}
}}




</style>
</head>
<body>
<div class="container" id="appRoot"></div>
<audio id="audioPlayer" class="audio-player"></audio>


<script>
const EXAM_SETS = {sets_json};
const LS_KEY = 'ListeningAppState_v9';
const LS_GLOBAL_KEY = 'ListeningAppState_v10_GLOBAL';
const MAIN_TITLE = "{escape_html(first_title)}";

const ICONS = {{
    'home_title': '<svg viewBox="0 0 24 24" width="22" height="22" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" style="vertical-align:middle;"><path d="M2 3h6a4 4 0 0 1 4 4v14a3 3 0 0 0-3-3H2z"></path><path d="M22 3h-6a4 4 0 0 0-4 4v14a3 3 0 0 1 3-3h7z"></path></svg>',
    'all_practice': '<svg viewBox="0 0 24 24" width="28" height="28" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" style="vertical-align:middle;"><path d="M12 20h9"></path><path d="M16.5 3.5a2.121 2.121 0 0 1 3 3L7 19l-4 1 1-4L16.5 3.5z"></path></svg>',
    'category': '<svg viewBox="0 0 24 24" width="14" height="14" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" style="vertical-align:middle;"><path d="M20.59 13.41l-7.17 7.17a2 2 0 0 1-2.83 0L2 12V2h10l8.59 8.59a2 2 0 0 1 0 2.82z"></path><line x1="7" y1="7" x2="7.01" y2="7"></line></svg>',
    'wrong': '<svg viewBox="0 0 24 24" width="14" height="14" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" style="vertical-align:middle;"><circle cx="12" cy="12" r="10"></circle><line x1="15" y1="9" x2="9" y2="15"></line><line x1="9" y1="9" x2="15" y2="15"></line></svg>',
    'trash': '<svg viewBox="0 0 24 24" width="14" height="14" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" style="vertical-align:middle;"><polyline points="3 6 5 6 21 6"></polyline><path d="M19 6v14a2 2 0 0 1-2 2H7a2 2 0 0 1-2-2V6m3 0V4a2 2 0 0 1 2-2h4a2 2 0 0 1 2 2v2"></path></svg>',
    'sets': '<svg viewBox="0 0 24 24" width="32" height="32" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" style="vertical-align:middle;"><path d="M2 3h6a4 4 0 0 1 4 4v14a3 3 0 0 0-3-3H2z"></path><path d="M22 3h-6a4 4 0 0 0-4 4v14a3 3 0 0 1 3-3h7z"></path></svg>',
    'listen_all': '<svg viewBox="0 0 24 24" width="14" height="14" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" style="vertical-align:middle;"><polygon points="11 5 6 9 2 9 2 15 6 15 11 19 11 5"></polygon><path d="M19.07 4.93a10 10 0 0 1 0 14.14M15.54 8.46a5 5 0 0 1 0 7.07"></path></svg>',
    'single': '<svg viewBox="0 0 24 24" width="14" height="14" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" style="vertical-align:middle;"><polygon points="5 3 19 12 5 21 5 3"></polygon></svg>',
    'pause': '<svg viewBox="0 0 24 24" width="14" height="14" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" style="vertical-align:middle;"><rect x="6" y="4" width="4" height="16"></rect><rect x="14" y="4" width="4" height="16"></rect></svg>',
    'practice': '<svg viewBox="0 0 24 24" width="14" height="14" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" style="vertical-align:middle;"><circle cx="12" cy="8" r="7"></circle><polyline points="8.21 13.89 7 23 12 20 17 23 15.79 13.88"></polyline></svg>',
    'test': '<svg viewBox="0 0 24 24" width="14" height="14" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" style="vertical-align:middle;"><path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"></path><polyline points="14 2 14 8 20 8"></polyline><line x1="16" y1="13" x2="8" y2="13"></line><line x1="16" y1="17" x2="8" y2="17"></line></svg>',
    'submit': '<svg viewBox="0 0 24 24" width="14" height="14" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" style="vertical-align:middle;"><path d="M22 11.08V12a10 10 0 1 1-5.93-9.14"></path><polyline points="22 4 12 14.01 9 11.01"></polyline></svg>',
    'analysis': '<svg viewBox="0 0 24 24" width="14" height="14" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" style="vertical-align:middle;"><path d="M4 19.5A2.5 2.5 0 0 1 6.5 17H20"></path><path d="M6.5 2H20v20H6.5A2.5 2.5 0 0 1 4 19.5v-15A2.5 2.5 0 0 1 6.5 2z"></path></svg>',
    'reset': '<svg viewBox="0 0 24 24" width="14" height="14" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" style="vertical-align:middle;"><polyline points="23 4 23 10 17 10"></polyline><polyline points="1 20 1 14 7 14"></polyline><path d="M3.51 9a9 9 0 0 1 14.85-3.36L23 10M1 14l4.64 4.36A9 9 0 0 0 20.49 15"></path></svg>',
    'wrong_add': '<svg viewBox="0 0 24 24" width="14" height="14" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" style="vertical-align:middle;"><circle cx="12" cy="12" r="10"></circle><line x1="12" y1="8" x2="12" y2="16"></line><line x1="8" y1="12" x2="16" y2="12"></line></svg>',
    'wrong_remove': '<svg viewBox="0 0 24 24" width="14" height="14" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" style="vertical-align:middle;"><path d="M22 11.08V12a10 10 0 1 1-5.93-9.14"></path><polyline points="22 4 12 14.01 9 11.01"></polyline></svg>',
    'load': '<svg viewBox="0 0 24 24" width="14" height="14" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" style="vertical-align:middle;"><line x1="16.5" y1="9.4" x2="7.5" y2="4.21"></line><path d="M21 16V8a2 2 0 0 0-1-1.73l-7-4a2 2 0 0 0-2 0l-7 4A2 2 0 0 0 3 8v8a2 2 0 0 0 1 1.73l7 4a2 2 0 0 0 2 0l7-4A2 2 0 0 0 21 16z"></path><polyline points="3.27 6.96 12 12.01 20.73 6.96"></polyline><line x1="12" y1="22.08" x2="12" y2="12"></line></svg>',
    'unload': '<svg viewBox="0 0 24 24" width="14" height="14" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" style="vertical-align:middle;"><path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"></path><polyline points="17 8 12 3 7 8"></polyline><line x1="12" y1="3" x2="12" y2="15"></line></svg>',
    'delete': '<svg viewBox="0 0 24 24" width="14" height="14" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" style="vertical-align:middle;"><polyline points="3 6 5 6 21 6"></polyline><path d="M19 6v14a2 2 0 0 1-2 2H7a2 2 0 0 1-2-2V6m3 0V4a2 2 0 0 1 2-2h4a2 2 0 0 1 2 2v2"></path></svg>',
    'back': '<svg viewBox="0 0 24 24" width="14" height="14" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" style="vertical-align:middle;"><line x1="19" y1="12" x2="5" y2="12"></line><polyline points="12 19 5 12 12 5"></polyline></svg>',
    'prev': '<svg viewBox="0 0 24 24" width="14" height="14" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" style="vertical-align:middle;"><polyline points="15 18 9 12 15 6"></polyline></svg>',
    'next': '<svg viewBox="0 0 24 24" width="14" height="14" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" style="vertical-align:middle;"><polyline points="9 18 15 12 9 6"></polyline></svg>',
    'nav_title': '<svg viewBox="0 0 24 24" width="14" height="14" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" style="vertical-align:middle;"><line x1="8" y1="6" x2="21" y2="6"></line><line x1="8" y1="12" x2="21" y2="12"></line><line x1="8" y1="18" x2="21" y2="18"></line><line x1="3" y1="6" x2="3.01" y2="6"></line><line x1="3" y1="12" x2="3.01" y2="12"></line><line x1="3" y1="18" x2="3.01" y2="18"></line></svg>',
    'empty': '<svg viewBox="0 0 24 24" width="40" height="40" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" style="vertical-align:middle;"><polyline points="22 12 16 12 14 15 10 15 8 12 2 12"></polyline><path d="M5.45 5.11L2 12v6a2 2 0 0 0 2 2h16a2 2 0 0 0 2-2v-6l-3.45-6.89A2 2 0 0 0 16.76 4H7.24a2 2 0 0 0-1.79 1.11z"></path></svg>',
    'ok': '<svg viewBox="0 0 24 24" width="14" height="14" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" style="vertical-align:middle;"><path d="M22 11.08V12a10 10 0 1 1-5.93-9.14"></path><polyline points="22 4 12 14.01 9 11.01"></polyline></svg>',
    'warn': '<svg viewBox="0 0 24 24" width="14" height="14" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" style="vertical-align:middle;"><path d="M10.29 3.86L1.82 18a2 2 0 0 0 1.71 3h16.94a2 2 0 0 0 1.71-3L13.71 3.86a2 2 0 0 0-3.42 0z"></path><line x1="12" y1="9" x2="12" y2="13"></line><line x1="12" y1="17" x2="12.01" y2="17"></line></svg>',
    'fire': '<svg viewBox="0 0 24 24" width="14" height="14" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" style="vertical-align:middle;"><polyline points="3 6 5 6 21 6"></polyline><path d="M19 6v14a2 2 0 0 1-2 2H7a2 2 0 0 1-2-2V6m3 0V4a2 2 0 0 1 2-2h4a2 2 0 0 1 2 2v2"></path></svg>',
    'recycle': '<svg viewBox="0 0 24 24" width="14" height="14" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" style="vertical-align:middle;"><polyline points="1 4 1 10 7 10"></polyline><path d="M3.51 15a9 9 0 1 0 2.13-9.36L1 10"></path></svg>'
}};

const App = {{
    currentPage: 'home',
    pageStack: [],
    currentParams: {{}},
    setStates: {{}},
    globalState: {{
        categories: {{}},
        wrongUids: [],
        deletedItems: [],
    }},
    currentSetData: null,
    currentIndex: 0,
    showResult: false,
    practiceMode: true,
    isPlayingAll: false,
    audioPlayer: null,
    analysisVisible: false,
    examQuestions: [],
    examQueueMeta: null,
    pendingJump: null,
    _longPressTimer: null,
    _longPressTriggered: false,

    init: function() {{
        this.audioPlayer = document.getElementById('audioPlayer');
        this.loadAllState();
        this.loadGlobalState();
        this.render();
    }},

    getSetState: function(setName) {{
        if (!this.setStates[setName]) {{
            this.setStates[setName] = {{ userAnswers: {{}}, practiceMode: true, showResult: false }};
        }}
        return this.setStates[setName];
    }},

    loadAllState: function() {{
        try {{
            const raw = localStorage.getItem(LS_KEY);
            if (raw) {{ const data = JSON.parse(raw); this.setStates = data.setStates || {{}}; }}
        }} catch(e) {{ console.warn(e); }}
    }},

    saveAllState: function() {{
        try {{ localStorage.setItem(LS_KEY, JSON.stringify({{ setStates: this.setStates }})); }}
        catch(e) {{ console.warn(e); }}
    }},

    loadGlobalState: function() {{
        try {{
            const raw = localStorage.getItem(LS_GLOBAL_KEY);
            if (raw) {{
                const data = JSON.parse(raw);
                this.globalState = data.globalState || {{categories: {{}}, wrongUids: [], deletedItems: []}};
                if (!this.globalState.categories) this.globalState.categories = {{}};
                if (!this.globalState.wrongUids) this.globalState.wrongUids = [];
                if (!this.globalState.deletedItems) this.globalState.deletedItems = [];
            }}
        }} catch(e) {{ console.warn(e); }}
    }},

    saveGlobalState: function() {{
        try {{ localStorage.setItem(LS_GLOBAL_KEY, JSON.stringify({{ globalState: this.globalState }})); }}
        catch(e) {{ console.warn(e); }}
    }},

    curSet: function() {{
        if (!this.currentSetData) return null;
        return this.getSetState(this.currentSetData.name);
    }},

    getSetDataByName: function(name) {{
        return EXAM_SETS.find(s => s.name === name);
    }},

    getExamEntry: function(idx) {{
        const q = this.examQuestions[idx];
        if (!q) return null;
        if (!this.examQueueMeta) {{
            const setData = this.currentSetData;
            if (!setData) return null;
            return {{
                setName: setData.name,
                q: q,
                section: setData.sections[q.sectionIndex],
                audioMap: setData.audioMap,
                sectionIndex: q.sectionIndex,
            }};
        }}
        const setName = q._setName;
        const sd = this.getSetDataByName(setName);
        if (!sd) return null;
        return {{
            setName: setName,
            q: q,
            section: sd.sections[q.sectionIndex],
            audioMap: sd.audioMap,
            sectionIndex: q.sectionIndex,
        }};
    }},

    getCurrentEntry: function() {{ return this.getExamEntry(this.currentIndex); }},

    uidOf: function(q) {{
        if (q.isSectionPage) return 's' + q.sectionIndex + '_page';
        return 's' + q.sectionIndex + '_q' + q.id;
    }},

    qKey: function(q) {{ return this.uidOf(q); }},

    goPage: function(page, params) {{
        this.pageStack.push({{ page: this.currentPage, params: this.currentParams }});
        this.currentPage = page; this.currentParams = params || {{}};
        this.render();
        window.scrollTo({{ top: 0, behavior: 'smooth' }});
    }},

    back: function() {{
        const prev = this.pageStack.pop();
        if (prev) {{ this.currentPage = prev.page; this.currentParams = prev.params; }}
        else {{ this.currentPage = 'home'; this.currentParams = {{}}; }}
        this.render();
        window.scrollTo({{ top: 0, behavior: 'smooth' }});
    }},

    goHome: function() {{
        this.currentPage = 'home'; this.pageStack = []; this.currentParams = {{}};
        this.currentSetData = null; this.currentIndex = 0; this.pendingJump = null;
        this.examQueueMeta = null;
        this.render();
        window.scrollTo({{ top: 0, behavior: 'smooth' }});
    }},

    enterSet: function(setIndex) {{
        const setData = EXAM_SETS[setIndex];
        this.currentSetData = {{
            name: setData.name, title: setData.title,
            sections: setData.sections, questions: setData.questions, audioMap: setData.audioMap,
        }};
        this.getSetState(setData.name);
        this.currentIndex = 0;
        this.examQueueMeta = null;
        this.examQuestions = setData.questions.filter(q => {{
            const uid = this.uidOf(q);
            return !this.globalState.deletedItems.some(d => d.setName === setData.name && (d.uid || ('s' + d.sectionIndex + '_q' + d.qid)) === uid);
        }});
        this.pageStack = [];
        if (this.pendingJump && this.pendingJump.setName === setData.name) {{
            const idx = this.examQuestions.findIndex(q => this.uidOf(q) === this.pendingJump.uid);
            if (idx >= 0) this.currentIndex = idx;
            this.pendingJump = null;
        }}
        this.currentPage = 'exam'; this.currentParams = {{mode: 'all'}};
        this.render();
        window.scrollTo({{ top: 0, behavior: 'smooth' }});
    }},

    jumpToQuestion: function(setName, uid) {{
        this.pendingJump = {{setName, uid}};
        const setIdx = EXAM_SETS.findIndex(s => s.name === setName);
        if (setIdx < 0) {{ alert('找不到套题：' + setName); return; }}
        this.enterSet(setIdx);
    }},

    enterVirtualQueue: function(mode, title) {{
        let items = [];
        if (mode === 'category') {{ items = this.globalState.categories[title] || []; }}
        else if (mode === 'wrong') {{ items = this.globalState.wrongUids; }}
        const qs = [];
        items.forEach(item => {{
            const sd = this.getSetDataByName(item.setName);
            if (!sd) return;
            const q = sd.questions.find(q => this.uidOf(q) === (item.uid || ('s' + item.sectionIndex + '_q' + item.qid)));
            if (!q) return;
            const qCopy = Object.assign({{}}, q);
            qCopy._setName = item.setName;
            qs.push(qCopy);
        }});
        if (qs.length === 0) {{
            alert('该' + (mode === 'category' ? '题类' : '错题集') + '暂无题目');
            return;
        }}
        this.examQuestions = qs;
        this.examQueueMeta = {{ mode: mode, title: title }};
        this.currentIndex = 0;
        this.currentSetData = null;
        this.pageStack = [];
        this.currentPage = 'exam'; this.currentParams = {{mode: 'queue'}};
        this.render();
        window.scrollTo({{ top: 0, behavior: 'smooth' }});
    }},

    render: function() {{
        const root = document.getElementById('appRoot');
        switch (this.currentPage) {{
            case 'home': root.innerHTML = this.renderGlobalHome(); break;
            case 'all_sets': root.innerHTML = this.renderAllSets(); break;
            case 'exam': root.innerHTML = this.renderExam(); this.afterExamRender(); break;
            case 'global_categories': root.innerHTML = this.renderGlobalCategories(); break;
            case 'global_wrong_list': root.innerHTML = this.renderGlobalWrongList(); break;
            case 'global_trash': root.innerHTML = this.renderGlobalTrash(); break;
            default: root.innerHTML = '<p>未知页面</p>';
        }}
    }},

    renderGlobalHome: function() {{
        const gs = this.globalState;
        const catCount = Object.keys(gs.categories).length;
        const catTotal = Object.values(gs.categories).reduce((a, b) => a + b.length, 0);
        const wrongCount = gs.wrongUids.length;
        const trashCount = gs.deletedItems.length;
        return `
        <div class="home-page">
            <h1 class="home-title">${{ICONS.home_title}} ${{this.escapeHtml(MAIN_TITLE)}}</h1>
            <div class="home-cards">
                <div class="home-card card-sets" onclick="App.goPage('all_sets')">
                    <div class="card-icon">${{ICONS.all_practice}}</div>
                    <div class="card-title">全部练习</div>
                    <div class="card-sub">${{EXAM_SETS.length}} 套题</div>
                </div>
                <div class="home-card" onclick="App.goPage('global_categories')">
                    <div class="card-icon">${{ICONS.category}}</div>
                    <div class="card-title">题类模式</div>
                    <div class="card-sub">${{catCount}} 类 · ${{catTotal}} 题</div>
                </div>
                <div class="home-card card-wrong"
                     onclick="if(!App._longPressTriggered) App.goPage('global_wrong_list'); else App._longPressTriggered=false;"
                     onmousedown="App.startLongPress(event, 'wrong')"
                     onmouseup="App.cancelLongPress()"
                     onmouseleave="App.cancelLongPress()"
                     ontouchstart="App.startLongPress(event, 'wrong')"
                     ontouchend="App.cancelLongPress()"
                     ontouchcancel="App.cancelLongPress()">
                    <div class="card-icon">${{ICONS.wrong}}</div>
                    <div class="card-title">错题集</div>
                    <div class="card-sub">${{wrongCount}} 题 · 长按清空</div>
                </div>
                <div class="home-card card-trash" onclick="App.goPage('global_trash')">
                    <div class="card-icon">${{ICONS.trash}}</div>
                    <div class="card-title">回收站</div>
                    <div class="card-sub">${{trashCount}} 题</div>
                </div>
            </div>
        </div>`;
    }},

    renderAllSets: function() {{
        let cardsHtml = '';
        EXAM_SETS.forEach((s, idx) => {{
            cardsHtml += `
            <div class="home-card card-sets" onclick="App.enterSet(${{idx}})" style="text-align:left;padding:22px 20px;">
                <div style="display:flex;align-items:center;gap:14px;">
                    <div style="font-size:38px;flex-shrink:0;">${{ICONS.sets}}</div>
                    <div style="flex:1;min-width:0;">
                        <div class="card-title" style="font-size:17px;margin-bottom:6px;">${{this.escapeHtml(s.name)}}</div>
                        <div class="card-sub" style="font-size:12px;line-height:1.4;word-break:break-word;">${{this.escapeHtml(s.title)}}</div>
                        <div class="card-sub" style="font-size:12px;margin-top:6px;">共 ${{s.questions.length}} 页</div>
                    </div>
                </div>
            </div>`;
        }});
        return `
        <div class="page-header">
            <button onclick="App.back()">${{ICONS.back}} 返回</button>
            <h2>${{ICONS.all_practice}} 全部练习</h2>
        </div>
        <div class="home-cards" style="grid-template-columns:1fr;max-width:560px;">${{cardsHtml}}</div>`;
    }},

    renderGlobalCategories: function() {{
        const cats = Object.keys(this.globalState.categories);
        let html = `<div class="page-header"><button onclick="App.back()">${{ICONS.back}} 返回</button><h2>${{ICONS.category}} 题类模式</h2></div>`;
        if (cats.length === 0) {{
            html += `<div class="empty-tip">${{ICONS.empty}} 暂无分类<div style="margin-top:12px;font-size:13px;">在答题时点"装入分类"即可创建分类</div></div>`;
            return html;
        }}
        html += '<div class="cat-list">';
        cats.forEach(cat => {{
            const count = this.globalState.categories[cat].length;
            html += `<div class="cat-item">
                <div class="cat-name" onclick="App.enterVirtualQueue('category', '${{this.escapeAttr(cat)}}')">
                    ${{ICONS.category}} ${{this.escapeHtml(cat)}} <span class="cat-count">${{count}} 题</span>
                </div>
                <button class="btn-del-cat" onclick="App.deleteCategory('${{this.escapeAttr(cat)}}')">${{ICONS.delete}}</button>
            </div>`;
        }});
        html += '</div>';
        return html;
    }},

    renderGlobalWrongList: function() {{
        const items = this.globalState.wrongUids;
        let html = `<div class="page-header"><button onclick="App.back()">${{ICONS.back}} 返回</button><h2>${{ICONS.wrong}} 错题集（${{items.length}} 题）</h2>`;
        if (items.length > 0) {{
            html += `<button onclick="App.enterVirtualQueue('wrong', '错题集')" style="background:#0891b2;">▶ 开始做题</button>`;
        }}
        html += `</div>`;
        if (items.length === 0) return html + `<div class="empty-tip">${{ICONS.empty}} 暂无错题</div>`;
        const groups = {{}};
        items.forEach(item => {{
            if (!groups[item.setName]) groups[item.setName] = [];
            groups[item.setName].push(item);
        }});
        for (const setName in groups) {{
            html += `<div class="grp-title">${{this.escapeHtml(setName)}}</div>`;
            html += '<div class="grp-list">';
            groups[setName].forEach(item => {{
                const uid = item.uid || ('s' + item.sectionIndex + '_q' + item.qid);
                html += `<div class="grp-item" onclick="App.jumpToQuestion('${{this.escapeAttr(setName)}}', '${{this.escapeAttr(uid)}}')">${{this.escapeHtml(item.displayLabel || ('题' + item.qid))}}</div>`;
            }});
            html += '</div>';
        }}
        return html;
    }},

    renderGlobalTrash: function() {{
        const items = this.globalState.deletedItems;
        let html = `<div class="page-header"><button onclick="App.back()">${{ICONS.back}} 返回</button><h2>${{ICONS.trash}} 回收站（${{items.length}} 题）</h2>`;
        if (items.length > 0) html += `<button class="btn-danger" onclick="App.emptyTrash()">${{ICONS.fire}} 清空</button>`;
        html += `</div>`;
        if (items.length === 0) return html + `<div class="empty-tip">${{ICONS.recycle}} 回收站是空的</div>`;
        html += '<div class="trash-list">';
        items.forEach((item, idx) => {{
            const time = new Date(item.time).toLocaleString();
            html += `<div class="trash-item">
                <div class="trash-info">
                    <div class="trash-label">【${{this.escapeHtml(item.setName)}}】${{this.escapeHtml(item.label || ('题' + item.qid))}}</div>
                    <div class="trash-meta">来源：${{this.escapeHtml(item.source || '未知')}} · ${{time}}</div>
                </div>
                <button class="btn-restore" onclick="App.restoreGlobalItem(${{idx}})">${{ICONS.recycle}} 还原</button>
            </div>`;
        }});
        html += '</div>';
        html += `<div style="text-align:center;margin-top:20px;"><button class="btn-restore" onclick="App.restoreGlobalAll()" style="padding:12px 32px !important;font-size:15px !important;">${{ICONS.recycle}} 全部还原</button></div>`;
        return html;
    }},

    deleteCategory: function(cat) {{
        if (!confirm(`确定删除题类「${{cat}}」吗？\\n（只删除分类记录，题目本身不受影响）`)) return;
        delete this.globalState.categories[cat];
        this.saveGlobalState(); this.render();
    }},

    restoreGlobalItem: function(idx) {{
        this.globalState.deletedItems.splice(idx, 1);
        this.saveGlobalState(); this.render();
    }},

    restoreGlobalAll: function() {{
        if (!confirm('确定还原所有已删除题目吗？')) return;
        this.globalState.deletedItems = [];
        this.saveGlobalState(); this.render();
    }},

    emptyTrash: function() {{
        if (!confirm('确定永久清空回收站吗？此操作不可撤销！')) return;
        this.globalState.deletedItems = [];
        this.saveGlobalState(); this.render();
    }},

    renderExam: function() {{
        const entry = this.getCurrentEntry();
        if (!entry) {{
            return `<div class="page-header"><button onclick="App.back()">${{ICONS.back}} 返回</button></div>
                    <div class="empty-tip">${{ICONS.empty}} 暂无题目</div>`;
        }}
        const q = entry.q;
        const section = entry.section;
        const state = this.getCurrentState();
        if (this.currentIndex >= this.examQuestions.length) this.currentIndex = this.examQuestions.length - 1;
        if (this.currentIndex < 0) this.currentIndex = 0;
        const modeBtnText = state.practiceMode ? (ICONS.practice + ' 练习模式') : (ICONS.test + ' 测试模式');
        const modeBtnClass = state.practiceMode ? 'btn-mode-practice' : 'btn-mode-test';
        const curUid = this.uidOf(q);
        const inWrong = this.isInGlobalWrong(entry.setName, curUid);
        const wrongBtnText = inWrong ? (ICONS.wrong_remove + ' 错题移除') : (ICONS.wrong_add + ' 错题添加');
        const wrongBtnClass = inWrong ? 'btn-wrong-remove' : 'btn-wrong-add';
        const inCats = this.getGlobalCategoriesContaining(entry.setName, curUid);
        const loadBtnText = inCats.length > 0 ? (ICONS.unload + ' 退出分类') : (ICONS.load + ' 装入分类');
        const loadBtnClass = inCats.length > 0 ? 'btn-unload' : 'btn-load';
        const audioMap = entry.audioMap || {{}};
        const hasAudio = (q.audioLink && audioMap[q.audioLink]) || (section && section.audioLink && audioMap[section.audioLink]);
        const listenAllShow = (section && section.hasListening) ? 'inline-block' : 'none';
        const singleShow = hasAudio ? 'inline-block' : 'none';
        const anaLabel = this.analysisVisible ? (ICONS.analysis + ' 收起解析') : (ICONS.analysis + ' 解析');
        let sourceBar = '';
        if (this.examQueueMeta) {{
            const meta = this.examQueueMeta;
            const icon = meta.mode === 'category' ? ICONS.category : ICONS.wrong;
            sourceBar = `<div class="vq-source">
                <span class="vq-badge">${{icon}} ${{this.escapeHtml(meta.title)}}</span>
                <span>第 ${{this.currentIndex + 1}} / ${{this.examQuestions.length}} 题</span>
                <span class="vq-set">${{ICONS.sets}} ${{this.escapeHtml(entry.setName)}} · ${{this.escapeHtml(q.displayLabel || q.id)}}</span>
            </div>`;
        }} else {{
            sourceBar = `<div class="vq-source">
                <span class="vq-badge">${{ICONS.all_practice}} 全部练习</span>
                <span>第 ${{this.currentIndex + 1}} / ${{this.examQuestions.length}} 题</span>
                <span class="vq-set">${{ICONS.sets}} ${{this.escapeHtml(entry.setName)}}</span>
            </div>`;
        }}
        return `
        ${{sourceBar}}
        <div class="exam-header">
            <button onclick="App.back()">${{ICONS.back}} 返回</button>
            <div class="title">${{this.escapeHtml(entry.setName)}}</div>
            <span class="mode-badge">${{this.currentIndex + 1}} / ${{this.examQuestions.length}}</span>
        </div>
        <div class="toolbar">
            <button class="btn-play" id="btnListenAll" onclick="App.toggleListenAll()" style="display:${{listenAllShow}};">${{ICONS.listen_all}} 听力连播</button>
            <button class="btn-single" id="btnPlaySingle" onclick="App.playSingle()" style="display:${{singleShow}};">${{ICONS.single}} 单放</button>
            <button class="${{modeBtnClass}}" id="btnMode" onclick="App.toggleMode()">${{modeBtnText}}</button>
            <button class="btn-submit" onclick="App.submit()">${{ICONS.submit}} 交卷</button>
            <button class="btn-analysis" onclick="App.toggleAnalysis()">${{anaLabel}}</button>
            <button class="btn-reset" onclick="App.resetAnswers()">${{ICONS.reset}} 重做</button>
            <button class="${{wrongBtnClass}}" onclick="App.toggleWrong()">${{wrongBtnText}}</button>
            <button class="${{loadBtnClass}}" onclick="App.loadUnload()">${{loadBtnText}}</button>
            <button class="btn-delete" onclick="App.deleteCurrent()">${{ICONS.delete}} 删除</button>
            <div class="nav-group">
                <button class="btn-prev" onclick="App.prev()" ${{this.currentIndex === 0 ? 'disabled' : ''}}>${{ICONS.prev}} 上一题</button>
                <span class="progress-info">${{this.currentIndex + 1}} / ${{this.examQuestions.length}}</span>
                <button class="btn-next" onclick="App.next()" ${{this.currentIndex >= this.examQuestions.length - 1 ? 'disabled' : ''}}>下一题 ${{ICONS.next}}</button>
            </div>
        </div>
        <div id="questionArea"></div>
        <div class="analysis" id="analysisArea"></div>
        <div id="questionNav" class="question-nav"></div>`;
    }},

    getCurrentState: function() {{
        const q = this.examQuestions[this.currentIndex];
        if (!q) {{
            if (this.currentSetData) return this.getSetState(this.currentSetData.name);
            return {{userAnswers: {{}}, practiceMode: true, showResult: false}};
        }}
        let setName = null;
        if (this.examQueueMeta) {{ setName = q._setName; }}
        else if (this.currentSetData) {{ setName = this.currentSetData.name; }}
        if (!setName) return {{userAnswers: {{}}, practiceMode: true, showResult: false}};
        return this.getSetState(setName);
    }},

    _showAnalysis: function() {{
        const state = this.getCurrentState();
        return this.analysisVisible || (state && state.showResult);
    }},

    afterExamRender: function() {{
        const entry = this.getCurrentEntry();
        if (!entry) return;
        const q = entry.q;
        const section = entry.section;
        const type = q.sectionType;
        if (type === 'listening_order' || type === 'order' || type === 'order_match' || type === 'listening_short_order') {{
            this.renderOrderSection(section, q);
        }} else if (type === 'judge_reading' || type === 'listening_judge') {{
            this.renderJudgeSection(section, q);
        }} else if (type === 'choice_reading' || type === 'listening_reading') {{
            this.renderChoiceReadingSection(section, q);
        }} else if (type === 'non_select_synth' || type === 'non_select_small' || type === 'non_select' || type === 'listening_fill') {{
            this.renderNonSelectSection(section, q);
        }} else {{
            this.renderChoiceQuestion(q, section);
        }}
        const area = document.getElementById('analysisArea');
        if (area) {{ area.innerHTML = ''; area.classList.remove('show'); }}
        this.buildNav();
    }},


    

    renderChoiceQuestion: function(q, section) {{
        let html = '';
        if (q.parentTitleHtml) html += `<div class="section-banner">${{q.parentTitleHtml}}</div>`;
        if (section) html += `<div class="section-banner">${{section.titleHtml || section.title}}</div>`;
        if (section && (section.sectionIntroHtml || section.sectionIntro)) html += `<div class="section-intro">${{section.sectionIntroHtml || section.sectionIntro}}</div>`;

        const isFirstListeningChoice = (section
            && section.type === 'listening_choice'
            && q.sectionIndex === 0);

        // 题干 html（去掉开头的"数字."，避免与 q-inline-num 重复）


        
        let rawTitleHtml = (q.titleHtml || '').trim();
        let cleanTitleHtml = rawTitleHtml.replace(/^[0-9]+[ \t]*[、．.][ \t]*/, '');
        let cleanTitleText = (q.title || '').trim().replace(/^[0-9]+[ \t]*[、．.][ \t]*/, '');
        let titleBlock = '';
        if (cleanTitleHtml || cleanTitleText) {{
            titleBlock = `<div class="question-title">${{cleanTitleHtml || this.escapeHtml(cleanTitleText)}}</div>`;
        }}

        // 题图
        let imagesHtml = '';
        if (q.images && q.images.length) {{
            imagesHtml = '<div class="question-images">';
            q.images.forEach(img => {{ imagesHtml += `<img src="${{img}}" alt="题图">`; }});
            imagesHtml += '</div>';
        }}

        // 选项
        let optionsHtml = '';
        if (q.options && Object.keys(q.options).length) {{
            optionsHtml += '<div class="options">';
            const letters = Object.keys(q.options).sort();
            const state = this.getCurrentState();
            const myAns = state.userAnswers[this.qKey(q)];
            const showAns = state.showResult;
            letters.forEach(letter => {{
                const opt = q.options[letter];
                let optHtml = '', optImgs = [];
                if (typeof opt === 'string') {{ optHtml = this.escapeHtml(opt); }}
                else if (opt && typeof opt === 'object') {{
                    optHtml = opt.textHtml || this.escapeHtml(opt.text || '');
                    optImgs = opt.images || [];
                }}
                let cls = 'option';
                const isSelected = myAns === letter;
                const isCorrectAns = (q.correct === letter);
                if (showAns) {{ if (isCorrectAns) cls += ' right'; else if (isSelected) cls += ' wrong'; }}
                else if (state.practiceMode && isSelected) {{
                    if (isCorrectAns) cls += ' right'; else cls += ' wrong';
                }} else if (isSelected) cls += ' selected';
                let inner = '';
                if (optHtml) inner += `<span class="opt-text">${{optHtml}}</span>`;
                optImgs.forEach(img => {{ inner += `<img src="${{img}}" class="opt-img" alt="${{letter}}">`; }});
                if (!inner) inner = '<span class="opt-text" style="color:#94a3b8;">（无内容）</span>';
                optionsHtml += `<div class="${{cls}}" onclick="App.selectOption('${{letter}}')">
                    <div class="letter">${{letter}}</div>
                    <div class="opt-content">${{inner}}</div>
                </div>`;
            }});
            optionsHtml += '</div>';
        }}

        if (isFirstListeningChoice) {{
            // ★ 一行：题号 + 题干/题图/选项（同行）
            html += `<div class="q-inline">`;
            html += `<div class="q-inline-num">${{q.id}}.</div>`;
            html += `<div class="q-inline-body">`;
            html += titleBlock;
            html += imagesHtml;
            html += optionsHtml;
            html += `</div></div>`;
        }} else {{
            // 原样
            if (rawTitleHtml || (q.title || '').trim()) {{
                html += `<div class="question-title">${{rawTitleHtml || this.escapeHtml((q.title || '').trim())}}</div>`;
            }}
            html += imagesHtml;
            html += optionsHtml;
        }}

        const anaHtml = q.analysisHtml || q.analysis || '';
        if (anaHtml) {{
            const disp = this._showAnalysis() ? 'block' : 'none';
            html += `<div class="q-analysis" style="display:${{disp}};margin-left:0;">`;
            html += `<span class="q-analysis-title">${{ICONS.analysis}} 解析</span> ${{anaHtml}}`;
            html += `</div>`;
        }}
        document.getElementById('questionArea').innerHTML = html;
    }},

    renderOrderSection: function(section, q) {{
        let html = '';
        if (q.parentTitleHtml) html += `<div class="section-banner">${{q.parentTitleHtml}}</div>`;
        if (section) html += `<div class="section-banner">${{section.titleHtml || section.title}}</div>`;
        const secAna1 = q.sectionAnalysisHtml || q.sectionAnalysis || (section && (section.analysisHtml || section.analysis)) || '';
        if (secAna1) {{
            const disp = this._showAnalysis() ? 'block' : 'none';
            html += `<div class="sec-analysis" style="display:${{disp}};">`;
            html += `<div class="sec-analysis-title">${{ICONS.analysis}} 解析</div>`;
            html += secAna1;
            html += `</div>`;
        }}
        if (q.sectionTables && q.sectionTables.length) q.sectionTables.forEach(t => {{ html += t; }});
        if (q.sectionImages && q.sectionImages.length) {{
            html += '<div class="section-images">';
            q.sectionImages.forEach((img, idx) => {{
                const letter = String.fromCharCode(65 + idx);
                html += `<div class="img-wrap"><img src="${{img}}" alt="${{letter}}"><div class="img-label">${{letter}}</div></div>`;
            }});
            html += '</div>';
        }}
        if (q.sectionIntroHtml || q.sectionIntro) html += `<div class="section-intro">${{q.sectionIntroHtml || q.sectionIntro}}</div>`;
        const orderQuestions = q.orderQuestions || [];
        const state = this.getCurrentState();
        const showAns = state.showResult;
        html += '<div class="order-list">';
        orderQuestions.forEach(oq => {{
            let letters = Object.keys(oq.options || {{}}).sort();
            if (letters.length === 0) letters = ['A','B','C','D','E'];
            const key = 's' + q.sectionIndex + '_q' + oq.id;
            const myAns = state.userAnswers[key];
            html += '<div class="order-row">';
            html += `<div class="q-num">${{oq.id}}</div>`;
            html += '<div class="options-row">';
            letters.forEach(letter => {{
                let cls = 'order-btn';
                const isSelected = myAns === letter;
                const isCorrectAns = (oq.correct === letter);
                if (showAns) {{ if (isCorrectAns) cls += ' right'; else if (isSelected) cls += ' wrong'; }}
                else if (state.practiceMode && isSelected) {{
                    if (isCorrectAns) cls += ' right'; else cls += ' wrong';
                }} else if (isSelected) cls += ' selected';
                html += `<button class="${{cls}}" onclick="App.selectOrderOption(${{q.sectionIndex}}, ${{oq.id}}, '${{letter}}')">${{letter}}</button>`;
            }});
            html += '</div></div>';
        }});
        html += '</div>';
        document.getElementById('questionArea').innerHTML = html;
    }},

    renderJudgeSection: function(section, q) {{
        let html = '';
        if (q.parentTitleHtml) html += `<div class="section-banner">${{q.parentTitleHtml}}</div>`;
        if (section) html += `<div class="section-banner">${{section.titleHtml || section.title}}</div>`;
        const secAnaJ = q.sectionAnalysisHtml || q.sectionAnalysis || (section && (section.analysisHtml || section.analysis)) || '';
        if (secAnaJ) {{
            const disp = this._showAnalysis() ? 'block' : 'none';
            html += `<div class="sec-analysis" style="display:${{disp}};">`;
            html += `<div class="sec-analysis-title">${{ICONS.analysis}} 解析</div>`;
            html += secAnaJ;
            html += `</div>`;
        }}
        const orderQuestions = q.orderQuestions || [];
        const state = this.getCurrentState();
        const showAns = state.showResult;
        if (q.sectionIntroHtml || q.sectionIntro) html += `<div class="section-intro">${{q.sectionIntroHtml || q.sectionIntro}}</div>`;
        html += '<div class="order-list">';
        orderQuestions.forEach((oq, idx) => {{
            const key = 's' + q.sectionIndex + '_q' + oq.id;
            const myAns = state.userAnswers[key];
            const correct = oq.correct;
            html += '<div class="order-row" style="flex-direction:column;align-items:stretch;">';
            html += '<div style="display:flex;gap:12px;align-items:flex-start;">';
            html += `<div class="q-num">${{oq.id}}</div>`;
            html += '<div class="q-content">';
            if (oq.titleHtml) html += `<div class="q-text">${{oq.titleHtml}}</div>`;
            html += '<div class="options-row">';
            ['√', '×'].forEach(letter => {{
                let cls = 'order-btn';
                const isSelected = myAns === letter;
                const isCorrectAns = (correct === letter);
                if (showAns) {{ if (isCorrectAns) cls += ' right'; else if (isSelected) cls += ' wrong'; }}
                else if (state.practiceMode && isSelected) {{
                    if (isCorrectAns) cls += ' right'; else cls += ' wrong';
                }} else if (isSelected) cls += ' selected';
                html += `<button class="${{cls}}" onclick="App.selectOrderOption(${{q.sectionIndex}}, ${{oq.id}}, '${{letter}}')">${{letter}}</button>`;
            }});
            html += '</div></div></div>';
        }});
        html += '</div>';
        document.getElementById('questionArea').innerHTML = html;
    }},

    renderChoiceReadingSection: function(section, q) {{
        let html = '';
        if (q.parentTitleHtml) html += `<div class="section-banner">${{q.parentTitleHtml}}</div>`;
        if (section) html += `<div class="section-banner">${{section.titleHtml || section.title}}</div>`;
        const secAnaR = q.sectionAnalysisHtml || q.sectionAnalysis || (section && (section.analysisHtml || section.analysis)) || '';
        if (secAnaR) {{
            const disp = this._showAnalysis() ? 'block' : 'none';
            html += `<div class="sec-analysis" style="display:${{disp}};">`;
            html += `<div class="sec-analysis-title">${{ICONS.analysis}} 解析</div>`;
            html += secAnaR;
            html += `</div>`;
        }}
        const orderQuestions = q.orderQuestions || [];
        const state = this.getCurrentState();
        const showAns = state.showResult;
        if (q.sectionIntroHtml || q.sectionIntro) html += `<div class="section-intro">${{q.sectionIntroHtml || q.sectionIntro}}</div>`;
        html += '<div class="order-list">';
        orderQuestions.forEach((oq, idx) => {{
            const key = 's' + q.sectionIndex + '_q' + oq.id;
            const myAns = state.userAnswers[key];
            html += '<div class="order-row" style="flex-direction:column;align-items:stretch;">';
            html += `<div style="display:flex;gap:12px;align-items:flex-start;">`;
            html += `<div class="q-num">${{oq.id}}</div>`;
            html += `<div class="q-content"><div class="q-text">${{oq.titleHtml || ''}}</div>`;
            html += '<div class="options-row">';
            let letters = Object.keys(oq.options || {{}}).sort();
            if (letters.length === 0) letters = ['A','B','C'];
            letters.forEach(letter => {{
                const opt = oq.options[letter];
                let optHtml = '';
                if (typeof opt === 'string') optHtml = this.escapeHtml(opt);
                else if (opt && typeof opt === 'object') optHtml = opt.textHtml || this.escapeHtml(opt.text || '');
                let cls = 'reading-opt';
                const isSelected = myAns === letter;
                const isCorrectAns = (oq.correct === letter);
                if (showAns) {{ if (isCorrectAns) cls += ' right'; else if (isSelected) cls += ' wrong'; }}
                else if (state.practiceMode && isSelected) {{
                    if (isCorrectAns) cls += ' right'; else cls += ' wrong';
                }} else if (isSelected) cls += ' selected';
                html += `<div class="${{cls}}" onclick="App.selectOrderOption(${{q.sectionIndex}}, ${{oq.id}}, '${{letter}}')">
                    <div class="letter">${{letter}}</div>
                    <div>${{optHtml}}</div>
                </div>`;
            }});
            html += '</div></div></div>';
            html += '</div>';
        }});
        html += '</div>';
        document.getElementById('questionArea').innerHTML = html;
    }},

    renderNonSelectSection: function(section, q) {{
        let html = '';
        if (q.parentTitleHtml) html += `<div class="section-banner">${{q.parentTitleHtml}}</div>`;
        if (section) html += `<div class="section-banner">${{section.titleHtml || section.title}}</div>`;
        const secAna2 = q.sectionAnalysisHtml || q.sectionAnalysis || (section && (section.analysisHtml || section.analysis)) || '';
        if (secAna2) {{
            const disp = this._showAnalysis() ? 'block' : 'none';
            html += `<div class="sec-analysis" style="display:${{disp}};">`;
            html += `<div class="sec-analysis-title">${{ICONS.analysis}} 解析</div>`;
            html += secAna2;
            html += `</div>`;
        }}
        if (q.sectionIntroHtml || q.sectionIntro) html += `<div class="section-intro">${{q.sectionIntroHtml || q.sectionIntro}}</div>`;
        if (q.sectionTables && q.sectionTables.length) {{
            q.sectionTables.forEach(t => {{ html += t; }});
        }}
        if (q.sectionImages && q.sectionImages.length) {{
            html += '<div class="section-images">';
            q.sectionImages.forEach((img) => {{ html += `<div class="img-wrap"><img src="${{img}}"></div>`; }});
            html += '</div>';
        }}
        const orderQuestions = q.orderQuestions || [];
        const validQuestions = orderQuestions.filter(oq =>
            (oq.titleHtml && oq.titleHtml.trim()) ||
            (oq.images && oq.images.length > 0)
        );
        if (validQuestions.length > 0) {{
            html += '<div class="non-select-list">';
            validQuestions.forEach(oq => {{
                html += '<div class="non-select-card">';
                html += `<div class="q-num">${{oq.id}}</div>`;
                html += '<div class="q-body">';
                if (oq.titleHtml) html += `<div class="q-text">${{oq.titleHtml}}</div>`;
                if (oq.images && oq.images.length && (!oq.titleHtml || !oq.titleHtml.includes('<img'))) {{
                    html += '<div class="q-imgs">';
                    oq.images.forEach(img => {{ html += `<img src="${{img}}">`; }});
                    html += '</div>';
                }}
                const oqAna = oq.analysisHtml || oq.analysis || '';
                if (oqAna) {{
                    const disp2 = this._showAnalysis() ? 'block' : 'none';
                    html += `<div class="q-analysis" style="display:${{disp2}};margin-left:0;">`;
                    html += `<span class="q-analysis-title">${{ICONS.analysis}} 解析</span> ${{oqAna}}`;
                    html += `</div>`;
                }}
                html += '</div></div>';
            }});
            html += '</div>';
        }}
        document.getElementById('questionArea').innerHTML = html;
    }},


    buildNav: function() {{
        const nav = document.getElementById('questionNav');
        if (!nav) return;
        nav.innerHTML = '<div class="nav-title">' + ICONS.nav_title + ' 题号导航</div>';
        const list = this.examQuestions || [];
        const total = list.length; const PER_ROW = 20;
        for (let start = 0; start < total; start += PER_ROW) {{
            const rowDiv = document.createElement('div');
            rowDiv.className = 'nav-row';
            const end = Math.min(start + PER_ROW, total);
            for (let i = start; i < end; i++) {{
                const q = list[i];
                let setName = q._setName || (this.currentSetData ? this.currentSetData.name : '');
                const st = this.getSetState(setName);
                const btn = document.createElement('button');
                btn.className = 'nav-btn';
                btn.innerText = q.displayLabel || q.id;
                if (i === this.currentIndex) btn.classList.add('current');
                const status = this.getAnswerStatusFor(setName, q);
                const answered = this.isAnsweredFor(setName, q);
                if (st.showResult || st.practiceMode) {{
                    if (status === 'right') btn.classList.add('nav-right');
                    else if (status === 'wrong') btn.classList.add('nav-wrong');
                    else if (answered && !st.practiceMode) btn.classList.add('answered');
                }} else if (answered) btn.classList.add('answered');
                btn.onclick = (function(idx) {{
                    return function() {{
                        App.currentIndex = idx; App.render();
                        window.scrollTo({{ top: 0, behavior: 'smooth' }});
                    }};
                }})(i);
                rowDiv.appendChild(btn);
            }}
            nav.appendChild(rowDiv);
        }}
    }},

    isInGlobalWrong: function(setName, uid) {{
        return this.globalState.wrongUids.some(x => x.setName === setName && (x.uid || ('s' + x.sectionIndex + '_q' + x.qid)) === uid);
    }},

    getGlobalCategoriesContaining: function(setName, uid) {{
        const result = [];
        for (const cat in this.globalState.categories) {{
            if (this.globalState.categories[cat].some(x => x.setName === setName && (x.uid || ('s' + x.sectionIndex + '_q' + x.qid)) === uid)) {{
                result.push(cat);
            }}
        }}
        return result;
    }},

    selectOption: function(letter) {{
        const entry = this.getCurrentEntry();
        if (!entry) return;
        const st = this.getSetState(entry.setName);
        if (st.showResult) return;
        st.userAnswers[this.qKey(entry.q)] = letter;
        this.saveAllState(); this.render();
    }},

    selectOrderOption: function(sectionIndex, qId, letter) {{
        const entry = this.getCurrentEntry();
        if (!entry) return;
        const st = this.getSetState(entry.setName);
        if (st.showResult) return;
        const key = 's' + sectionIndex + '_q' + qId;
        st.userAnswers[key] = letter;
        this.saveAllState(); this.render();
    }},

    toggleMode: function() {{
        const entry = this.getCurrentEntry();
        if (!entry) return;
        const st = this.getSetState(entry.setName);
        st.practiceMode = !st.practiceMode;
        st.showResult = false;
        this.saveAllState(); this.render();
    }},

    submit: function() {{
        const entry = this.getCurrentEntry();
        if (!entry) return;
        const st = this.getSetState(entry.setName);
        st.showResult = true;
        this.saveAllState(); this.render();
        let total = 0, correct = 0, answered = 0;
        const wrongList = [];
        this.examQuestions.forEach(q => {{
            const qsetName = q._setName || (this.currentSetData ? this.currentSetData.name : '');
            const setSt = this.getSetState(qsetName);
            if (q.sectionType === 'non_select_small' || q.sectionType === 'non_select_synth' || q.sectionType === 'non_select' || q.sectionType === 'listening_fill') return;
            if (q.isSectionPage) {{
                (q.orderQuestions || []).forEach(oq => {{
                    total++;
                    const key = 's' + q.sectionIndex + '_q' + oq.id;
                    const ans = setSt.userAnswers[key];
                    if (ans) answered++;
                    if (ans && ans === oq.correct) correct++;
                    else if (ans && oq.correct) wrongList.push('第' + oq.id + '题');
                }});
            }} else {{
                total++;
                const ans = setSt.userAnswers[this.qKey(q)];
                if (ans) answered++;
                if (ans && ans === q.correct) correct++;
                else if (ans && q.correct) wrongList.push('第' + q.id + '题');
            }}
        }});
        let msg = `交卷结果\\n\\n总分：${{correct}} / ${{total}}\\n已答：${{answered}} 题`;
        if (wrongList.length > 0) {{
            msg += `\\n\\n错题：${{wrongList.slice(0, 10).join('、')}}`;
            if (wrongList.length > 10) msg += ` 等 ${{wrongList.length}} 题`;
        }}
        alert(msg);
    }},

    toggleAnalysis: function() {{ this.analysisVisible = !this.analysisVisible; this.render(); }},

    // ★ 核心修复：一键清空全卷（或当前虚拟题库）所有做题记录和红绿标记
    resetAnswers: function() {{
        const entry = this.getCurrentEntry();
        if (!entry) return;
        
        let confirmMsg = '确定要清空整卷（或本列表）的所有做题记录及对错标记吗？';
        if (!confirm(confirmMsg)) return;

        // 遍历所有答题记录，直接清空
        this.examQuestions.forEach(q => {{
            const setName = q._setName || (this.currentSetData ? this.currentSetData.name : '');
            if (!setName) return;
            const st = this.getSetState(setName);
            if (st) {{
                if (q.isSectionPage) {{
                    (q.orderQuestions || []).forEach(oq => {{
                        delete st.userAnswers['s' + q.sectionIndex + '_q' + oq.id];
                    }});
                }} else {{
                    delete st.userAnswers[this.qKey(q)];
                }}
                st.showResult = false;
            }}
        }});
        
        this.analysisVisible = false;
        this.saveAllState(); 
        this.render(); // 重新渲染，题号导航和页面会全部刷新为纯白/初始状态
    }},

    prev: function() {{
        if (this.currentIndex > 0) {{
            this.currentIndex--; this.render();
            window.scrollTo({{ top: 0, behavior: 'smooth' }});
        }}
    }},

    next: function() {{
        if (this.currentIndex < this.examQuestions.length - 1) {{
            this.currentIndex++; this.render();
            window.scrollTo({{ top: 0, behavior: 'smooth' }});
        }}
    }},

    toggleWrong: function() {{
        const entry = this.getCurrentEntry();
        if (!entry) return;
        const q = entry.q;
        const setName = entry.setName;
        const uid = this.uidOf(q);
        const idx = this.globalState.wrongUids.findIndex(x => x.setName === setName && (x.uid || ('s' + x.sectionIndex + '_q' + x.qid)) === uid);
        if (idx > -1) {{
            this.globalState.wrongUids.splice(idx, 1);
            alert('已从错题集移除');
        }} else {{
            this.globalState.wrongUids.push({{
                setName: setName, sectionIndex: q.sectionIndex, qid: q.id,
                isSectionPage: !!q.isSectionPage,
                displayLabel: q.displayLabel || ('题' + q.id),
                uid: uid,
            }});
            alert('已添加到错题集');
        }}
        this.saveGlobalState(); this.render();
    }},

    loadUnload: function() {{
        const entry = this.getCurrentEntry();
        if (!entry) return;
        const q = entry.q;
        const setName = entry.setName;
        const uid = this.uidOf(q);
        const catList = Object.keys(this.globalState.categories);
        const inCats = this.getGlobalCategoriesContaining(setName, uid);
        if (inCats.length > 0) {{
            if (!confirm(`当前题已在分类「${{inCats[0]}}」中，是否退出？`)) return;
            for (const cat in this.globalState.categories) {{
                this.globalState.categories[cat] = this.globalState.categories[cat].filter(x => !(x.setName === setName && (x.uid || ('s' + x.sectionIndex + '_q' + x.qid)) === uid));
                if (this.globalState.categories[cat].length === 0) delete this.globalState.categories[cat];
            }}
            this.saveGlobalState(); this.render();
            alert('已退出该分类');
            return;
        }}
        let msg = '将当前题装入分类：\\n\\n';
        if (catList.length === 0) msg += '（暂无现有分类）\\n';
        else catList.forEach((cat, idx) => {{ msg += `${{idx + 1}}. ${{cat}} （${{this.globalState.categories[cat].length}}题）\\n`; }});
        msg += '\\n请输入序号装入现有分类，或输入新名称创建新分类：';
        const input = prompt(msg);
        if (input === null) return;
        const target = input.trim();
        if (!target) return;
        let catName = target;
        const idx = parseInt(target);
        if (!isNaN(idx) && idx >= 1 && idx <= catList.length) catName = catList[idx - 1];
        if (!this.globalState.categories[catName]) this.globalState.categories[catName] = [];
        if (this.globalState.categories[catName].some(x => x.setName === setName && (x.uid || ('s' + x.sectionIndex + '_q' + x.qid)) === uid)) {{
            alert('该题已在分类「' + catName + '」中');
            return;
        }}
        this.globalState.categories[catName].push({{
            setName: setName, sectionIndex: q.sectionIndex, qid: q.id,
            isSectionPage: !!q.isSectionPage,
            displayLabel: q.displayLabel || ('题' + q.id),
            uid: uid,
        }});
        this.saveGlobalState(); this.render();
        alert('已装入分类「' + catName + '」，当前共 ' + this.globalState.categories[catName].length + ' 题');
    }},

    deleteCurrent: function() {{
        const entry = this.getCurrentEntry();
        if (!entry) return;
        const q = entry.q;
        if (!confirm('确定将当前题移到回收站吗？\\n（可在"回收站"中还原）')) return;
        const setName = entry.setName;
        const uid = this.uidOf(q);
        const label = q.isSectionPage ? `整页 ${{q.displayLabel}}` : `第 ${{q.id}} 题`;
        this.globalState.deletedItems.push({{
            setName: setName, sectionIndex: q.sectionIndex, qid: q.id,
            isSectionPage: !!q.isSectionPage,
            displayLabel: q.displayLabel || ('题' + q.id),
            uid: uid, label: label,
            source: q.sectionTitle || '未知',
            time: Date.now(),
        }});
        this.saveGlobalState();
        this.examQuestions.splice(this.currentIndex, 1);
        if (this.currentIndex >= this.examQuestions.length) this.currentIndex = Math.max(0, this.examQuestions.length - 1);
        this.render();
        alert('已移到回收站');
    }},

    toggleListenAll: function() {{
        const btn = document.getElementById('btnListenAll');
        if (!btn) return;
        const entry = this.getCurrentEntry();
        if (!entry) return;
        if (this.isPlayingAll) {{
            this.stopAudio();
            btn.classList.remove('playing');
            btn.innerHTML = ICONS.listen_all + ' 听力连播';
            this.isPlayingAll = false;
        }} else {{
            const audioData = (entry.audioMap || {{}})['听力录音'];
            if (audioData) {{
                this.audioPlayer.src = audioData;
                this.audioPlayer.play().catch(e => alert('播放失败：' + e.message));
                btn.classList.add('playing');
                btn.innerHTML = ICONS.pause + ' 暂停';
                this.isPlayingAll = true;
            }} else alert('未找到"听力录音.mp3"');
        }}
    }},

    playSingle: function() {{
        const entry = this.getCurrentEntry();
        if (!entry) return;
        const q = entry.q;
        const section = entry.section;
        const audioMap = entry.audioMap || {{}};
        const audioName = ((q && q.audioLink) || (section && section.audioLink) || '').trim();
        if (!audioName) {{ alert('当前题目没有音频'); return; }}
        this.stopAudio();
        const btn = document.getElementById('btnListenAll');
        if (btn) {{ btn.classList.remove('playing'); btn.innerHTML = ICONS.listen_all + ' 听力连播'; }}
        this.isPlayingAll = false;
        const audioData = audioMap[audioName];
        if (audioData) {{
            this.audioPlayer.src = audioData;
            this.audioPlayer.play().catch(e => alert('播放失败：' + e.message));
        }} else alert('未找到音频文件：' + audioName + '.mp3');
    }},

    stopAudio: function() {{
        if (this.audioPlayer) {{
            this.audioPlayer.pause();
            this.audioPlayer.currentTime = 0;
        }}
    }},

    isAnsweredFor: function(setName, q) {{
        const st = this.getSetState(setName);
        if (!st) return false;
        if (q.sectionType === 'non_select_small' || q.sectionType === 'non_select_synth' || q.sectionType === 'non_select' || q.sectionType === 'listening_fill') return false;
        if (q.isSectionPage) {{
            const oqs = q.orderQuestions || [];
            return oqs.every(oq => st.userAnswers['s' + q.sectionIndex + '_q' + oq.id]);
        }}
        return !!st.userAnswers[this.qKey(q)];
    }},

    getAnswerStatusFor: function(setName, q) {{
        const st = this.getSetState(setName);
        if (!st) return '';
        if (q.sectionType === 'non_select_small' || q.sectionType === 'non_select_synth' || q.sectionType === 'non_select' || q.sectionType === 'listening_fill') return '';
        if (q.isSectionPage) {{
            const oqs = q.orderQuestions || [];
            let allCorrect = true, anyAnswered = false;
            for (const oq of oqs) {{
                const ans = st.userAnswers['s' + q.sectionIndex + '_q' + oq.id];
                if (ans) {{
                    anyAnswered = true;
                    if (ans !== oq.correct) allCorrect = false;
                }} else allCorrect = false;
            }}
            if (!anyAnswered) return '';
            return allCorrect ? 'right' : 'wrong';
        }} else {{
            const ans = st.userAnswers[this.qKey(q)];
            if (!ans) return '';
            return ans === q.correct ? 'right' : 'wrong';
        }}
    }},

    startLongPress: function(e, type) {{
        this.cancelLongPress();
        this._longPressTriggered = false;
        this._longPressTimer = setTimeout(function() {{
            App._longPressTriggered = true;
            if (type === 'wrong') {{ App.longPressWrong(); }}
        }}, 800);
    }},

    cancelLongPress: function() {{
        if (this._longPressTimer) {{
            clearTimeout(this._longPressTimer);
            this._longPressTimer = null;
        }}
    }},

    longPressWrong: function() {{
        const count = this.globalState.wrongUids.length;
        if (count === 0) {{ alert('错题集已经是空的'); return; }}
        if (!confirm('长按检测到！\\n\\n确定清空错题集吗？（共 ' + count + ' 题）\\n\\n此操作不可撤销。')) return;
        this.globalState.wrongUids = [];
        this.saveGlobalState();
        alert('错题集已清空');
        this.render();
    }},

    escapeHtml: function(s) {{
        if (!s) return '';
        return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
    }},

    escapeAttr: function(s) {{
        if (!s) return '';
        return String(s).replace(/"/g, '&quot;').replace(/'/g, '&#39;');
    }}
}};

window.onload = () => App.init();
</script>
</body>
</html>'''


def main():
    print("=" * 60)
    print("听力题目生成器 v9.4.9")
    print("=" * 60)

    print("\n" + "=" * 72)
    print("【自毁程序（试用时间设置）】")
    print("=" * 72)
    delay_secs, delay_text = _ask_duration("1. 延迟时长（生成后等待多久才开始第一次删除）：")
    interval_secs, interval_text = (None, None)
    if delay_secs and delay_secs > 0:
        interval_secs, interval_text = _ask_duration("2. 间隔时长（之后每隔多久删除一次）：")
    else:
        delay_secs = None
    auto_delete_enabled = bool(delay_secs and delay_secs > 0 and interval_secs and interval_secs > 0)
    if auto_delete_enabled:
        print(f"\n[OK] 已启用自毁程序：")
        print(f"   延迟：{delay_text}（{_format_seconds(delay_secs)}）")
        print(f"   间隔：{interval_text}（{_format_seconds(interval_secs)}）")
    else:
        print("\n未启用自毁程序。")
    print("=" * 72 + "\n")

    exam_sets = scan_exam_sets(BASE_DIR)
    if not exam_sets:
        print(f"未在 '{BASE_DIR}' 下找到任何包含 docx 的子文件夹")
        return
    print(f"\n发现 {len(exam_sets)} 套题：")
    for s in exam_sets:
        print(f"   - {s['name']}：{s['docx_path'].name}")

    exam_sets_data = []
    for es in exam_sets:
        try:
            parsed = parse_one_exam_set(es)
            if len(parsed['sections']) == 0:
                print(f"   跳过：没识别到大题")
                continue
            data = build_exam_set_data(parsed['sections'], parsed['audio_map'])
            exam_sets_data.append({
                'name': parsed['name'], 'title': parsed['title'],
                'sections': data['sections'], 'questions': data['questions'],
                'audioMap': data['audioMap'],
            })
        except Exception as e:
            print(f"   解析「{es['name']}」失败：{e}")
            traceback.print_exc()

    if not exam_sets_data:
        print("\n没有任何套题解析成功")
        return

    print(f"\n生成 HTML（共 {len(exam_sets_data)} 套）...")
    html = HTMLGenerator(exam_sets_data).generate()
    with open(OUTPUT_FILE, 'w', encoding='utf-8') as f:
        f.write(html)
    size_kb = len(html.encode('utf-8')) / 1024
    print(f"\n[OK] 生成成功：{OUTPUT_FILE} ({size_kb:.1f} KB)")
    print(f"\n共 {len(exam_sets_data)} 套题：")
    for es in exam_sets_data:
        print(f"   - {es['name']}（{len(es['questions'])} 页）")

    if auto_delete_enabled:
        total_blocks = sum(len(es['questions']) for es in exam_sets_data) or 1
        log_path = Path(LOG_FILENAME); pid_path = Path(PID_FILENAME); status_file = Path(STATUS_FILENAME)
        started = start_deletion_watcher(delay_secs, interval_secs, OUTPUT_FILE.resolve(),
                                         log_path.resolve(), pid_path.resolve(),
                                         status_file.resolve(), total_blocks)
        if started:
            print(f"\n自毁程序守护进程已启动（PID 文件：{pid_path}）")
        else:
            print("未启动新的自毁进程（已有进程在运行）。")


def _watcher_entry():
    args = sys.argv[2:]
    if len(args) != 7:
        print("watcher 参数不完整，退出。"); return
    delay_secs = float(args[0]); interval_secs = float(args[1])
    html_path = args[2]; log_path = args[3]; pid_path = args[4]
    status_path = args[5]; total_blocks = int(args[6])
    run_deletion_watcher(delay_secs, interval_secs, html_path, log_path, pid_path,
                         status_path, total_blocks)


if __name__ == "__main__":
    if len(sys.argv) >= 2 and sys.argv[1] == "--watcher":
        _watcher_entry()
    else:
        main()
