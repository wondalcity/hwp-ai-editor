"""
HWP AI Editor — 파일 업로드 + 직접 편집
실행: python3 server.py
브라우저: http://localhost:8000

포맷별 동작:
  .hwp  (macOS/Linux) : hwp_edit.py  — OLE2 바이너리 인-플레이스 패치 (한글 설치 불필요)
  .hwp  (Windows)     : hwp_win.py   — HWP COM 자동화 (한글 + pywin32 설치 필요)
  .hwpx (모든 플랫폼)  : hwpx_edit.py — ZIP+XML 직접 편집 (python-hwpx)
"""

import os, sys, json, shutil
from pathlib import Path
from typing import AsyncGenerator

sys.path.insert(0, str(Path(__file__).parent))

import uvicorn
from fastapi import FastAPI, Request, UploadFile, File
from fastapi.responses import HTMLResponse, StreamingResponse, JSONResponse, FileResponse
import anthropic

from hwp_edit import HwpEditor, calc_new_span
from hwpx_edit import HwpxEditor

# ── 플랫폼 감지 (HWP 바이너리 모드) ─────────────────────────────
from hwp_win import hwp_com_available

if sys.platform == "win32" and hwp_com_available():
    from hwp_win import HwpWinEditor as _HwpEditorClass
    EDITOR_MODE = "windows-com"
else:
    _HwpEditorClass = HwpEditor          # type: ignore[assignment]
    EDITOR_MODE     = "macos-binary" if sys.platform == "darwin" else "binary"

# ─────────────────────────────────────────
# 경로 설정
# ─────────────────────────────────────────

WORK_DIR      = Path(__file__).parent / "work"
WORK_HWP      = WORK_DIR / "session.hwp"
WORK_HWPX     = WORK_DIR / "session.hwpx"
ORIG_HWP      = WORK_DIR / "session_original.hwp"   # 업로드 원본 백업 (패치 기준)
CELL_MAP_PATH = WORK_DIR / "cell_map.json"
WORK_DIR.mkdir(exist_ok=True)

app = FastAPI()

# ─────────────────────────────────────────
# 세션 상태 (업로드된 파일 기준)
# ─────────────────────────────────────────

_session: dict = {
    "editor":   None,    # HwpEditor (macOS) 또는 HwpWinEditor (Windows)
    "filename": None,    # 원본 파일명
    "cell_map": [],      # [{cell_id, record_idx, context, text, span}, ...]
}


def _save_cell_map():
    CELL_MAP_PATH.write_text(
        json.dumps(_session["cell_map"], ensure_ascii=False, indent=2)
    )


def _load_session_from_disk():
    """서버 재시작 시 기존 세션 복원"""
    try:
        # HWPX 세션 복원
        if WORK_HWPX.exists() and CELL_MAP_PATH.exists():
            editor = HwpxEditor(str(WORK_HWPX))
            _session["editor"]   = editor
            _session["cell_map"] = json.loads(CELL_MAP_PATH.read_text())
            _session["filename"] = "session.hwpx"
            return
        # HWP 세션 복원
        if WORK_HWP.exists() and CELL_MAP_PATH.exists():
            orig = str(ORIG_HWP) if ORIG_HWP.exists() else str(WORK_HWP)
            if _HwpEditorClass is HwpEditor:
                editor = HwpEditor(str(WORK_HWP), original_path=orig)
            else:
                editor = _HwpEditorClass(str(WORK_HWP))
            _session["editor"]   = editor
            _session["cell_map"] = json.loads(CELL_MAP_PATH.read_text())
            _session["filename"] = "session.hwp"
    except Exception:
        pass


def _reset_session():
    _session["editor"]   = None
    _session["filename"] = None
    _session["cell_map"] = []
    for p in (WORK_HWP, WORK_HWPX, ORIG_HWP, CELL_MAP_PATH):
        p.unlink(missing_ok=True)


# ─────────────────────────────────────────
# Claude API
# ─────────────────────────────────────────

def get_claude_client() -> anthropic.Anthropic:
    api_key = os.environ.get("ANTHROPIC_API_KEY", "")
    if not api_key:
        raise ValueError("ANTHROPIC_API_KEY가 설정되지 않았습니다.")
    return anthropic.Anthropic(api_key=api_key)


SYSTEM_PROMPT = """당신은 한글(HWP) 문서 편집을 도와주는 AI 비서입니다.

사용자가 문서의 특정 셀에 내용을 입력·수정·삭제하도록 요청합니다.

━━━ 텍스트 작성 원칙 (반드시 준수) ━━━

【서식 금지】
- text 필드에 마크다운 서식을 절대 사용하지 마세요.
  ✗ 금지: **굵게**, *이탤릭*, # 제목, - 항목, * 항목, > 인용, `코드`, --- 구분선
  ✓ 허용: 순수 텍스트, 줄바꿈(\n), 숫자 목록(1. 2. 3.)

【폰트·색상 지정 금지】
- HWP 문서에 이미 설정된 기본 폰트·크기·색상이 자동 적용됩니다.
- 별도로 폰트나 색상을 지정하거나 언급하지 마세요.

【자연스러운 한국어 문체】
- 공식 문서 작성 톤을 유지하세요 (격식체).
- 불필요한 특수문자(★, ◆, ▶ 등)를 남발하지 마세요.

【작성요령 우선 적용】
- 셀의 context(항목명·주변 텍스트)에 작성 방법이 명시되어 있으면 그 형식을 따르세요.
  예) "○○○ 기재", "해당 없으면 '-' 표기", "숫자만 입력" 등

━━━ 응답 형식 ━━━

1. 내용을 먼저 한국어로 설명한 뒤, 응답 끝에 JSON 블록을 포함하세요:
   ```json
   {"action": "fill", "cell_id": <int>, "text": "<순수 텍스트 내용>"}
   ```

2. 여러 셀을 채울 경우 JSON 블록을 여러 개 포함하세요.

3. 셀 삭제(내용 비우기)는 text를 빈 문자열로 지정하세요:
   ```json
   {"action": "fill", "cell_id": <int>, "text": ""}
   ```

4. 일반 질문은 JSON 없이 답변하세요.

5. cell_id는 반드시 아래 셀 목록에서 골라 사용하세요.
"""


import re as _re

def clean_text_for_hwp(text: str) -> str:
    """
    HWP 셀에 저장하기 전 마크다운 서식 제거.
    순수 텍스트만 남긴다.
    """
    if not text:
        return text

    # 굵게/이탤릭: **text** → text, *text* → text, __text__ → text
    text = _re.sub(r'\*{1,3}([^*\n]+?)\*{1,3}', r'\1', text)
    text = _re.sub(r'_{1,2}([^_\n]+?)_{1,2}', r'\1', text)

    # 인라인 코드: `code` → code
    text = _re.sub(r'`([^`\n]+?)`', r'\1', text)

    # ATX 제목: ## 제목 → 제목
    text = _re.sub(r'^#{1,6}\s+', '', text, flags=_re.MULTILINE)

    # 수평선: --- / *** / === (줄 전체) → 제거
    text = _re.sub(r'^\s*[-*=]{3,}\s*$', '', text, flags=_re.MULTILINE)

    # 인용: > 텍스트 → 텍스트
    text = _re.sub(r'^\s*>\s?', '', text, flags=_re.MULTILINE)

    # 마크다운 리스트 기호: - item / * item / + item → item (숫자 목록은 유지)
    text = _re.sub(r'^\s*[-*+]\s+', '', text, flags=_re.MULTILINE)

    # 링크: [text](url) → text
    text = _re.sub(r'\[([^\]]+)\]\([^)]+\)', r'\1', text)

    # 이미지: ![alt](url) → 제거
    text = _re.sub(r'!\[[^\]]*\]\([^)]+\)', '', text)

    # 줄바꿈을 공백으로 변환 (HWP 셀 내 멀티라인은 레코드 구조 복잡도를 유발하므로 단일 줄로 통합)
    text = _re.sub(r'\n+', ' ', text)

    return text.strip()


async def stream_claude(messages: list, cell_context: str) -> AsyncGenerator[str, None]:
    client = get_claude_client()

    full_messages = [
        {"role": "user", "content": f"[편집 가능 셀 목록]\n{cell_context}\n\n---\n{messages[0]['content']}"},
        *messages[1:]
    ]

    with client.messages.stream(
        model="claude-opus-4-6",
        max_tokens=4096,
        system=SYSTEM_PROMPT,
        messages=full_messages,
    ) as stream:
        for text in stream.text_stream:
            yield f"data: {json.dumps({'text': text}, ensure_ascii=False)}\n\n"

    yield "data: [DONE]\n\n"


# ─────────────────────────────────────────
# API 라우트
# ─────────────────────────────────────────

@app.get("/api/health")
def api_health():
    has_file = _session["editor"] is not None
    return JSONResponse({
        "ok":       True,
        "has_file": has_file,
        "filename": _session["filename"],
        "cells":    len(_session["cell_map"]),
        "mode":     EDITOR_MODE,          # "macos-binary" | "windows-com" | "binary"
    })


OLE2_MAGIC   = b'\xD0\xCF\x11\xE0\xA1\xB1\x1A\xE1'
HWPX_MAGIC   = b'PK'   # ZIP signature


@app.post("/api/upload")
async def api_upload(file: UploadFile = File(...)):
    """HWP / HWPX 파일 업로드 → 세션 초기화"""
    _reset_session()
    data = await file.read()

    fname = (file.filename or "").lower()
    is_hwpx = fname.endswith(".hwpx") or (len(data) >= 2 and data[:2] == HWPX_MAGIC)
    is_hwp  = fname.endswith(".hwp")  or (len(data) >= 8 and data[:8] == OLE2_MAGIC)

    if not is_hwpx and not is_hwp:
        return JSONResponse({"ok": False, "error": "HWP 또는 HWPX 파일만 지원합니다."}, status_code=400)

    try:
        if is_hwpx:
            WORK_HWPX.write_bytes(data)
            editor = HwpxEditor(str(WORK_HWPX))
        else:
            if len(data) < 8:
                return JSONResponse({"ok": False, "error": "파일이 너무 작습니다."}, status_code=400)
            WORK_HWP.write_bytes(data)
            ORIG_HWP.write_bytes(data)  # 원본 백업 — 저장 시 항상 이 파일 기준으로 패치
            if _HwpEditorClass is HwpEditor:
                editor = HwpEditor(str(WORK_HWP), original_path=str(ORIG_HWP))
            else:
                editor = _HwpEditorClass(str(WORK_HWP))

        cell_map = editor.make_cell_map()
        _session["editor"]   = editor
        _session["filename"] = file.filename
        _session["cell_map"] = cell_map
        _save_cell_map()

        return JSONResponse({
            "ok":      True,
            "filename": file.filename,
            "cells":   len(cell_map),
            "records": len(editor.records),
            "format":  "hwpx" if is_hwpx else "hwp",
        })
    except Exception as e:
        return JSONResponse({"ok": False, "error": str(e)}, status_code=500)


@app.post("/api/reset")
def api_reset():
    """세션 초기화 (새 파일 업로드 준비)"""
    _reset_session()
    return JSONResponse({"ok": True})


@app.get("/api/document")
def api_document():
    """전체 문서 텍스트 + 표 구조 반환 (문서 뷰어용)"""
    editor = _session["editor"]
    if editor is None:
        return JSONResponse({"error": "파일 없음"}, status_code=400)
    try:
        paras  = editor.all_text()
        items  = editor.document_structure()
        return JSONResponse({"paragraphs": paras, "items": items})
    except Exception as e:
        return JSONResponse({"error": str(e)}, status_code=500)


@app.get("/api/structure")
def api_structure():
    """편집 가능한 셀 목록 반환"""
    editor   = _session["editor"]
    cell_map = _session["cell_map"]
    if editor is None:
        return JSONResponse({"error": "파일 없음"}, status_code=400)
    try:
        result = []
        for cell in cell_map:
            # HWP 바이너리 모드: record_idx로 최신 텍스트 읽기
            # HWPX / Windows COM 모드: cell_map에 저장된 text 사용
            rec_idx = cell.get("record_idx")
            if rec_idx is not None and hasattr(editor, "records") and editor.records:
                if rec_idx < len(editor.records):
                    from hwp_edit import decode_text
                    current = decode_text(bytes(editor.records[rec_idx]["payload"]))
                else:
                    current = cell.get("text", "")
            else:
                current = cell.get("text", "")

            result.append({
                "cell_id":    cell["cell_id"],
                "record_idx": rec_idx,
                "context":    cell["context"],
                "text":       current,
                "span":       cell.get("span", 1),
            })
        return JSONResponse({"cells": result})
    except Exception as e:
        return JSONResponse({"error": str(e)}, status_code=500)


@app.post("/api/fill")
async def api_fill(request: Request):
    """cell_id 셀에 text 저장 (입력/수정/삭제)"""
    body   = await request.json()
    editor = _session["editor"]
    if editor is None:
        return JSONResponse({"ok": False, "error": "파일 없음"}, status_code=400)

    cell_id  = int(body.get("cell_id", -1))
    text     = clean_text_for_hwp(body.get("text", ""))
    cell_map = _session["cell_map"]

    if cell_id < 0 or cell_id >= len(cell_map):
        return JSONResponse({"ok": False, "error": f"cell_id {cell_id} 범위 초과"}, status_code=400)

    try:
        editor.fill(cell_map, cell_id, text)
        # 포맷에 맞는 파일에 저장
        if isinstance(editor, HwpxEditor):
            editor.save(str(WORK_HWPX))
        else:
            editor.save(str(WORK_HWP))
        _save_cell_map()

        return JSONResponse({
            "ok":       True,
            "cell_id":  cell_id,
            "new_span": cell_map[cell_id].get("span", 1),
        })
    except Exception as e:
        return JSONResponse({"ok": False, "error": str(e)}, status_code=400)


@app.post("/api/chat")
async def api_chat(request: Request):
    body         = await request.json()
    messages     = body.get("messages", [])
    cell_context = body.get("cell_context", "")

    return StreamingResponse(
        stream_claude(messages, cell_context),
        media_type="text/event-stream",
    )


@app.get("/api/export")
def api_export():
    """편집된 HWP/HWPX 파일 다운로드"""
    # HWPX 우선, 없으면 HWP
    if WORK_HWPX.exists():
        work_file = WORK_HWPX
        suffix = ".hwpx"
    elif WORK_HWP.exists():
        work_file = WORK_HWP
        suffix = ".hwp"
    else:
        return JSONResponse({"error": "파일 없음"}, status_code=400)

    filename = _session.get("filename") or f"output{suffix}"
    stem = Path(filename).stem
    out_name = f"{stem}_편집완료{suffix}"
    return FileResponse(
        str(work_file),
        media_type="application/octet-stream",
        filename=out_name,
    )


@app.get("/", response_class=HTMLResponse)
def root():
    return HTMLResponse(open(Path(__file__).parent / "static" / "index.html").read())


# ─────────────────────────────────────────
# 시작
# ─────────────────────────────────────────

if __name__ == "__main__":
    _load_session_from_disk()
    print("━" * 50)
    print("  HWP AI Editor")
    mode_labels = {
        "macos-binary":  "macOS  — 바이너리 인-플레이스 패치",
        "windows-com":   "Windows — HWP COM 자동화",
        "binary":        "바이너리 인-플레이스 패치",
    }
    print(f"  모드: {mode_labels.get(EDITOR_MODE, EDITOR_MODE)}")
    if _session["editor"]:
        print(f"  이전 세션 복원: {_session['filename']}")
    print("  브라우저: http://localhost:8000")
    print("━" * 50)
    uvicorn.run(app, host="127.0.0.1", port=8000, log_level="warning")
