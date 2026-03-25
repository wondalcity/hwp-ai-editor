"""
hwpx_edit.py — HWPX 파일 읽기/쓰기 모듈

HWPX = ZIP 컨테이너 + XML (한컴 OWPML 표준 KS X 6101)
python-hwpx 라이브러리 사용 (pip install python-hwpx)
"""

import re
from pathlib import Path
import hwpx as _hwpx
from hwpx.oxml import HwpxOxmlTable


# ────────────────────────────────────────────────
# 셀 map 구성
# ────────────────────────────────────────────────

def _is_placeholder(text: str) -> bool:
    s = text.strip()
    return s in ('·', '', '•') or (len(s) <= 5 and '·' in s)


def _iter_tables(doc: _hwpx.HwpxDocument):
    """문서 내 모든 표를 순서대로 yield"""
    for sec in doc.sections:
        for para in sec.paragraphs:
            yield from para.tables


def build_cell_map_hwpx(doc: _hwpx.HwpxDocument) -> list[dict]:
    """
    HWPX 문서에서 편집 가능한 셀을 찾아 cell_map 반환.
    각 셀에 순차적 cell_id 부여.
    returns: [{cell_id, table_idx, row, col, context, text}, ...]
    """
    result = []
    text_history: list[str] = []

    for t_idx, table in enumerate(_iter_tables(doc)):
        for row_idx, row in enumerate(table.rows):
            for col_idx, cell in enumerate(row.cells):
                text = cell.text.strip()

                # 컨텍스트: 이전 셀 텍스트 최대 4개
                ctx = ' | '.join(text_history[-4:])

                if _is_placeholder(text) or text == '':
                    result.append({
                        'cell_id':   len(result),
                        'table_idx': t_idx,
                        'row':       row_idx,
                        'col':       col_idx,
                        'context':   ctx,
                        'text':      text,
                    })
                else:
                    t_clean = re.sub(r'[\s]+', ' ', text).strip()
                    if t_clean:
                        text_history.append(t_clean)
                        if len(text_history) > 10:
                            text_history.pop(0)

    return result


# ────────────────────────────────────────────────
# 셀 텍스트 수정
# ────────────────────────────────────────────────

def set_cell_text_hwpx(doc: _hwpx.HwpxDocument, tables: list,
                        table_idx: int, row: int, col: int, text: str):
    """tables[table_idx] 의 (row, col) 셀에 text 설정"""
    table = tables[table_idx]
    table.set_cell_text(row, col, text)


# ────────────────────────────────────────────────
# 공개 API
# ────────────────────────────────────────────────

class HwpxEditor:
    """HWPX 파일 직접 편집 인터페이스 (python-hwpx 기반)"""

    def __init__(self, hwpx_path: str):
        self.hwpx_path = hwpx_path
        self._doc = _hwpx.HwpxDocument.open(hwpx_path)
        self._tables: list[HwpxOxmlTable] = list(_iter_tables(self._doc))

    # ── 읽기 ──

    def make_cell_map(self) -> list[dict]:
        return build_cell_map_hwpx(self._doc)

    def all_text(self) -> list[dict]:
        result = []
        for sec_idx, sec in enumerate(self._doc.sections):
            for para in sec.paragraphs:
                txt = ''.join(run.text for run in para.runs if hasattr(run, 'text'))
                result.append({'text': txt, 'level': 0})
        return result

    def document_structure(self) -> list[dict]:
        """문단·표 혼합 구조 반환 (서버 호환용)"""
        items = []
        for sec in self._doc.sections:
            for para in sec.paragraphs:
                tables = list(para.tables)
                if tables:
                    for tbl in tables:
                        rows = tbl.rows
                        matrix = {}
                        for r_idx, row in enumerate(rows):
                            for c_idx, cell in enumerate(row):
                                matrix[f'{r_idx},{c_idx}'] = {
                                    'text':     cell.text,
                                    'texts':    [cell.text],
                                    'row_span': 1,
                                    'col_span': 1,
                                }
                        items.append({
                            'type':     'table',
                            'num_rows': len(rows),
                            'num_cols': max((len(r) for r in rows), default=0),
                            'cells':    matrix,
                        })
                else:
                    txt = ''.join(
                        run.text for run in para.runs if hasattr(run, 'text')
                    )
                    if txt.strip():
                        items.append({'type': 'para', 'text': txt, 'level': 0})
        return items

    # ── 쓰기 ──

    def fill(self, cell_map: list[dict], cell_id: int, text: str):
        """cell_id 셀에 text 저장. cell_map을 in-place 수정."""
        entry = cell_map[cell_id]
        t_idx = entry['table_idx']
        row   = entry['row']
        col   = entry['col']
        self._tables[t_idx].set_cell_text(row, col, text)
        entry['text'] = text

    def save(self, out_path: str | None = None):
        target = out_path or self.hwpx_path
        self._doc.save_to_path(target)

    @property
    def records(self):
        """HwpEditor 호환 — HWPX는 records 개념 없음"""
        return []
