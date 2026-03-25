"""
hwp_win.py — Windows HWP COM 자동화 편집기

요구 사항:
  - Windows OS
  - 한글(HWP) v9.0 이상 설치 (HWPFrame.HwpObject COM 등록 필요)
  - pip install pywin32

사용법:
  from hwp_win import HwpWinEditor, hwp_com_available
  if hwp_com_available():
      editor = HwpWinEditor("path/to/file.hwp")
"""

import sys
from pathlib import Path
from typing import Optional

# ── COM 가용 여부 ──────────────────────────────────────────
_AVAILABLE = False
if sys.platform == "win32":
    try:
        import win32com.client as _win32
        import pythoncom as _com
        _AVAILABLE = True
    except ImportError:
        pass


def hwp_com_available() -> bool:
    """현재 환경에서 HWP COM 자동화 사용 가능 여부 반환"""
    return _AVAILABLE


# ── 헬퍼 ──────────────────────────────────────────────────
def _is_placeholder(text: str) -> bool:
    s = text.strip()
    return s in ("", "·", "•") or (len(s) <= 5 and "·" in s)


# ── Windows COM 편집기 ─────────────────────────────────────
class HwpWinEditor:
    """
    Windows HWP COM 자동화를 이용한 HWP 편집기.

    macOS/Linux에서는 사용 불가 — HwpEditor(hwp_edit.py)를 사용하세요.
    """

    def __init__(self, hwp_path: str):
        if not _AVAILABLE:
            raise RuntimeError(
                "HWP COM 자동화 불가 — Windows + 한글 설치 + pywin32 환경이 필요합니다.\n"
                "  pip install pywin32"
            )
        _com.CoInitialize()
        self._com_init = True
        self.hwp_path = str(Path(hwp_path).resolve())

        # HWP 인스턴스 생성
        self.hwp = _win32.gencache.EnsureDispatch("HWPFrame.HwpObject")

        # 일부 환경에서 필요한 파일 경로 보안 모듈 등록
        try:
            self.hwp.RegisterModule("FilePathCheckDLL", "FilePathCheckerModule")
        except Exception:
            pass

        # 파일 열기
        self.hwp.Open(self.hwp_path, "HWP", "forceopen:true")

        # 서버 모드: 창 숨김
        try:
            self.hwp.XHwpWindows.Item(0).Visible = False
        except Exception:
            pass

    # ── 내부 헬퍼 ──────────────────────────────────────────

    def _run(self, action: str) -> bool:
        try:
            return bool(self.hwp.Run(action))
        except Exception:
            return False

    def _insert_text(self, text: str):
        """현재 커서 위치에 텍스트 삽입"""
        act = self.hwp.CreateAction("InsertText")
        pset = act.CreateSet()
        pset.SetItem("Text", text)
        act.Execute(pset)

    def _scan_cells(self) -> list[dict]:
        """
        InitScan / GetText로 문서를 순회하여 표 셀 위치와 텍스트 반환.

        GetText() 반환 코드 (HWP 공식):
          0  — 스캔 종료
          1  — 일반 문단 텍스트
          2  — 표 내 셀 시작 / 셀 내 텍스트
          3  — 셀 구분자 (다음 셀)
          4  — 행 구분자 (다음 행)
          5  — 표 끝
          16 — 스캔 완료 (일부 버전)

        반환: [{"table": int, "row": int, "col": int, "text": str}, ...]
        """
        cells: list[dict] = []

        try:
            # 0 = 전체 문서, 0xFF = 모든 범위
            self.hwp.InitScan(0, 0xFF)

            table_idx = -1
            row = col = 0
            in_table  = False
            cell_buf: list[str] = []

            def _flush_cell():
                if in_table:
                    cells.append({
                        "table": table_idx,
                        "row":   row,
                        "col":   col,
                        "text":  "".join(cell_buf).strip(),
                    })
                cell_buf.clear()

            while True:
                ret, text = self.hwp.GetText()

                if ret in (0, 16):          # 스캔 종료
                    _flush_cell()
                    break

                if ret == 1:                # 일반 텍스트 또는 셀 내 텍스트
                    if in_table:
                        cell_buf.append(text)

                elif ret == 2:              # 표 시작 (첫 셀 진입)
                    in_table  = True
                    table_idx += 1
                    row = col = 0
                    cell_buf.clear()
                    if text:
                        cell_buf.append(text)

                elif ret == 3:              # 셀 구분 → 다음 셀
                    _flush_cell()
                    col += 1
                    cell_buf.clear()

                elif ret == 4:              # 행 구분 → 다음 행
                    _flush_cell()
                    row += 1
                    col  = 0
                    cell_buf.clear()

                elif ret == 5:              # 표 끝
                    _flush_cell()
                    in_table = False

        except Exception as e:
            raise RuntimeError(f"문서 스캔 오류: {e}") from e
        finally:
            try:
                self.hwp.ReleaseScan()
            except Exception:
                pass

        return cells

    def _goto_cell(self, table_idx: int, row: int, col: int):
        """
        table_idx번째 표의 (row, col) 셀로 커서를 이동.
        InitScan 방식으로 표 위치를 찾은 뒤 커서 좌표를 캡처,
        이후 SetPos로 정확히 이동한다.
        """
        target_pos = None

        try:
            self.hwp.InitScan(0, 0xFF)
            found = -1
            cur_row = cur_col = 0
            in_table = False

            while True:
                ret, _ = self.hwp.GetText()

                if ret in (0, 16):
                    break

                if ret == 2:                # 표 시작
                    found    += 1
                    cur_row   = 0
                    cur_col   = 0
                    in_table  = True

                    if found == table_idx and cur_row == row and cur_col == col:
                        target_pos = self.hwp.GetPos()  # (list_id, para, pos)
                        break

                elif ret == 3 and in_table: # 셀 구분
                    cur_col += 1
                    if found == table_idx and cur_row == row and cur_col == col:
                        target_pos = self.hwp.GetPos()
                        break

                elif ret == 4 and in_table: # 행 구분
                    cur_row += 1
                    cur_col  = 0
                    if found == table_idx and cur_row == row and cur_col == col:
                        target_pos = self.hwp.GetPos()
                        break

                elif ret == 5:              # 표 끝
                    in_table = False

        finally:
            try:
                self.hwp.ReleaseScan()
            except Exception:
                pass

        if target_pos is None:
            # Fallback: 커서 직접 이동 방식
            self._run("MoveDocBegin")
            t_found = -1
            for _ in range(100_000):
                if not self._run("FindCtrl"):
                    break
                try:
                    if self.hwp.CurCtrl.CtrlID == 0x74626c20:  # 'tbl '
                        t_found += 1
                        if t_found == table_idx:
                            self._run("TableFirstCell")
                            for _ in range(row):
                                self._run("TableLowerCell")
                            for _ in range(col):
                                self._run("TableRightCell")
                            return
                except Exception:
                    t_found += 1
                    if t_found == table_idx:
                        self._run("TableFirstCell")
                        for _ in range(row):
                            self._run("TableLowerCell")
                        for _ in range(col):
                            self._run("TableRightCell")
                        return
            raise ValueError(f"표 {table_idx}({row},{col}) 셀을 찾을 수 없습니다")

        # GetPos로 저장한 위치로 이동
        list_id, para, pos = target_pos
        self.hwp.SetPos(list_id, para, pos)

    # ── 공개 API (HwpEditor와 동일한 인터페이스) ────────────

    def all_text(self) -> list[dict]:
        """전체 문서 텍스트 (줄 단위)"""
        raw = self.hwp.GetTextFile("TEXT", "")
        return [
            {"record_idx": i, "text": line, "level": 1}
            for i, line in enumerate(raw.splitlines())
        ]

    def document_structure(self) -> list[dict]:
        """문서 구조 반환 (단순 줄 단위)"""
        return self.all_text()

    def make_cell_map(self) -> list[dict]:
        """편집 가능한 빈 셀 목록 반환"""
        raw_cells     = self._scan_cells()
        text_history: list[str] = []
        result:       list[dict] = []

        for c in raw_cells:
            txt = c["text"]
            if txt and not _is_placeholder(txt):
                text_history.append(txt)
                if len(text_history) > 10:
                    text_history.pop(0)

            if _is_placeholder(txt):
                ctx = " | ".join(text_history[-4:-1])
                result.append({
                    "cell_id":    len(result),
                    "record_idx": None,         # COM 모드에서는 미사용
                    "table_idx":  c["table"],
                    "row":        c["row"],
                    "col":        c["col"],
                    "context":    ctx,
                    "text":       txt,
                    "span":       1,
                })

        return result

    def fill(self, cell_map: list[dict], cell_id: int, text: str):
        """cell_id 셀에 text 저장 (비우려면 text='')"""
        cell = cell_map[cell_id]
        self._goto_cell(cell["table_idx"], cell["row"], cell["col"])

        # 셀 전체 선택 후 삭제
        self._run("SelectAll")
        self._run("Delete")

        if text:
            self._insert_text(text)

        cell["text"] = text

    def save(self, out_path: Optional[str] = None):
        """파일 저장"""
        target = out_path or self.hwp_path
        self.hwp.SaveAs(str(target), "HWP", "")

    def close(self):
        """HWP 인스턴스 및 COM 해제"""
        try:
            self.hwp.Quit()
        except Exception:
            pass
        if getattr(self, "_com_init", False):
            try:
                _com.CoUninitialize()
            except Exception:
                pass
            self._com_init = False

    def __del__(self):
        self.close()
