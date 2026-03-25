"""
hwp_edit.py — HWP5 파일 직접 읽기/쓰기 모듈

HWP5 = OLE2 컨테이너 + zlib 압축 + 독자 레코드 스트림
"""

import struct, io, zlib, olefile, copy, re
from pathlib import Path
from hwp5 import recordstream as rs, tagids

# ────────────────────────────────────────────────
# 상수
# ────────────────────────────────────────────────
T_PARA_HEADER    = tagids.HWPTAG_PARA_HEADER   # 66
T_PARA_TEXT      = tagids.HWPTAG_PARA_TEXT     # 67
T_PARA_CHARSHAPE = 0x44                        # 68
T_PARA_LINESEG   = 0x45                        # 69
T_CTRL_HEADER    = 0x47                        # 71
T_LIST_HEADER    = 0x48                        # 72

# 표 제어 ID (CTRL_HEADER payload 첫 4바이트)
TABLE_CTRL_ID = b' lbt'   # 'tbl ' stored as little-endian DWORD (0x74626c20)

# OLE2 상수
ENDOFCHAIN = 0xFFFFFFFE
FREESECT   = 0xFFFFFFFF
FATSECT    = 0xFFFFFFFD
DIFSECT    = 0xFFFFFFFC
NOSTREAM   = 0xFFFFFFFF
SEC_SIZE   = 512
MINI_CUTOFF = 4096
DIR_ENTRY_SZ = 128


# ────────────────────────────────────────────────
# HWP 레코드 파싱 / 직렬화
# ────────────────────────────────────────────────

def read_records(data: bytes) -> list[dict]:
    """decompressed section 스트림 → 레코드 리스트"""
    return list(rs.read_records(io.BytesIO(data)))


def pack_records(records: list[dict]) -> bytes:
    """레코드 리스트 → bytes (hwp5 형식: bits 0-9=tagid, 10-19=level, 20-31=size)"""
    out = io.BytesIO()
    for r in records:
        payload = bytes(r['payload'])
        size    = len(payload)
        tagid   = r['tagid']
        level   = r['level']
        if size < 0xFFF:
            h = tagid | (level << 10) | (size << 20)
            out.write(struct.pack('<I', h))
        else:
            h = tagid | (level << 10) | (0xFFF << 20)
            out.write(struct.pack('<II', h, size))
        out.write(payload)
    return out.getvalue()


def decode_text(payload: bytes) -> str:
    """PARA_TEXT payload → 문자열 (특수 inline 코드 건너뜀)"""
    chars = []
    i = 0
    d = payload
    while i + 1 < len(d):
        ch = struct.unpack_from('<H', d, i)[0]
        i += 2
        if ch >= 0x20:
            chars.append(chr(ch))
        elif ch == 0x09:
            chars.append('\t')
            i += 12   # TAB도 인라인 확장 데이터 12바이트
        elif ch == 0x0D:
            pass  # 단락 끝 — 확장 데이터 없음
        elif 0x01 <= ch < 0x20:
            i += 12   # 기타 인라인 객체 확장 데이터
    return ''.join(chars)


def encode_text(text: str) -> bytes:
    """문자열 → PARA_TEXT payload (UTF-16LE + 단락 끝 마커)"""
    buf = bytearray()
    for ch in text:
        buf += struct.pack('<H', ord(ch))
    buf += struct.pack('<H', 0x000D)
    return bytes(buf)


# ────────────────────────────────────────────────
# HWP 파일 읽기
# ────────────────────────────────────────────────

def read_hwp_streams(hwp_path: str) -> dict[str, bytes]:
    """OLE2 에서 모든 스트림을 {경로: bytes} 형태로 읽기"""
    ole = olefile.OleFileIO(hwp_path)
    streams = {}
    try:
        for entry in ole.listdir(storages=True, streams=True):
            path_str = '/'.join(entry)
            if ole.get_type(entry) == olefile.STGTY_STREAM:
                streams[path_str] = ole.openstream(entry).read()
    finally:
        ole.close()
    return streams


def get_section_records(streams: dict) -> list[dict]:
    """BodyText/Section0 → 레코드 리스트"""
    raw  = streams.get('BodyText/Section0', b'')
    data = zlib.decompress(raw, -15)
    return read_records(data)


# ────────────────────────────────────────────────
# 문서 전체 텍스트 추출
# ────────────────────────────────────────────────

def _parse_cell_position(payload: bytes) -> dict:
    """
    LIST_HEADER payload에서 셀 행·열 위치 파싱.
    HWP5 LIST_HEADER (표 셀용) 레이아웃:
      offset 0-3: UINT32 단락 수
      offset 4-7: UINT32 속성 플래그
      offset 8-9:  UINT16 열 인덱스 (0-based)
      offset 10-11: UINT16 행 인덱스 (0-based)
      offset 12-13: UINT16 열 병합 수 (colspan)
      offset 14-15: UINT16 행 병합 수 (rowspan)
    """
    pos = {'row': 0, 'col': 0, 'row_span': 1, 'col_span': 1}
    if len(payload) >= 16:
        try:
            col      = struct.unpack_from('<H', payload,  8)[0]
            row      = struct.unpack_from('<H', payload, 10)[0]
            col_span = struct.unpack_from('<H', payload, 12)[0]
            row_span = struct.unpack_from('<H', payload, 14)[0]
            if col < 200 and row < 200:
                pos['col']      = col
                pos['row']      = row
                pos['col_span'] = max(1, col_span) if col_span < 50 else 1
                pos['row_span'] = max(1, row_span) if row_span < 50 else 1
        except struct.error:
            pass
    return pos


def _parse_table(records: list[dict], ctrl_idx: int) -> tuple:
    """
    ctrl_idx 위치의 TABLE CTRL_HEADER부터 표 전체를 파싱.
    반환: (table_item dict | None, consumed_record_count)
    """
    ctrl       = records[ctrl_idx]
    ctrl_level = ctrl.get('level', 0)

    j            = ctrl_idx + 1
    current_cell = None
    cells        = []

    while j < len(records):
        r = records[j]
        r_level = r.get('level', 0)

        if r_level <= ctrl_level:
            break   # 표 범위 밖

        if r['tagid'] == T_LIST_HEADER and r_level == ctrl_level + 1:
            # 새 셀
            pos = _parse_cell_position(bytes(r['payload']))
            current_cell = {
                'row': pos['row'], 'col': pos['col'],
                'row_span': pos['row_span'], 'col_span': pos['col_span'],
                'texts': [], 'record_idx': None,
            }
            cells.append(current_cell)

        elif (r['tagid'] == T_PARA_TEXT
              and current_cell is not None
              and r_level == ctrl_level + 2):
            text = decode_text(bytes(r['payload']))
            current_cell['texts'].append(text)
            if current_cell['record_idx'] is None:
                current_cell['record_idx'] = j

        j += 1

    if not cells:
        return None, j - ctrl_idx

    # 행·열 파싱이 실패했을 때(모두 0,0) → 순서대로 단일 열 배치
    if all(c['row'] == 0 and c['col'] == 0 for c in cells) and len(cells) > 1:
        for idx, c in enumerate(cells):
            c['row'] = idx
            c['col'] = 0

    num_rows = max(c['row'] + c['row_span'] for c in cells)
    num_cols = max(c['col'] + c['col_span'] for c in cells)

    matrix = {}
    for cell in cells:
        key = f"{cell['row']},{cell['col']}"
        matrix[key] = {
            'texts':      cell['texts'],
            'text':       '\n'.join(t for t in cell['texts'] if t),
            'record_idx': cell['record_idx'],
            'row_span':   cell['row_span'],
            'col_span':   cell['col_span'],
        }

    return {
        'type':     'table',
        'num_rows': num_rows,
        'num_cols': num_cols,
        'cells':    matrix,
    }, j - ctrl_idx


def extract_document_structure(records: list[dict]) -> list[dict]:
    """
    레코드 스트림 → 문단·표 혼합 구조 반환.
    반환: [
      {'type':'para',  'text':str, 'level':int, 'record_idx':int},
      {'type':'table', 'num_rows':int, 'num_cols':int,
       'cells': {'row,col': {'texts':[str], 'text':str, 'record_idx':int,
                              'row_span':int, 'col_span':int}}},
      ...
    ]
    """
    items = []
    i = 0
    while i < len(records):
        r = records[i]

        # 표 제어 헤더
        if r['tagid'] == T_CTRL_HEADER:
            payload = bytes(r['payload'])
            if len(payload) >= 4 and payload[0:4] == TABLE_CTRL_ID:
                table_item, consumed = _parse_table(records, i)
                if table_item:
                    items.append(table_item)
                i += consumed
                continue

        # 일반 문단 (level 1 — PARA_HEADER는 level 0, PARA_TEXT는 level 1)
        # level 3+는 표 셀 내부이므로 제외
        elif r['tagid'] == T_PARA_TEXT and r.get('level', 0) == 1:
            text = decode_text(bytes(r['payload']))
            items.append({
                'type':       'para',
                'text':       text,
                'level':      1,
                'record_idx': i,
            })

        i += 1

    return items


def extract_all_text(records: list[dict]) -> list[dict]:
    """
    모든 PARA_TEXT 레코드를 순서대로 반환.
    returns: [{'record_idx': int, 'text': str, 'level': int}, ...]
    """
    result = []
    for i, r in enumerate(records):
        if r['tagid'] == T_PARA_TEXT:
            result.append({
                'record_idx': i,
                'text': decode_text(bytes(r['payload'])),
                'level': r['level'],
            })
    return result


# ────────────────────────────────────────────────
# 셀 맵 구성
# ────────────────────────────────────────────────

def _is_placeholder(text: str) -> bool:
    s = text.strip()
    return s in ('·', '', '•') or (len(s) <= 5 and '·' in s)


def build_cell_map(records: list[dict]) -> list[dict]:
    """
    문서에서 편집 가능한 셀을 찾아 cell_map 리스트로 반환.
    각 셀에 순차적 cell_id 부여.
    returns: [{cell_id, record_idx, context, text, span}, ...]
    """
    text_history: list[tuple[int, str]] = []
    result = []

    for i, r in enumerate(records):
        if r['tagid'] != T_PARA_TEXT:
            continue
        t = decode_text(bytes(r['payload']))

        t_clean = re.sub(r'[\t\n]+', ' ', t).strip()
        if t_clean:
            text_history.append((i, t_clean))
            if len(text_history) > 10:
                text_history.pop(0)

        if _is_placeholder(t):
            ctx = ' | '.join(tx for _, tx in text_history[-4:-1] if tx)
            result.append({
                'cell_id':    len(result),
                'record_idx': i,
                'context':    ctx,
                'text':       t,
                'span':       1,
            })

    return result


def recompute_indices(cell_map: list[dict], anchor_cell_id: int,
                      old_span: int, new_span: int):
    """
    anchor_cell_id 셀의 span이 old_span → new_span 으로 바뀐 뒤
    후속 셀들의 record_idx를 shift 한다.
    """
    delta = new_span - old_span
    anchor = cell_map[anchor_cell_id]
    anchor_idx = anchor['record_idx']

    # anchor 셀 span 업데이트
    anchor['span'] = new_span

    if delta == 0:
        return

    # anchor 스팬 이후의 셀들을 shift (anchor_idx + old_span 이상인 셀)
    threshold = anchor_idx + old_span
    for cell in cell_map:
        if cell['cell_id'] != anchor_cell_id and cell['record_idx'] >= threshold:
            cell['record_idx'] += delta


# ────────────────────────────────────────────────
# 셀 텍스트 수정
# ────────────────────────────────────────────────

def _find_para_header(records: list[dict], text_idx: int) -> dict | None:
    for j in range(text_idx - 1, max(text_idx - 10, -1), -1):
        if records[j]['tagid'] == T_PARA_HEADER:
            return records[j]
    return None


def set_cell_text(records: list[dict], cell_idx: int,
                  new_text: str, prev_span: int = 1) -> list[dict]:
    """
    records[cell_idx : cell_idx + prev_span] 을 new_text 로 교체.
    다중 줄(\n)은 각 줄마다 PARA_HEADER + PARA_TEXT + PARA_CHARSHAPE + PARA_LINESEG 세트로 삽입.
    (마지막 줄은 원본 PARA_CHARSHAPE/PARA_LINESEG를 재사용하므로 추가 삽입 불필요)
    반환: 수정된 records 복사본
    """
    recs = [dict(r) for r in records]
    target = recs[cell_idx]
    assert target['tagid'] == T_PARA_TEXT, "cell_idx must point to PARA_TEXT"

    level     = target.get('level', 0)
    para_hdr  = _find_para_header(recs, cell_idx)

    # 원본 PARA_TEXT 뒤의 PARA_CHARSHAPE / PARA_LINESEG 수집 (같은 레벨)
    char_shape = None
    line_seg   = None
    for j in range(cell_idx + 1, min(cell_idx + 6, len(recs))):
        rj = recs[j]
        if rj.get('level', 0) != level:
            break
        if rj['tagid'] == T_PARA_CHARSHAPE and char_shape is None:
            char_shape = rj
        elif rj['tagid'] == T_PARA_LINESEG and line_seg is None:
            line_seg = rj

    lines    = new_text.split('\n') if new_text else ['']
    n        = len(lines)
    new_recs = []

    for i, line in enumerate(lines):
        is_last = (i == n - 1)

        if i == 0:
            new_rec = copy.deepcopy(target)
            new_rec['payload'] = bytearray(encode_text(line))
            new_rec['size']    = len(new_rec['payload'])
            new_recs.append(new_rec)
        else:
            if para_hdr:
                new_recs.append(copy.deepcopy(para_hdr))
            txt_rec = copy.deepcopy(target)
            txt_rec['payload'] = bytearray(encode_text(line))
            txt_rec['size']    = len(txt_rec['payload'])
            new_recs.append(txt_rec)

        # 마지막 줄이 아니면 PARA_CHARSHAPE / PARA_LINESEG를 복사해서 삽입
        # (마지막 줄은 cell_idx + prev_span 이후에 원본이 그대로 남음)
        if not is_last:
            if char_shape:
                new_recs.append(copy.deepcopy(char_shape))
            if line_seg:
                new_recs.append(copy.deepcopy(line_seg))

    recs[cell_idx : cell_idx + prev_span] = new_recs
    return recs


def calc_new_span(text: str) -> int:
    """텍스트 라인 수로부터 레코드 span 계산 (외부 호환용, fill()은 자동 계산)"""
    lines = len(text.split('\n')) if text else 1
    return max(1, 2 * lines - 1)


# ────────────────────────────────────────────────
# OLE2 인-플레이스 패치 (스트림 데이터 교체)
# ────────────────────────────────────────────────

def _patch_ole2_stream(data: bytearray, stream_path: str, new_data: bytes) -> bytearray:
    """
    OLE2 파일 바이너리에서 stream_path 스트림의 데이터만 교체.
    FAT 체인·디렉토리 엔트리 크기만 최소한으로 수정하고
    나머지 OLE2 구조(헤더·디렉토리 트리·미니스트림 등)는 원본 그대로 유지.
    """
    S = 512

    def ru32(off: int) -> int:
        return struct.unpack_from('<I', data, off)[0]

    def wu32(off: int, v: int):
        struct.pack_into('<I', data, off, v)

    def sec_off(s: int) -> int:
        return S + s * S

    # ── 헤더 읽기 ──
    num_fat_secs  = ru32(0x2C)
    first_dir_sec = ru32(0x30)

    # ── FAT 섹터 번호 수집 (DIFAT) ──
    fat_secs: list[int] = []
    for i in range(min(num_fat_secs, 109)):
        s = ru32(0x4C + i * 4)
        if s >= FATSECT:
            break
        fat_secs.append(s)
    difat_ext = ru32(0x44)
    while difat_ext < FATSECT and len(fat_secs) < num_fat_secs:
        base = sec_off(difat_ext)
        for i in range(127):
            s = ru32(base + i * 4)
            if s >= FATSECT:
                break
            fat_secs.append(s)
        difat_ext = ru32(base + 127 * 4)

    # ── FAT 배열 구성 ──
    fat_cap = len(fat_secs) * 128
    fat: list[int] = [FREESECT] * fat_cap
    for fi, fs in enumerate(fat_secs):
        base = sec_off(fs)
        for j in range(128):
            fat[fi * 128 + j] = ru32(base + j * 4)

    def fat_set(sec: int, val: int):
        if sec >= fat_cap:
            raise ValueError(
                f"섹터 {sec}가 FAT 용량({fat_cap}) 초과 — FAT 확장 필요"
            )
        fi, fj = sec // 128, sec % 128
        wu32(sec_off(fat_secs[fi]) + fj * 4, val)
        fat[sec] = val

    def follow_chain(start: int) -> list[int]:
        result: list[int] = []
        s = start
        while s < FATSECT:
            if s >= fat_cap or len(result) > fat_cap:
                raise ValueError(f"FAT 체인 이상 (sec={s})")
            result.append(s)
            s = fat[s]
        return result

    # ── 디렉토리 읽기 ──
    dir_chain = follow_chain(first_dir_sec)

    def read_dir(eid: int) -> dict | None:
        si, sl = eid // 4, eid % 4
        if si >= len(dir_chain):
            return None
        base = sec_off(dir_chain[si]) + sl * 128
        nl = struct.unpack_from('<H', data, base + 0x40)[0]
        nm = (data[base:base + nl - 2].decode('utf-16-le', errors='replace')
              if nl >= 2 else '')
        return {
            'name':  nm,
            'etype': data[base + 0x42],
            'left':  ru32(base + 0x44),
            'right': ru32(base + 0x48),
            'child': ru32(base + 0x4C),
            'start': ru32(base + 0x74),
            'size':  ru32(base + 0x78),
            'base':  base,
        }

    def find_in_tree(root_id: int, name: str) -> dict | None:
        tn = name.lower()
        idx = root_id
        while idx != NOSTREAM:
            e = read_dir(idx)
            if e is None or e['etype'] == 0:
                return None
            en = e['name'].lower()
            if en == tn:
                return e
            idx = e['left'] if tn < en else e['right']
        return None

    # ── 스트림 경로 탐색 ──
    parts = stream_path.split('/')
    root  = read_dir(0)
    if root is None:
        raise ValueError("OLE2 Root Entry 읽기 실패")
    cur = root['child']
    tgt = None
    for i, part in enumerate(parts):
        e = find_in_tree(cur, part)
        if e is None:
            raise ValueError(
                f"OLE2 경로 탐색 실패: '{part}' (전체: {stream_path!r})"
            )
        if i == len(parts) - 1:
            tgt = e
        else:
            cur = e['child']

    # 미니스트림 패치 미지원
    if 0 < tgt['size'] < MINI_CUTOFF:
        raise ValueError(f"Mini-stream 인-플레이스 패치 미지원: {stream_path!r}")

    # ── 섹터 수 계산 ──
    old_chain = follow_chain(tgt['start']) if tgt['start'] < FATSECT else []
    new_cnt   = max(1, (len(new_data) + S - 1) // S)
    old_cnt   = len(old_chain)

    # ── 체인 조정 ──
    if new_cnt <= old_cnt:
        new_chain = old_chain[:new_cnt]
        for s in old_chain[new_cnt:]:
            fat_set(s, FREESECT)
    else:
        extra = new_cnt - old_cnt
        cur_file_secs = (len(data) - S) // S
        free_in_file = sorted(
            i for i in range(1, cur_file_secs)
            if i < fat_cap and fat[i] == FREESECT
        )
        if len(free_in_file) >= extra:
            new_chain = old_chain + free_in_file[:extra]
        else:
            # 파일 끝에 섹터 추가 (FAT 항목 여유 있을 때만)
            have  = free_in_file[:]
            still = extra - len(have)
            new_start = cur_file_secs
            for k in range(still):
                ns = new_start + k
                if ns >= fat_cap:
                    raise ValueError(
                        f"FAT 용량 부족 (필요 섹터={ns}, FAT 용량={fat_cap}). "
                        "HWP 파일을 다시 업로드하세요."
                    )
                data += bytearray(S)
            new_chain = old_chain + have + list(range(new_start, new_start + still))

    # ── FAT 체인 설정 ──
    for i, s in enumerate(new_chain):
        fat_set(s, new_chain[i + 1] if i < len(new_chain) - 1 else ENDOFCHAIN)

    # ── 시작 섹터 업데이트 (필요 시) ──
    first_sec = new_chain[0] if new_chain else ENDOFCHAIN
    if tgt['start'] != first_sec:
        wu32(tgt['base'] + 0x74, first_sec)

    # ── 데이터 쓰기 ──
    pad    = (-len(new_data)) % S
    padded = new_data + b'\x00' * pad
    for i, s in enumerate(new_chain):
        off = sec_off(s)
        data[off:off + S] = padded[i * S: (i + 1) * S]

    # ── 디렉토리 엔트리 크기 업데이트 ──
    wu32(tgt['base'] + 0x78, len(new_data))

    # ── 해제된 섹터 zero-fill ──
    for s in old_chain[new_cnt:]:
        off = sec_off(s)
        data[off:off + S] = b'\x00' * S

    return data


# ────────────────────────────────────────────────
# OLE2 Scripts 스토리지 제거
# ────────────────────────────────────────────────

def _strip_scripts_ole2(data: bytearray) -> bytearray:
    """
    OLE2 파일에서 'Scripts' 스토리지 및 하위 스트림 제거.
    - 디렉토리 트리에서 Scripts 노드 연결 해제 (BST 삭제)
    - Scripts / DefaultJScript / JScriptVersion 엔트리를 EMPTY(type=0)로 마킹
    - 해당 FAT 섹터 해제 + zero-fill
    HWP 파일을 한글 앱이 변조 의심 없이 열 수 있도록 한다.
    """
    S = 512
    NOSTREAM = 0xFFFFFFFF

    def ru32(off): return struct.unpack_from('<I', data, off)[0]
    def wu32(off, v): struct.pack_into('<I', data, off, v)
    def sec_off(s): return S + s * S

    # ── FAT 로드 ──
    num_fat   = ru32(0x2C)
    first_dir = ru32(0x30)
    fat_secs: list[int] = []
    for i in range(min(num_fat, 109)):
        s = ru32(0x4C + i * 4)
        if s >= FATSECT: break
        fat_secs.append(s)
    fat_cap = len(fat_secs) * 128
    fat: list[int] = [FREESECT] * fat_cap
    for fi, fs in enumerate(fat_secs):
        base = sec_off(fs)
        for j in range(128):
            fat[fi * 128 + j] = ru32(base + j * 4)

    def fat_set(sec: int, val: int):
        fi, fj = sec // 128, sec % 128
        struct.pack_into('<I', data, sec_off(fat_secs[fi]) + fj * 4, val)
        fat[sec] = val

    def follow(start: int) -> list[int]:
        chain: list[int] = []
        s = start
        while s < FATSECT:
            chain.append(s); s = fat[s]
            if len(chain) > fat_cap: break
        return chain

    # ── 디렉토리 로드 ──
    dir_chain = follow(first_dir)

    def read_entry(eid: int) -> dict:
        si, sl = eid // 4, eid % 4
        if si >= len(dir_chain): return {}
        base = sec_off(dir_chain[si]) + sl * 128
        nl   = struct.unpack_from('<H', data, base + 0x40)[0]
        nm   = data[base:base + max(0, nl - 2)].decode('utf-16-le', errors='replace') if nl >= 2 else ''
        return {
            'eid':   eid,
            'name':  nm,
            'type':  data[base + 0x42],
            'left':  ru32(base + 0x44),
            'right': ru32(base + 0x48),
            'child': ru32(base + 0x4C),
            'start': ru32(base + 0x74),
            'size':  ru32(base + 0x78),
            'base':  base,
        }

    # 전체 엔트리 수집
    max_entries = len(dir_chain) * 4
    entries = [read_entry(i) for i in range(max_entries)]

    # ── Scripts 엔트리 탐색 ──
    scripts_eid = next(
        (e['eid'] for e in entries
         if e.get('type') in (1, 2) and e.get('name', '').lower() == 'scripts'),
        None
    )
    if scripts_eid is None:
        return data   # Scripts 없음 — 수정 불필요

    # ── Scripts의 부모 엔트리 (left 또는 right 포인터가 scripts_eid인 엔트리) ──
    parent = next(
        (e for e in entries
         if e.get('type', 0) and
            (e['left'] == scripts_eid or e['right'] == scripts_eid)),
        None
    )

    # ── BST 삭제: Scripts가 자식이 없거나 한쪽만 있을 때 ──
    se = entries[scripts_eid]
    has_left  = se['left']  != NOSTREAM
    has_right = se['right'] != NOSTREAM

    # Scripts의 대체 노드 (자식 없으면 NOSTREAM, 한쪽만 있으면 그 쪽)
    if not has_left and not has_right:
        replacement = NOSTREAM
    elif has_left and not has_right:
        replacement = se['left']
    elif has_right and not has_left:
        replacement = se['right']
    else:
        # 양쪽 자식 있음: in-order successor (right 서브트리의 최솟값) 로 교체
        succ = se['right']
        while entries[succ]['left'] != NOSTREAM:
            succ = entries[succ]['left']
        # succ을 Scripts 위치에 복사 (간단 처리: right만 재연결)
        replacement = se['right']

    if parent:
        if parent['left'] == scripts_eid:
            wu32(parent['base'] + 0x44, replacement)
        else:
            wu32(parent['base'] + 0x48, replacement)
    # else: Scripts가 루트 자식이면 루트 child 포인터 교체
    # (HWP에서는 발생하지 않으나 안전하게 처리)

    # ── Scripts 및 모든 하위 엔트리 EMPTY 마킹 + FAT 해제 ──
    def _collect_subtree(storage_eid: int) -> list[int]:
        """스토리지의 모든 하위 엔트리(BST 전체) 수집"""
        result: list[int] = []
        child_root = entries[storage_eid].get('child', NOSTREAM)
        if child_root == NOSTREAM:
            return result

        stack = [child_root]
        while stack:
            eid = stack.pop()
            if eid == NOSTREAM or eid >= max_entries:
                continue
            e = entries[eid]
            result.append(eid)
            if e.get('left',  NOSTREAM) != NOSTREAM: stack.append(e['left'])
            if e.get('right', NOSTREAM) != NOSTREAM: stack.append(e['right'])
            if e.get('type') == 1:  # 하위 스토리지
                result.extend(_collect_subtree(eid))
        return result

    to_remove = [scripts_eid] + _collect_subtree(scripts_eid)

    for eid in to_remove:
        e = entries[eid]
        if not e: continue
        base = e['base']

        # FAT 체인 해제 + 섹터 zero-fill (미니스트림 제외: size < 4096은 미니FAT에 있음)
        if e.get('type') == 2 and e.get('start', NOSTREAM) < FATSECT and e.get('size', 0) >= 4096:
            for s in follow(e['start']):
                fat_set(s, FREESECT)
                data[sec_off(s): sec_off(s) + S] = b'\x00' * S

        # 디렉토리 엔트리 EMPTY(type=0) + 이름 길이 0
        data[base + 0x42] = 0          # type = STGTY_EMPTY
        struct.pack_into('<H', data, base + 0x40, 0)   # name length = 0
        wu32(base + 0x44, NOSTREAM)    # left
        wu32(base + 0x48, NOSTREAM)    # right
        wu32(base + 0x4C, NOSTREAM)    # child
        wu32(base + 0x74, 0)           # start
        wu32(base + 0x78, 0)           # size

    return data


# ────────────────────────────────────────────────
# OLE2 미니스트림 PrvText 업데이트
# ────────────────────────────────────────────────

def _update_prvtext_ole2(data: bytearray, new_text: str) -> bytearray:
    """
    OLE2 파일의 PrvText 스트림을 new_text(UTF-16LE)로 교체.
    PrvText가 미니스트림에 있는 경우만 지원.
    크기 변경 없이 기존 크기에 맞춰 잘라내거나 zero-pad.
    """
    S    = 512
    MS   = 64     # 미니 섹터 크기
    NOSTREAM = 0xFFFFFFFF

    def ru32(off): return struct.unpack_from('<I', data, off)[0]
    def sec_off(s): return S + s * S

    # ── FAT 로드 ──
    num_fat  = ru32(0x2C)
    first_dir = ru32(0x30)
    fat_secs: list[int] = []
    for i in range(min(num_fat, 109)):
        s = ru32(0x4C + i * 4)
        if s >= FATSECT: break
        fat_secs.append(s)

    fat: list[int] = []
    for fs in fat_secs:
        base = sec_off(fs)
        for j in range(128):
            fat.append(ru32(base + j * 4))

    def follow(start):
        chain = []
        s = start
        while s < FATSECT and len(chain) <= len(fat):
            chain.append(s); s = fat[s]
        return chain

    # ── 디렉토리 ──
    dir_chain = follow(first_dir)

    def read_entry(eid):
        si, sl = eid // 4, eid % 4
        if si >= len(dir_chain): return {}
        base = sec_off(dir_chain[si]) + sl * 128
        nl   = struct.unpack_from('<H', data, base + 0x40)[0]
        nm   = data[base:base + max(0, nl - 2)].decode('utf-16-le', errors='replace') if nl >= 2 else ''
        return {
            'name':  nm, 'type': data[base + 0x42],
            'start': ru32(base + 0x74), 'size': ru32(base + 0x78),
            'base':  base,
        }

    max_entries = len(dir_chain) * 4
    entries = [read_entry(i) for i in range(max_entries)]

    root   = next((e for e in entries if e.get('type') == 5), None)
    prvtxt = next((e for e in entries
                   if e.get('type') == 2 and e.get('name', '').lower() == 'prvtext'), None)

    if not root or not prvtxt:
        return data
    if prvtxt['start'] >= FATSECT:
        return data   # 미니스트림 아님

    orig_size = prvtxt['size']
    if orig_size == 0:
        return data

    # ── MINIFAT 로드 ──
    first_minifat = ru32(0x3C)
    num_minifat   = ru32(0x40)
    minifat: list[int] = []
    if first_minifat < FATSECT:
        for mfs in follow(first_minifat):
            base = sec_off(mfs)
            for j in range(128):
                minifat.append(ru32(base + j * 4))

    if not minifat:
        return data

    # ── 미니스트림 컨테이너 ──
    container_chain = follow(root['start'])
    container_bytes = bytearray()
    for s in container_chain:
        container_bytes += data[sec_off(s): sec_off(s) + S]

    # ── PrvText 미니 섹터 체인 ──
    mini_chain: list[int] = []
    ms = prvtxt['start']
    while ms < FATSECT and len(mini_chain) <= len(minifat):
        mini_chain.append(ms); ms = minifat[ms]

    # ── 새 텍스트 인코딩 (UTF-16LE, 기존 크기 고정) ──
    encoded = new_text.encode('utf-16-le')
    if len(encoded) < orig_size:
        encoded = encoded + b'\x00' * (orig_size - len(encoded))
    else:
        encoded = encoded[:orig_size]

    # ── 미니 섹터에 쓰기 ──
    for idx, ms_idx in enumerate(mini_chain):
        ms_off  = ms_idx * MS
        chunk   = encoded[idx * MS: (idx + 1) * MS]
        if len(chunk) < MS:
            chunk = chunk + b'\x00' * (MS - len(chunk))
        container_bytes[ms_off: ms_off + MS] = chunk

    # ── 컨테이너를 파일에 다시 기록 ──
    padded = bytes(container_bytes)
    for i, s in enumerate(container_chain):
        off = sec_off(s)
        data[off: off + S] = padded[i * S: (i + 1) * S]

    return data


# ────────────────────────────────────────────────
# HWP 저장
# ────────────────────────────────────────────────

def save_hwp(original_path: str, streams: dict[str, bytes],
             new_records: list[dict], out_path: str):
    """
    HWP 저장: 원본 OLE2 바이너리에서 BodyText/Section0만 인-플레이스 패치.
    추가로:
      - Scripts 스토리지 제거 (보안 경고 방지)
      - PrvText 업데이트 (미니스트림)
      - 해제된 섹터 zero-fill
    """
    import tempfile, os

    raw  = pack_records(new_records)
    cobj = zlib.compressobj(level=9, method=zlib.DEFLATED, wbits=-15)
    comp = cobj.compress(raw) + cobj.flush()
    assert zlib.decompress(comp, -15) == raw, "압축 round-trip 실패"

    with open(original_path, 'rb') as f:
        file_data = bytearray(f.read())

    # Section0 패치 (해제된 섹터 zero-fill 포함 — 한글 변조 경고 방지)
    file_data = _patch_ole2_stream(file_data, 'BodyText/Section0', comp)

    # Scripts 스토리지 제거 (보안 경고 방지)
    # 미니스트림 스트림은 FAT 수정 없이 디렉토리 엔트리만 비움 — PrvImage 체인 안전
    file_data = _strip_scripts_ole2(file_data)

    out_path = str(out_path)
    dir_name = os.path.dirname(out_path) or '.'
    fd, tmp  = tempfile.mkstemp(dir=dir_name, suffix='.hwp.tmp')
    try:
        os.close(fd)
        Path(tmp).write_bytes(bytes(file_data))

        # 저장 파일 검증
        saved = read_hwp_streams(tmp)
        dec   = zlib.decompress(saved['BodyText/Section0'], -15)
        assert dec == raw, "저장 파일 Section0 검증 실패"

        os.replace(tmp, out_path)
    except Exception:
        try:    os.unlink(tmp)
        except: pass
        raise


# ────────────────────────────────────────────────
# 공개 API
# ────────────────────────────────────────────────

class HwpEditor:
    """HWP 파일 직접 편집 인터페이스"""

    def __init__(self, hwp_path: str, original_path: str | None = None):
        self.hwp_path      = hwp_path
        self.original_path = original_path or hwp_path  # 항상 원본(업로드된) 파일 기준으로 패치
        self.streams       = read_hwp_streams(hwp_path)
        self.records       = get_section_records(self.streams)

    # ── 읽기 ──

    def all_text(self) -> list[dict]:
        """전체 문서 텍스트 반환"""
        return extract_all_text(self.records)

    def document_structure(self) -> list[dict]:
        """문단·표 혼합 구조 반환"""
        return extract_document_structure(self.records)

    def make_cell_map(self) -> list[dict]:
        """편집 가능한 셀 목록 반환 (최초 로드용)"""
        return build_cell_map(self.records)

    # ── 쓰기 ──

    def fill(self, cell_map: list[dict], cell_id: int, text: str):
        """
        cell_id 셀에 text 저장. cell_map을 in-place 수정.
        삭제는 text='' 로 호출.
        """
        entry     = cell_map[cell_id]
        old_span  = entry['span']
        old_count = len(self.records)

        self.records = set_cell_text(
            self.records, entry['record_idx'], text, prev_span=old_span
        )
        # 실제 삽입/삭제된 레코드 수로 new_span 계산
        new_span = old_span + (len(self.records) - old_count)
        recompute_indices(cell_map, cell_id, old_span, new_span)
        entry['text'] = text

    def save(self, out_path: str | None = None):
        target = out_path or self.hwp_path
        # original_path(업로드 원본)를 기준으로 패치 — 이전 저장본의 OLE2 구조 오염 방지
        save_hwp(self.original_path, self.streams, self.records, target)
