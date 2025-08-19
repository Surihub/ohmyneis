# app.py — 나이스 페이지엑셀 전처리 (클릭형 매핑, 학생별 집계 + 내보내기 옵션)
import re
from io import BytesIO

import pandas as pd
import streamlit as st
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.pagebreak import Break
from openpyxl.styles import Alignment  # (중복 제거)

# ============================== 헬퍼 ============================== #
def norm(s: str) -> str:
    return re.sub(r"\s+", "", str(s or "")).lower()

def is_blank(x) -> bool:
    t = str(x).strip().lower()
    return (t == "") or (t in {"nan", "none"})

def read_any(file):
    """xlsx/csv를 dict[sheet_name] -> DataFrame 형태로 로드"""
    if file.type == "text/csv":
        return {"CSV": pd.read_csv(file, header=None, dtype=str)}
    return pd.read_excel(file, sheet_name=None, header=None, dtype=str, engine="openpyxl")

def find_header_rows(df: pd.DataFrame, marker: str):
    """marker가 포함된 행 인덱스들을 반환"""
    idxs, filled = [], df.fillna("")
    for i in range(len(filled)):
        row_text = " | ".join(map(str, filled.iloc[i, :]))
        if marker and marker in row_text:
            idxs.append(i)
    return idxs

def slice_pages(df: pd.DataFrame, header_rows):
    """헤더행을 포함하여 다음 헤더 직전까지 페이지로 나눔"""
    if not header_rows:
        return [df.copy()]
    pages = []
    for k, h in enumerate(header_rows):
        end = header_rows[k + 1] if k + 1 < len(header_rows) else len(df)
        pages.append(df.iloc[h:end, :].copy())
    return pages

def _sanitize_sheetname(name: str) -> str:
    s = re.sub(r'[\\/*?:\[\]]', "_", str(name))
    return s[:31] if len(s) > 31 else s

def _px_to_excel_width(px: int) -> float:
    """픽셀 값을 엑셀 열 너비로 근사 변환(Calibri 11 기준)"""
    return max(0, (px - 5) / 7)

# =================== 엑셀 내보내기: 한 시트(행=페이지) =================== #
def to_excel_bytes_one_row_per_page(
    df: pd.DataFrame,
    sheet_name: str = "결과",
    activity_col_name: str = "활동_합치기",
    activity_width_px: int = 600,
) -> bytes:
    bio = BytesIO()
    with pd.ExcelWriter(bio, engine="openpyxl") as w:
        df.to_excel(w, index=False, sheet_name=sheet_name)
        ws = w.sheets[sheet_name]

        # 헤더 고정/반복 + 인쇄 설정
        ws.freeze_panes = "A2"
        ws.print_title_rows = "1:1"
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 1
        ws.page_setup.orientation = "portrait"

        # 인쇄 영역
        last_row = df.shape[0] + 1
        last_col = get_column_letter(df.shape[1])
        ws.print_area = f"A1:{last_col}{last_row}"

        # 행마다 페이지 나누기
        for r in range(2, last_row):
            ws.row_breaks.append(Break(id=r))

        # 여백
        ws.page_margins.left = ws.page_margins.right = 0.3
        ws.page_margins.top = ws.page_margins.bottom = 0.5

        # 활동 열 너비/줄바꿈 적용
        if activity_col_name in df.columns:
            col_idx = list(df.columns).index(activity_col_name) + 1
            col_letter = get_column_letter(col_idx)
            ws.column_dimensions[col_letter].width = _px_to_excel_width(activity_width_px)
            for r in range(1, last_row + 1):  # 헤더 + 모든 데이터 셀
                ws[f"{col_letter}{r}"].alignment = Alignment(wrap_text=True, vertical="top")

    bio.seek(0)
    return bio.read()

# =================== 엑셀 내보내기: 학생별 시트 분리 =================== #
def to_excel_bytes_split_by_student(
    df: pd.DataFrame,
    id_col: str,                  # 번호/학번 열
    name_col: str,                # 이름 열
    base_sheet_title: str = "학생별",
    activity_col_name: str = "활동_합치기",
    activity_width_px: int = 600,
) -> bytes:
    bio = BytesIO()
    with pd.ExcelWriter(bio, engine="openpyxl") as w:
        # 목차
        df[[id_col, name_col]].to_excel(w, index=False, sheet_name=base_sheet_title)
        ws0 = w.sheets[base_sheet_title]
        ws0.freeze_panes = "A2"

        used = {base_sheet_title}
        for _, row in df.iterrows():
            sid = str(row.get(id_col, "")).strip()
            nm_ = str(row.get(name_col, "")).strip()
            base = _sanitize_sheetname(f"{sid}_{nm_}" if sid else nm_ or "학생")

            nm, n = base, 1
            while nm in used:
                n += 1
                nm = _sanitize_sheetname(f"{base}_{n}")
            used.add(nm)

            one = pd.DataFrame([row])
            one.to_excel(w, index=False, sheet_name=nm)
            ws = w.sheets[nm]

            # 보기/출력 세팅
            ws.freeze_panes = "A2"
            ws.print_title_rows = "1:1"
            ws.sheet_properties.pageSetUpPr.fitToPage = True
            ws.page_setup.fitToWidth = 1
            ws.page_setup.fitToHeight = 1
            ws.page_setup.orientation = "portrait"
            last_col = get_column_letter(len(one.columns))
            ws.print_area = f"A1:{last_col}2"
            ws.page_margins.left = ws.page_margins.right = 0.3
            ws.page_margins.top = ws.page_margins.bottom = 0.5

            # 활동 열 너비/줄바꿈 적용
            if activity_col_name in one.columns:
                col_idx = list(one.columns).index(activity_col_name) + 1
                col_letter = get_column_letter(col_idx)
                ws.column_dimensions[col_letter].width = _px_to_excel_width(activity_width_px)
                for r in (1, 2):  # 헤더, 데이터 1행
                    ws[f"{col_letter}{r}"].alignment = Alignment(wrap_text=True, vertical="top")

    bio.seek(0)
    return bio.read()

# ============================== 앱 UI ============================== #
st.set_page_config(page_title="나이스 페이지엑셀 전처리", page_icon="🧹", layout="wide")
st.title("🧹 나이스 페이지 엑셀 전처리")

# ✅ 여기서 업로드 이후 사용설명 안내
st.success("""
이 앱은 나이스 페이지 형식의 성적/생활기록 엑셀을 전처리해 학생별 한 행으로 합쳐줍니다.  
1. **데이터 미리보기 탭**: 인적사항 열(학년/번호/이름 등)과 특기사항 관련 열을 선택하세요.  
2. **결과/다운로드 탭**: 페이지별 잘린 데이터가 학생별로 합쳐지고, 최종 미리보기를 확인할 수 있습니다.  
3. **내보내기 옵션**:  
- 한 시트에 모두 출력(행당 한 페이지)  
- 학생별 시트 분리 (시트명 = 번호_이름)  
4. **활동_합치기 열 너비**: 사이드바에서 원하는 픽셀 단위로 지정할 수 있으며, 줄바꿈과 상단 정렬이 적용됩니다.
""")


with st.sidebar:
    file = st.file_uploader("파일 업로드 (.xlsx / .csv)", type=["xlsx", "csv"])
    if not file:
        st.success("좌측에서 파일을 업로드하세요.")
        st.stop()

    header_marker = st.text_input("헤더 마커(페이지 시작 문자열)", value="성  명")
    agg_mode = "이어붙이기"
    join_sep = st.text_input("잘린 페이지 근처 부분 합치기", value="/")
    within_row_sep = "\n"
    activity_width_px = st.number_input("‘활동_합치기’ 열 너비(px)", min_value=200, max_value=2000, value=600, step=10)




if not file:
    st.info("좌측에서 파일을 업로드하세요.")
    st.stop()

with st.spinner("파일 읽는 중..."):
    sheets = read_any(file)

tab1, tab2 = st.tabs(["데이터 미리보기 & 전처리", "결과/다운로드"])

# ------------------ 탭1: 헤더 선택 ------------------ #
with tab1:
    st.info("""
    **[탭1: 데이터 미리보기 & 열 선택]**  
    - 업로드한 데이터에서 헤더(열 이름)를 자동 탐지합니다.  
    - '인적사항 열' → 학년, 반, 번호, 성명 등을 선택하세요.  
    - '특기사항 관련 열' → 독서활동, 특기사항, 활동내용 등 기록이 들어있는 열을 선택하세요.  
    👉 선택한 특기사항 열들은 한 행에서 먼저 합쳐지고, 이후 학생별로 다시 합쳐집니다.
    """)

    st.subheader("🧩 데이터 미리보기")
    first_sname = next(iter(sheets))
    first_df = sheets[first_sname]

    header_rows = find_header_rows(first_df, header_marker)
    hdr_idx = header_rows[0] if header_rows else 0
    if not header_rows:
        st.warning("헤더 마커를 찾지 못했습니다. 표 첫 행을 헤더로 간주합니다.")

    st.write(first_df)
    header_labels = first_df.iloc[hdr_idx, :].fillna("").astype(str).tolist()
    header_labels = [x for x in header_labels if x.strip()]

    SYN_INFO = {
        "학년": ["학년"],
        "학년도": ["학년도", "년도", "연도"],
        "반": ["반", "학급", "학반"],
        "번호": ["번호", "학번", "출석번호"],
        "이름": ["성명", "성  명", "이름"],
    }

    def guess_one(cands):
        for c in cands:
            for h in header_labels:
                if norm(c) == norm(h) or norm(c) in norm(h) or norm(h) in norm(c):
                    return h
        return None

    defaults_info = {k: guess_one(v) for k, v in SYN_INFO.items()}
    default_note = None
    for cand in ["특기사항", "독서활동상황", "독서활동 상황", "활동내용", "내용", "도서명", "제목"]:
        hit = guess_one([cand])
        if hit:
            default_note = hit
            break

    st.subheader("🧩 열 선택하기")
    c1, c2 = st.columns(2)
    with c1:
        info_cols = st.multiselect(
            "인적사항 열(여러 개 선택: 학년/학년도/반/번호/이름 등)",
            options=header_labels,
            default=list(dict.fromkeys([x for x in defaults_info.values() if x])),
            help="선택한 열들을 키로 사용하여 학생별 1행으로 집계합니다.",
        )
    with c2:
        activity_cols = st.multiselect(
            "특기사항 관련 열(여러 개 선택)",
            options=header_labels,
            default=[default_note] if default_note else [],
            help="이 열들을 한 행에서 먼저 합쳐 '활동'으로 만들고 학생별로 다시 합칩니다.",
        )

    if not activity_cols:
        st.info("특기사항 관련 열을 최소 1개 이상 선택하세요.")

# ------------------ 탭2: 처리 & 내보내기 ------------------ #
with tab2:
    st.info("""
    **[탭2: 페이지 추출 & 집계]**  
    - 나이스 페이지 잘림 현상을 자동으로 감지하고 이어붙입니다.  
    - 동일 학생(학년+번호+성명 기준)의 특기사항을 한 행으로 합칩니다.  
    - 연속된 행은 '잘린 페이지 근처 합치기' 구분자로, 떨어진 행은 '여러 행 활동 합치기' 구분자로 연결됩니다.  
    - 최종 집계된 데이터는 아래 미리보기 표에서 확인할 수 있습니다.
    """)

    st.subheader("📦 페이지 추출 · 정제 · 학생별 1행 집계 & 내보내기")
    if not activity_cols:
        st.error("특기사항 관련 열이 선택되지 않았습니다.")
        st.stop()

    def page_extract(pg: pd.DataFrame) -> pd.DataFrame:
        if pg.empty:
            return pd.DataFrame()
        header = pg.iloc[0, :].fillna("").astype(str).tolist()
        idx_map = {norm(v): i for i, v in enumerate(header) if norm(v)}
        body = pg.iloc[1:, :].copy().fillna("")

        def idx_of(label: str):
            key = norm(label)
            idx = idx_map.get(key)
            if idx is None:
                cand = [i for i, v in enumerate(header) if key in norm(v) or norm(v) in key]
                idx = cand[0] if cand else None
            return idx

        out = pd.DataFrame()
        for col in info_cols:
            i = idx_of(col)
            out[col] = body.iloc[:, i].astype(str) if i is not None and i < body.shape[1] else ""

        idx_list = [idx_of(c) for c in activity_cols]
        row_vals = []
        for _, r in body.iterrows():
            vals = []
            for i in idx_list:
                if i is not None and i < body.shape[1]:
                    v = str(r.iat[i]).strip()
                    if not is_blank(v):
                        vals.append(v)
            row_vals.append(within_row_sep.join(vals) if vals else "")
        out["활동"] = row_vals
        return out

    all_parts = []
    for sname, df in sheets.items():
        hdrs = find_header_rows(df, header_marker)
        for p_idx, pg in enumerate(slice_pages(df, hdrs), 1):
            part = page_extract(pg)
            if part.empty:
                continue
            part["__source__"] = f"{sname}#p{p_idx}"
            all_parts.append(part)

    if not all_parts:
        st.error("페이지를 추출하지 못했습니다. 헤더 마커/선택 열을 확인하세요.")
        st.stop()

    merged = pd.concat(all_parts, ignore_index=True)
    merged = merged[~merged["활동"].apply(is_blank)].reset_index(drop=True)
    merged["__idx__"] = merged.index

    for col in info_cols:
        merged[col] = (
            merged[col]
            .replace(r"^\s*$", pd.NA, regex=True)
            .replace(["nan", "NaN", "NONE", "None"], pd.NA)
            .ffill()
        )

    KEY_FIELDS = ["학년", "번호", "성명"]
    key_cols = [c for c in KEY_FIELDS if c in merged.columns]
    for c in key_cols:
        merged[c] = merged[c].astype(str).str.replace(r"\s+", "", regex=True)

    def _find_col(cols, target_kor):
        t = re.sub(r"\s+", "", target_kor)
        for c in cols:
            if re.sub(r"\s+", "", c) == t:
                return c
        return None

    id_col   = _find_col(merged.columns, "번호")
    name_col = _find_col(merged.columns, "성명") or _find_col(merged.columns, "성  명")
    group_keys = [c for c in [id_col, name_col] if c]

    if id_col is not None:
        merged[id_col] = merged[id_col].astype(str).str.replace(r"\s+", "", regex=True)
    if name_col is not None:
        merged[name_col] = merged[name_col].astype(str).str.replace(r"\s+", "", regex=True)

    def _clean(v: str) -> str:
        return re.sub(r"\s+", " ", str(v)).strip()

    def _first_nonblank(s: pd.Series) -> str:
        for v in s:
            if _clean(v):
                return _clean(v)
        return ""

    def _join_with_gap(g: pd.DataFrame, col="활동", idx="__idx__") -> str:
        sub = g[[col, idx]].copy()
        sub[col] = sub[col].astype(str).map(_clean)
        sub = sub[sub[col] != ""].sort_values(idx)

        _cont_sep = join_sep if join_sep is not None else ""
        _gap_sep  = within_row_sep if within_row_sep is not None else "\n"

        out, prev = [], None
        for i, txt in zip(sub[idx], sub[col]):
            if prev is None:
                out.append(txt)
            else:
                sep = _cont_sep if (i - prev) <= 1 else _gap_sep
                out.append(sep + txt)
            prev = i

        s = "".join(out)
        if agg_mode.startswith("고유화"):
            seen, uniq = set(), []
            for line in s.split(_gap_sep):
                if line not in seen:
                    seen.add(line); uniq.append(line)
            s = _gap_sep.join(uniq)
        return s

    if group_keys:
        info_keep = [c for c in info_cols if c in merged.columns and c not in group_keys]

        def _agg_student(g: pd.DataFrame) -> pd.Series:
            row = {}
            for k in group_keys:
                row[k] = _first_nonblank(g[k])
            row["활동_합치기"] = _join_with_gap(g, col="활동", idx="__idx__")
            for c in info_keep:
                row[c] = _first_nonblank(g[c])
            row["__source__"] = ", ".join(sorted(set(g["__source__"])))
            return pd.Series(row)

        final_result = (
            merged.groupby(group_keys, dropna=False, sort=False)
                  .apply(_agg_student)
                  .reset_index(drop=True)
        )
    else:
        final_result = merged.rename(columns={"활동": "활동_합치기"}).copy()

    final_result = final_result.iloc[:, :-1]
    st.dataframe(final_result, use_container_width=True, height=380)

    # ===== 내보내기 =====
    st.subheader("⬇ 내보내기")

    st.info("""
    **[엑셀 내보내기 옵션]**  
    - **한 시트에 모두 출력(행당 한 페이지)**: 전체 데이터를 한 시트에 넣되, 각 학생 행마다 페이지 나누기를 설정합니다.  
    - **학생별로 시트 분리**: 학생마다 별도의 시트가 생성되며, 시트명은 '번호_이름' 형식입니다.  
    - **활동_합치기 열 너비(px)**: 사이드바에서 원하는 픽셀 단위로 지정하세요. 자동 줄바꿈과 상단 정렬이 적용됩니다.  
    👉 최종 결과는 `.xlsx` 파일로 다운로드할 수 있습니다.
    """)

    export_mode = st.radio(
        "출력 방식 선택",
        ["한 시트에 모두 출력(행당 한 페이지)", "학생별로 시트 분리"],
        index=0,
        horizontal=True,
    )

    def _pick_default(colnames, keywords):
        for k in keywords:
            for c in colnames:
                if re.sub(r"\s+", "", k) in re.sub(r"\s+", "", c):
                    return c
        return colnames[0] if colnames else None

    colnames = list(final_result.columns)
    name_col_default = _pick_default(colnames, ["성명", "성  명"])
    id_col_default   = _pick_default(colnames, ["번호"])

    if export_mode == "학생별로 시트 분리":
        id_col = st.selectbox(
            "ID 열(번호/학번)", options=colnames,
            index=colnames.index(id_col_default) if id_col_default in colnames else 0,
        )
        name_col = st.selectbox(
            "이름 열", options=colnames,
            index=colnames.index(name_col_default) if name_col_default in colnames else 0,
        )
        fn = st.text_input("파일명(.xlsx)", value="나이스_학생별시트.xlsx")
        xbytes = to_excel_bytes_split_by_student(
            final_result,
            id_col=id_col,
            name_col=name_col,
            base_sheet_title="학생별",
            activity_col_name="활동_합치기",
            activity_width_px=int(activity_width_px),
        )
    else:
        fn = st.text_input("파일명(.xlsx)", value="나이스_전처리_통합.xlsx")
        xbytes = to_excel_bytes_one_row_per_page(
            final_result,
            sheet_name="결과",
            activity_col_name="활동_합치기",
            activity_width_px=int(activity_width_px),
        )


    st.download_button(
        "엑셀(.xlsx) 다운로드",
        data=xbytes,
        file_name=fn if fn.endswith(".xlsx") else f"{fn}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True,
    )
