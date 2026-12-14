import json
import re
from datetime import date

import pandas as pd


# =========================================================
# 기본 설정
# =========================================================

EXCEL_FILE = "Article search.xlsx"
HTML_FILE = "index.html"

# 엑셀 업로드 날짜와 실행 날짜가 같다는 전제
today = pd.Timestamp(date.today()).normalize()
week_end = today + pd.Timedelta(days=6)

today_str = today.strftime("%Y-%m-%d")
week_end_str = week_end.strftime("%Y-%m-%d")


# =========================================================
# 공통 변환 함수
# =========================================================

def safe_text(value, default=""):
    if pd.isna(value):
        return default
    return str(value).strip()


def safe_int(value, default=0):
    if pd.isna(value):
        return default
    try:
        return int(float(value))
    except (ValueError, TypeError):
        return default


def safe_float(value, default=0):
    if pd.isna(value):
        return default
    try:
        return float(value)
    except (ValueError, TypeError):
        return default


def safe_date_text(value):
    """
    날짜, YYYYMMDD 숫자/문자열, Excel 날짜 일련번호를
    YYYY-MM-DD 형식으로 변환한다.
    """
    if pd.isna(value) or str(value).strip() == "":
        return ""

    if isinstance(value, (int, float)) and not isinstance(value, bool):
        if float(value) == 0:
            return ""
        text = (
            str(int(value))
            if float(value).is_integer()
            else str(value)
        )
    else:
        text = str(value).strip()

    if re.fullmatch(r"\d{8}(?:\.0+)?", text):
        parsed = pd.to_datetime(
            text[:8],
            format="%Y%m%d",
            errors="coerce"
        )
    elif re.fullmatch(r"\d{4,5}(?:\.0+)?", text):
        parsed = pd.to_datetime(
            float(text),
            unit="D",
            origin="1899-12-30",
            errors="coerce"
        )
    else:
        parsed = pd.to_datetime(value, errors="coerce")

    if pd.isna(parsed) or parsed.year < 2000:
        return ""

    return parsed.strftime("%Y-%m-%d")


# =========================================================
# 엑셀 시트 읽기
# =========================================================

print(f"[INFO] Excel file: {EXCEL_FILE}")
print(f"[INFO] Dashboard date: {today_str}")
print(f"[INFO] Dashboard range: {today_str} ~ {week_end_str}")

df_data = pd.read_excel(EXCEL_FILE, sheet_name="Data")
df_roi = pd.read_excel(EXCEL_FILE, sheet_name="ROI")
df_shp = pd.read_excel(EXCEL_FILE, sheet_name="SHP")

DATA_DATE_COLUMN = "Planned Logistics Receiving(Date)"
SHP_CSM_COLUMN = "Csm Id"
SHP_CW_COLUMN = "Column101"

if DATA_DATE_COLUMN not in df_data.columns:
    raise KeyError(
        f"Data 시트에 '{DATA_DATE_COLUMN}' 열이 없습니다."
    )

if SHP_CSM_COLUMN not in df_shp.columns:
    raise KeyError(
        f"SHP 시트에 '{SHP_CSM_COLUMN}' 열이 없습니다."
    )

if SHP_CW_COLUMN not in df_shp.columns:
    raise KeyError(
        f"SHP 시트에 '{SHP_CW_COLUMN}' 열이 없습니다."
    )

df_data["rcv_date"] = pd.to_datetime(
    df_data[DATA_DATE_COLUMN],
    errors="coerce"
).dt.normalize()


# =========================================================
# ROI → 아티클 데이터
# =========================================================

roi_json = []

for _, row in df_roi.iterrows():
    item_no = (
        str(safe_int(row.get("ItemNo")))
        if pd.notna(row.get("ItemNo"))
        else ""
    )

    pa = (
        str(safe_int(row.get("PA")))
        if pd.notna(row.get("PA"))
        else ""
    )

    roi_json.append({
        "itemNo": item_no,
        "itemName": safe_text(row.get("ItemName")),
        "pa": pa,
        "latestRcvDate": safe_date_text(
            row.get("LatestRcvDate")
        ),
        "qty": safe_int(row.get("LatestQty")),
        "csmId": safe_text(row.get("CSM id")),
        "ssd": safe_date_text(row.get("SSD")),
        "eds": safe_date_text(row.get("EDS")),
        "type": safe_text(row.get("TYPE")),
    })


# =========================================================
# Data → CSM ID 매핑
# =========================================================

csm_map = {}

for _, row in df_data.iterrows():
    csm_id = safe_text(row.get("Csm Id"))

    if not csm_id:
        continue

    csm_map[csm_id] = {
        "planned": (
            row["rcv_date"].strftime("%Y-%m-%d")
            if pd.notna(row["rcv_date"])
            else ""
        ),
        "bl": safe_text(row.get("BL")),
        "cont": safe_text(row.get("Container NO.")),
        "carrier": safe_text(row.get("Carrier Name")),
        "type": safe_text(row.get("TYPE")),
        "csmStat": (
            str(safe_int(row.get("Csm Stat")))
            if pd.notna(row.get("Csm Stat"))
            else ""
        ),
        "cbm": round(
            safe_float(row.get("Csm VolGroTot")),
            2
        ),
    }


# =========================================================
# SHP → CSM ID별 GD/GY 매핑
# =========================================================

shp_map = {}

for _, row in df_shp.iterrows():
    csm_id = safe_text(row.get(SHP_CSM_COLUMN))

    if csm_id:
        shp_map[csm_id] = safe_text(
            row.get(SHP_CW_COLUMN)
        )


# =========================================================
# ROI 아티클에 Data / SHP 정보 결합
# =========================================================

for item in roi_json:
    csm_id = item.get("csmId", "")
    data_info = csm_map.get(csm_id, {})

    # 매장 입고 예정일. LatestRcvDate와 혼용하지 않는다.
    item["plannedRcvDate"] = data_info.get(
        "planned", ""
    )

    item["bl"] = data_info.get("bl", "")
    item["container"] = data_info.get("cont", "")
    item["gdgy"] = shp_map.get(csm_id, "")


# =========================================================
# 표시 범위의 컨테이너 추출
# =========================================================

week_rows = df_data[
    (df_data["rcv_date"] >= today)
    &
    (df_data["rcv_date"] <= week_end)
].copy()

week_rows = week_rows.sort_values(
    by=["rcv_date", "Container NO.", "Csm Id"],
    na_position="last"
)

print(f"[INFO] 이번 주 대상 행 수: {len(week_rows)}")


# =========================================================
# CSM ID별 아티클 목록
# =========================================================

articles_by_csm = {}

for item in roi_json:
    csm_id = item.get("csmId", "")

    if not csm_id:
        continue

    articles_by_csm.setdefault(
        csm_id, []
    ).append({
        "itemNo": item.get("itemNo", ""),
        "itemName": item.get("itemName", ""),
        "qty": item.get("qty", 0),
        "type": item.get("type", ""),
    })


# =========================================================
# 주간 컨테이너 데이터 생성
# =========================================================

seen_containers = set()
week_containers = []

for _, row in week_rows.iterrows():
    container = safe_text(row.get("Container NO."))
    csm_id = safe_text(row.get("Csm Id"))
    rcv_date = row.get("rcv_date")

    if pd.isna(rcv_date) or not container:
        continue

    # 동일한 날짜 + 동일한 컨테이너는 카드 하나로 표시
    container_key = (
        rcv_date.strftime("%Y-%m-%d"),
        container.upper()
    )

    if container_key in seen_containers:
        continue

    seen_containers.add(container_key)

    container_info = csm_map.get(csm_id, {})

    week_containers.append({
        "type": safe_text(row.get("TYPE")),
        "bl": safe_text(row.get("BL")),
        "container": container,
        "csmId": csm_id,
        "rcvDate": rcv_date.strftime("%Y-%m-%d"),
        "carrier": safe_text(
            row.get("Carrier Name")
        ),
        "csmStat": (
            str(safe_int(row.get("Csm Stat")))
            if pd.notna(row.get("Csm Stat"))
            else container_info.get("csmStat", "")
        ),
        "cbm": round(
            safe_float(row.get("Csm VolGroTot")),
            2
        ),
        "articles": articles_by_csm.get(csm_id, []),
    })


# =========================================================
# 생성 정보 출력
# =========================================================

print(f"[INFO] ROI 아티클 수: {len(roi_json)}")
print(f"[INFO] 생성된 컨테이너 수: {len(week_containers)}")

container_dates = sorted({
    item["rcvDate"]
    for item in week_containers
    if item.get("rcvDate")
})

print(f"[INFO] 컨테이너 날짜: {container_dates}")

today_containers = [
    item for item in week_containers
    if item.get("rcvDate") == today_str
]

print(
    f"[INFO] {today_str} 컨테이너 수: "
    f"{len(today_containers)}"
)

print(
    f"[INFO] {today_str} 컨테이너 목록: "
    f"{[item.get('container') for item in today_containers]}"
)


# =========================================================
# 기존 HTML 읽기
# =========================================================

with open(HTML_FILE, "r", encoding="utf-8") as f:
    html = f.read()


# =========================================================
# HTML의 기존 고정 날짜가 있으면 갱신
# 동적 날짜 방식이면 교체 수 0이어도 정상
# =========================================================

html, date_replacements = re.subn(
    r"new\s+Date\s*\(\s*['\"][0-9]{4}-[0-9]{2}-[0-9]{2}['\"]\s*\)",
    f"new Date('{today_str}')",
    html
)

print(
    f"[INFO] new Date 날짜 갱신 수: "
    f"{date_replacements}"
)

html, data_as_of_replacements = re.subn(
    r"const\s+DATA_AS_OF\s*=\s*maxISODate\s*\(\s*\[.*?\]\s*\)\s*;",
    f"const DATA_AS_OF = '{today_str}';",
    html,
    flags=re.DOTALL
)

if data_as_of_replacements:
    print(
        f"[INFO] DATA_AS_OF 갱신 수: "
        f"{data_as_of_replacements}"
    )


# =========================================================
# roiData 갱신
# =========================================================

roi_json_text = json.dumps(
    roi_json,
    ensure_ascii=False,
    separators=(",", ":")
)

html, roi_replacements = re.subn(
    r"(?:const|let|var)\s+roiData\s*=\s*\[.*?\]\s*;",
    lambda _match: f"const roiData = {roi_json_text};",
    html,
    flags=re.DOTALL
)

if roi_replacements != 1:
    raise RuntimeError(
        "index.html의 roiData 배열 갱신에 실패했습니다."
    )

print(f"[INFO] roiData 갱신 수: {roi_replacements}")


# =========================================================
# weekContainers 갱신
# =========================================================

week_containers_text = json.dumps(
    week_containers,
    ensure_ascii=False,
    separators=(",", ":")
)

html, container_replacements = re.subn(
    r"(?:const|let|var)\s+weekContainers\s*=\s*\[.*?\]\s*;",
    lambda _match: (
        f"let weekContainers = {week_containers_text};"
    ),
    html,
    flags=re.DOTALL
)

if container_replacements != 1:
    raise RuntimeError(
        "index.html의 weekContainers 배열 갱신에 "
        "실패했습니다."
    )

print(
    f"[INFO] weekContainers 갱신 수: "
    f"{container_replacements}"
)


# =========================================================
# HTML에 남아 있는 이전 컨테이너별 매핑도
# 이번에 업로드한 엑셀 기준으로 갱신
# =========================================================

source_planned = {}
source_meta = {}

for _, row in df_data.iterrows():
    container = safe_text(
        row.get("Container NO.")
    ).upper()

    if not container:
        continue

    planned = safe_date_text(
        row.get(DATA_DATE_COLUMN)
    )

    if planned:
        source_planned[container] = planned

    source_meta[container] = {
        "type": safe_text(row.get("TYPE")),
        "bl": safe_text(row.get("BL")),
        "csmId": safe_text(row.get("Csm Id")),
        "carrier": safe_text(
            row.get("Carrier Name")
        ),
        "csmStat": safe_text(
            row.get("Csm Stat")
        ),
        "cbm": safe_float(
            row.get("Csm VolGroTot")
        ),
    }

source_flags = {}

for _, row in df_shp.iterrows():
    container = safe_text(
        row.get("Container NO.")
    ).upper()

    flag = safe_text(
        row.get(SHP_CW_COLUMN)
    ).upper()

    if container and flag in {"GD", "GY"}:
        source_flags[container] = flag

for name, mapping in (
    ("sourcePlannedDateByContainer", source_planned),
    ("sourceContainerMeta", source_meta),
    ("sourceContainerFlagByContainer", source_flags),
):
    pattern = (
        rf"(?:const|let|var)\s+{name}"
        rf"\s*=\s*\{{.*?\}}\s*;"
    )

    replacement = (
        f"const {name} = "
        + json.dumps(
            mapping,
            ensure_ascii=False,
            separators=(",", ":")
        )
        + ";"
    )

    html, count = re.subn(
        pattern,
        lambda _match, value=replacement: value,
        html,
        count=1,
        flags=re.DOTALL
    )

    if count != 1:
        raise RuntimeError(
            f"index.html의 {name} 선언을 "
            "찾지 못했습니다."
        )

    print(
        f"[INFO] {name} 갱신: "
        f"{len(mapping)}개"
    )


# =========================================================
# 기존 HTML에 저장된 오래된 달력 화면 제거
# 페이지가 실행될 때 최신 데이터로 다시 그림
# =========================================================

html, _ = re.subn(
    r'(<div class="week-grid" id="weekGrid">)'
    r'.*?'
    r'(</div>\s*\n\s*<!-- Article List Panel)',
    r'\1\2',
    html,
    count=1,
    flags=re.DOTALL
)


# =========================================================
# 정적 Today 및 KPI 날짜 문구 갱신
# =========================================================

html, today_text_replacements = re.subn(
    r"(Today\s*:\s*)"
    r"(?:[0-9]{4}[.\-/]\s*[0-9]{1,2}"
    r"[.\-/]\s*[0-9]{1,2}|-)",
    lambda match: (
        match.group(1)
        + f"{today.year}. {today.month}. {today.day}."
    ),
    html,
    flags=re.IGNORECASE
)

date_range_text = (
    f"{today.month}/{today.day}"
    f" ~ "
    f"{week_end.month}/{week_end.day}"
)

html, range_replacements = re.subn(
    r">[ \t]*[0-9]{1,2}/[0-9]{1,2}"
    r"\s*~\s*"
    r"[0-9]{1,2}/[0-9]{1,2}[ \t]*<",
    f">{date_range_text}<",
    html
)

print(
    f"[INFO] Today 텍스트 갱신 수: "
    f"{today_text_replacements}"
)
print(
    f"[INFO] KPI 날짜 범위 갱신 수: "
    f"{range_replacements}"
)


# =========================================================
# HTML 저장
# =========================================================

with open(HTML_FILE, "w", encoding="utf-8") as f:
    f.write(html)


# =========================================================
# 최종 확인
# =========================================================

# 기준일에 컨테이너가 0개여도 정상이다.
# 동적 날짜 HTML에는 today_str 문자열이 없을 수 있으므로
# 기준일 문자열 유무로 작업을 중단하지 않는다.
if not today_containers:
    print(
        f"[INFO] {today_str}: 컨테이너 일정 없음 "
        "(정상, 빈 날짜로 표시)"
    )

print()
print("==============================================")
print("대시보드 생성 완료")
print("==============================================")
print(f"기준일              : {today_str}")
print(f"표시 종료일         : {week_end_str}")
print(f"컨테이너 수         : {len(week_containers)}")
print(f"아티클 수           : {len(roi_json)}")
print(f"HTML 날짜 교체 수   : {date_replacements}")
print(f"roiData 교체 수     : {roi_replacements}")
print(f"컨테이너 교체 수    : {container_replacements}")
print("==============================================")
