# 연립다세대(매매) 실거래가 원본 xlsx를 읽어 MySQL에 적재하는 스크립트
#
# 프로젝트 루트의 .env 파일에서 접속 정보를 읽습니다 (.env.example 참고).
#   MYSQL_USER, MYSQL_PASSWORD  (필수)
#   MYSQL_HOST (기본값 127.0.0.1), MYSQL_PORT (기본값 3307), MYSQL_DATABASE (기본값 data05)
#
# D:\dev\data\raw\multi_family_sale\<기간>\source.xlsx 전체를 훑어 적재한다.
#
# 거래 1건당 1행으로 TBL_TRADED_MULTI_FAMILY에 저장한다. NO 컬럼은 저장하지 않는다.
# SoftCamp DRM으로 암호화된 파일(SCDSA004로 시작)은 읽을 수 없으므로 건너뛴다.
# 파일 단위로 적재/커밋하므로 중간에 실패한 뒤 재실행하면 이미 들어간 파일이 중복 적재된다.
import glob
import math
import os
import sys

import pandas as pd
import pymysql
from dotenv import load_dotenv

if sys.stdout.encoding.lower() != "utf-8":
    sys.stdout.reconfigure(encoding="utf-8")

load_dotenv()

XLSX_DIR = r"D:\dev\data\raw\multi_family_sale"
XLSX_GLOB = os.path.join("*", "source.xlsx")
HEADER_ROW = 12  # 실제 표 헤더(NO, 시군구, ...)가 있는 엑셀 행(0-index)
TABLE_NAME = "TBL_TRADED_MULTI_FAMILY"
INSERT_BATCH_SIZE = 2000  # executemany 1회에 묶을 행 수
DRM_MAGIC = b"SCDSA004"  # SoftCamp DRM 암호화 파일 시그니처

DB_HOST = os.environ.get("MYSQL_HOST", "127.0.0.1")
DB_PORT = int(os.environ.get("MYSQL_PORT", "3307"))
DB_USER = os.environ["MYSQL_USER"]
DB_PASSWORD = os.environ["MYSQL_PASSWORD"]
DB_NAME = os.environ.get("MYSQL_DATABASE", "data05")

CREATE_TABLE_SQL = f"""
CREATE TABLE IF NOT EXISTS {TABLE_NAME} (
    id BIGINT NOT NULL AUTO_INCREMENT COMMENT 'pk',
    sigungu VARCHAR(100) NOT NULL COMMENT '시군구',
    jibeon VARCHAR(20) NULL COMMENT '번지',
    bonbeon VARCHAR(10) NULL COMMENT '본번',
    bubeon VARCHAR(10) NULL COMMENT '부번',
    building_name VARCHAR(100) NULL COMMENT '건물명',
    exclusive_area DECIMAL(12,4) NULL COMMENT '전용면적(㎡)',
    land_right_area DECIMAL(12,4) NULL COMMENT '대지권면적(㎡)',
    contract_year_month CHAR(6) NOT NULL COMMENT '계약년월(YYYYMM)',
    contract_day TINYINT UNSIGNED NOT NULL COMMENT '계약일',
    transaction_amount BIGINT NULL COMMENT '거래금액(만원)',
    floor SMALLINT NULL COMMENT '층',
    buyer VARCHAR(100) NULL COMMENT '매수자',
    seller VARCHAR(100) NULL COMMENT '매도자',
    built_year SMALLINT NULL COMMENT '건축년도',
    road_name VARCHAR(100) NULL COMMENT '도로명',
    cancellation_date VARCHAR(20) NULL COMMENT '해제사유발생일',
    transaction_type VARCHAR(20) NULL COMMENT '거래유형',
    brokerage_location VARCHAR(100) NULL COMMENT '중개사소재지',
    registration_date VARCHAR(20) NULL COMMENT '등기일자',
    house_type VARCHAR(20) NULL COMMENT '주택유형',
    PRIMARY KEY (id),
    INDEX idx_address (sigungu, jibeon)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COMMENT='연립다세대(매매) 실거래가 - 거래 1건당 1행';
"""

# VALUES가 %s만으로 되어 있어 executemany가 multi-row INSERT로 합쳐 보낸다.
INSERT_SQL = f"""
INSERT INTO {TABLE_NAME}
    (sigungu, jibeon, bonbeon, bubeon, building_name,
     exclusive_area, land_right_area, contract_year_month, contract_day, transaction_amount,
     floor, buyer, seller, built_year, road_name,
     cancellation_date, transaction_type, brokerage_location, registration_date, house_type)
VALUES
    (%s, %s, %s, %s, %s,
     %s, %s, %s, %s, %s,
     %s, %s, %s, %s, %s,
     %s, %s, %s, %s, %s)
"""


def none_if_dash(value):
    if value is None:
        return None
    if isinstance(value, float) and math.isnan(value):
        return None
    if isinstance(value, str) and value.strip() in ("-", ""):
        return None
    return value


def parse_amount(value):
    if value is None:
        return None
    return int(str(value).replace(",", ""))


# 값이 있으면 정수로 변환한다 (층/건축년도 등). 값이 없으면 None을 반환한다.
def to_int_or_none(value):
    cleaned = none_if_dash(value)
    if cleaned is None:
        return None
    return int(float(str(cleaned).replace(",", "")))


# 파일 앞부분 시그니처로 SoftCamp DRM 암호화 파일인지 확인한다.
def is_drm_encrypted(path):
    with open(path, "rb") as f:
        return f.read(len(DRM_MAGIC)) == DRM_MAGIC


# 다운로드 시 함께 저장된 source.xlsx.count(공개 건수)를 읽는다. 없거나 읽을 수 없으면 None.
def read_expected_count(xlsx_path):
    count_path = xlsx_path + ".count"
    if not os.path.exists(count_path):
        return None
    try:
        with open(count_path, encoding="utf-8") as f:
            return int(f.read().strip())
    except ValueError:
        return None


# xlsx 한 개를 읽어 INSERT 파라미터 튜플 리스트로 변환한다.
def build_rows(xlsx_path):
    df = pd.read_excel(xlsx_path, header=HEADER_ROW, dtype=str, engine="calamine")
    df = df.rename(
        columns={
            "전용면적(㎡)": "전용면적",
            "대지권면적(㎡)": "대지권면적",
            "거래금액(만원)": "거래금액",
        }
    )
    # 헤더 아래 빈 행이 섞여 있을 수 있으므로 시군구가 있는 행만 사용한다.
    df = df[df["시군구"].notna()]

    rows = []
    for row in df.itertuples(index=False):
        rows.append(
            (
                row.시군구,
                none_if_dash(row.번지),
                none_if_dash(row.본번),
                none_if_dash(row.부번),
                none_if_dash(row.건물명),
                none_if_dash(row.전용면적),
                none_if_dash(row.대지권면적),
                f"{row.계약년월}",
                int(row.계약일),
                parse_amount(none_if_dash(row.거래금액)),
                to_int_or_none(row.층),
                none_if_dash(row.매수자),
                none_if_dash(row.매도자),
                to_int_or_none(row.건축년도),
                none_if_dash(row.도로명),
                none_if_dash(row.해제사유발생일),
                none_if_dash(row.거래유형),
                none_if_dash(row.중개사소재지),
                none_if_dash(row.등기일자),
                none_if_dash(row.주택유형),
            )
        )
    return rows


xlsx_paths = sorted(glob.glob(os.path.join(XLSX_DIR, XLSX_GLOB)))
if not xlsx_paths:
    print(f"처리할 xlsx 파일이 없습니다: {os.path.join(XLSX_DIR, XLSX_GLOB)}")
    sys.exit(0)

conn = pymysql.connect(
    host=DB_HOST,
    port=DB_PORT,
    user=DB_USER,
    password=DB_PASSWORD,
    database=DB_NAME,
    charset="utf8mb4",
)
try:
    with conn.cursor() as cursor:
        cursor.execute(CREATE_TABLE_SQL)
        conn.commit()

        total_inserted = 0
        drm_skipped = []
        count_mismatch = []
        # 전국 데이터를 한 번에 메모리에 올리지 않도록 파일 단위로 읽고 적재한다.
        for xlsx_path in xlsx_paths:
            period = os.path.basename(os.path.dirname(xlsx_path))
            if is_drm_encrypted(xlsx_path):
                print(f"[{period}] DRM 암호화 파일이라 건너뜁니다: {xlsx_path}")
                drm_skipped.append(period)
                continue

            rows = build_rows(xlsx_path)
            expected = read_expected_count(xlsx_path)
            if expected is not None and expected != len(rows):
                count_mismatch.append((period, expected, len(rows)))

            for i in range(0, len(rows), INSERT_BATCH_SIZE):
                cursor.executemany(INSERT_SQL, rows[i : i + INSERT_BATCH_SIZE])
            # 파일 하나를 한 트랜잭션으로 커밋한다.
            conn.commit()
            total_inserted += len(rows)
            print(
                f"[{period}] {len(rows)}건 삽입 (예상 {expected if expected is not None else '-'}건, "
                f"누적 {total_inserted}건)"
            )

    print(f"\n완료: {len(xlsx_paths)}개 파일 중 {len(xlsx_paths) - len(drm_skipped)}개 적재, 총 {total_inserted}건 삽입")
    if drm_skipped:
        print(f"DRM으로 건너뛴 기간: {', '.join(drm_skipped)}")
    for period, expected, actual in count_mismatch:
        print(f"건수 불일치: [{period}] 예상 {expected}건, 실제 {actual}건")
finally:
    conn.close()
