# 토지(매매) 실거래가 매핑 xlsx를 읽어 MySQL에 적재하는 스크립트
#
# 프로젝트 루트의 .env 파일에서 접속 정보를 읽습니다 (.env.example 참고).
#   MYSQL_USER, MYSQL_PASSWORD  (필수)
#   MYSQL_HOST (기본값 127.0.0.1), MYSQL_PORT (기본값 3307), MYSQL_DATABASE (기본값 data01)
#
# data/processed 안의 "*_좌표.xlsx"(add_coordinate_nationwide.py 결과물) 전체를 훑어
# 전국 단위로 한 번에 적재한다.
#
# PNU가 채워진(매칭 성공) 행만 저장한다. 거래된 토지 테이블(TBL_TRADED_LAND) 하나에
# 거래 1건당 1행으로 저장한다 (같은 필지가 여러 번 거래된 경우 같은 pnu로 여러 행이 저장되며,
# 토지 정보와 거래 정보가 한 행에 함께 들어간다).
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

XLSX_DIR = r"D:\dev\data\processed\traded_land_processed\coordinate"
XLSX_GLOB = "*_좌표.xlsx"
HEADER_ROW = 5  # 실제 표 헤더가 있는 엑셀 행(0-index)
LAND_TABLE_NAME = "TBL_TRADED_LAND"
INSERT_BATCH_SIZE = 2000  # multi-row INSERT 1건에 묶을 행 수

DB_HOST = os.environ.get("MYSQL_HOST", "127.0.0.1")
DB_PORT = int(os.environ.get("MYSQL_PORT", "3307"))
DB_USER = os.environ["MYSQL_USER"]
DB_PASSWORD = os.environ["MYSQL_PASSWORD"]
DB_NAME = os.environ.get("MYSQL_DATABASE", "data05")

CREATE_LAND_TABLE_SQL = f"""
CREATE TABLE IF NOT EXISTS {LAND_TABLE_NAME} (
    id BIGINT NOT NULL AUTO_INCREMENT COMMENT 'pk',
    sigungu VARCHAR(100) NOT NULL COMMENT '시군구',
    jibeon VARCHAR(20) NULL COMMENT '번지',
    land_category VARCHAR(20) NULL COMMENT '지목',
    use_district VARCHAR(50) NULL COMMENT '용도지역',
    road_condition VARCHAR(20) NULL COMMENT '도로조건',
    contract_year_month CHAR(6) NOT NULL COMMENT '계약년월(YYYYMM)',
    contract_day TINYINT UNSIGNED NOT NULL COMMENT '계약일',
    contract_area DECIMAL(12,2) NULL COMMENT '계약면적(㎡)',
    transaction_amount BIGINT NULL COMMENT '거래금액(만원)',
    share_type VARCHAR(20) NULL COMMENT '지분구분',
    cancellation_date VARCHAR(20) NULL COMMENT '해제사유발생일',
    transaction_type VARCHAR(20) NULL COMMENT '거래유형',
    brokerage_location VARCHAR(100) NULL COMMENT '중개사소재지',
    pnu VARCHAR(20) NOT NULL COMMENT '필지고유번호(PNU)',
    confirmed_jibeon VARCHAR(20) NULL COMMENT '확정번지',
    land_area DECIMAL(12,2) NULL COMMENT '토지면적(㎡)',
    official_land_price BIGINT NULL COMMENT '공시지가(원/㎡)',
    coordinates POINT NOT NULL SRID 4326 COMMENT '좌표(경도 x, 위도 y / WGS84, 매칭 실패 시 0,0)',
    PRIMARY KEY (id),
    INDEX idx_pnu (pnu),
    SPATIAL INDEX idx_coordinates (coordinates)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COMMENT='토지(매매) 실거래가 - 거래 1건당 1행';
"""

# VALUES 안에 ST_SRID(POINT(...)) 함수가 있어 pymysql executemany가 multi-row INSERT로
# 합쳐주지 않고 행마다 execute한다. 그래서 행 템플릿을 mogrify로 직접 이어붙여
# "INSERT ... VALUES (...), (...), ..." 한 문장으로 보낸다.
INSERT_LAND_PREFIX = f"""
INSERT INTO {LAND_TABLE_NAME}
    (sigungu, jibeon, land_category, use_district, road_condition,
     contract_year_month, contract_day, contract_area, transaction_amount, share_type,
     cancellation_date, transaction_type, brokerage_location,
     pnu, confirmed_jibeon, land_area, official_land_price, coordinates)
VALUES
"""

INSERT_LAND_ROW_TEMPLATE = (
    "(%s, %s, %s, %s, %s, "
    "%s, %s, %s, %s, %s, "
    "%s, %s, %s, "
    "%s, %s, %s, %s, ST_SRID(POINT(%s, %s), 4326))"
)


def none_if_dash(value):
    if value is None:
        return None
    if isinstance(value, float) and math.isnan(value):
        return None
    if isinstance(value, str) and value.strip() == "-":
        return None
    return value


def parse_amount(value):
    if value is None:
        return None
    return int(str(value).replace(",", ""))


def zero_if_missing(value):
    # 좌표 매칭 실패(SHP에서 PNU를 못 찾은 경우) 시 (0, 0)으로 대체 저장한다.
    if value is None:
        return 0
    if isinstance(value, float) and math.isnan(value):
        return 0
    return value


xlsx_paths = sorted(glob.glob(os.path.join(XLSX_DIR, XLSX_GLOB)))
if not xlsx_paths:
    print(f"처리할 xlsx 파일이 없습니다: {os.path.join(XLSX_DIR, XLSX_GLOB)}")
    sys.exit(0)

land_rows = []
total_count = 0
total_skipped = 0
total_no_coord = 0

for xlsx_path in xlsx_paths:
    df = pd.read_excel(xlsx_path, header=HEADER_ROW, dtype={"PNU": str}, engine="calamine")
    df = df.rename(columns={"거래금액(만원)": "거래금액"})

    matched = df[df["PNU"].notna()].copy()
    skipped = len(df) - len(matched)
    no_coord = matched["경도x"].isna().sum()
    total_count += len(df)
    total_skipped += skipped
    total_no_coord += no_coord
    print(
        f"[{os.path.basename(xlsx_path)}] 전체 행 수: {len(df)}, PNU 매칭된 행 수: {len(matched)}, "
        f"스킵(PNU 없음): {skipped}, 좌표 없음(0,0으로 저장): {no_coord}"
    )

    for row in matched.itertuples(index=False):
        land_rows.append(
            (
                row.시군구,
                none_if_dash(row.번지),
                none_if_dash(row.지목),
                none_if_dash(row.용도지역),
                none_if_dash(row.도로조건),
                f"{row.계약년월}",
                int(row.계약일),
                none_if_dash(row.계약면적),
                parse_amount(none_if_dash(row.거래금액)),
                none_if_dash(row.지분구분),
                none_if_dash(row.해제사유발생일),
                none_if_dash(row.거래유형),
                none_if_dash(row.중개사소재지),
                row.PNU,
                none_if_dash(row.확정번지),
                none_if_dash(row.토지면적),
                none_if_dash(row.공시지가),
                zero_if_missing(row.경도x),
                zero_if_missing(row.위도y),
            )
        )

print(
    f"\n=== 전체 {len(xlsx_paths)}개 파일 취합 ===\n"
    f"총 행 수: {total_count}, 저장 대상(거래된 토지) 행 수: {len(land_rows)}, "
    f"총 스킵(PNU 없음): {total_skipped}, 총 좌표 없음: {total_no_coord}"
)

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
        cursor.execute(CREATE_LAND_TABLE_SQL)
        conn.commit()

        inserted_land = 0
        for i in range(0, len(land_rows), INSERT_BATCH_SIZE):
            batch = land_rows[i : i + INSERT_BATCH_SIZE]
            values_sql = ",\n".join(
                cursor.mogrify(INSERT_LAND_ROW_TEMPLATE, r) for r in batch
            )
            cursor.execute(INSERT_LAND_PREFIX + values_sql)
            conn.commit()
            inserted_land += len(batch)
            print(f"거래된 토지 삽입 진행: {inserted_land}/{len(land_rows)}")

    print(f"완료: 거래된 토지 {inserted_land}건 삽입 (스킵 {total_skipped}건)")
finally:
    conn.close()
