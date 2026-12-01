# 단독다가구 실거래가 매핑 xlsx를 읽어 MySQL에 적재하는 스크립트
#
# 프로젝트 루트의 .env 파일에서 접속 정보를 읽습니다 (.env.example 참고).
#   MYSQL_USER, MYSQL_PASSWORD  (필수)
#   MYSQL_HOST (기본값 127.0.0.1), MYSQL_PORT (기본값 3307), MYSQL_DATABASE (기본값 data02)
#
# data/processed 안의 "*_좌표.xlsx"(add_coordinate_nationwide.py 결과물과 동일한
# 형식의 단독다가구용 결과물) 전체를 훑어 적재한다.
#
# PNU가 채워진(매칭 성공) 행만 저장한다. 거래된 주택 테이블(TBL_TRADED_HOUSE) 하나에
# 거래 1건당 1행으로 저장한다 (같은 건물이 여러 번 거래된 경우 같은 pnu로 여러 행이 저장되며,
# 주택 정보와 거래 정보가 한 행에 함께 들어간다).
#
# 총괄표제 존재여부가 O인 경우 대장pk가 콤마로 구분된 여러 값일 수 있으며, 이때
# TBL_MAPPING_HOUSE_BUILDING에는 값마다 개별 행으로 저장한다(TBL_TRADED_HOUSE 행, 즉 거래 1건마다).
# 대장pk가 없는 행은
# TBL_MAPPING_HOUSE_BUILDING에 매핑 행을 만들지 않는다.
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

XLSX_DIR = r"D:\dev\data\processed\traded_house_processed\coordinate"
XLSX_GLOB = "*_좌표.xlsx"
HEADER_ROW = 5  # 실제 표 헤더가 있는 엑셀 행(0-index)
HOUSE_TABLE_NAME = "TBL_TRADED_HOUSE"
MAPPING_TABLE_NAME = "TBL_MAPPING_HOUSE_BUILDING"
INSERT_BATCH_SIZE = 2000  # multi-row INSERT 1건에 묶을 행 수

DB_HOST = os.environ.get("MYSQL_HOST", "127.0.0.1")
DB_PORT = int(os.environ.get("MYSQL_PORT", "3307"))
DB_USER = os.environ["MYSQL_USER"]
DB_PASSWORD = os.environ["MYSQL_PASSWORD"]
DB_NAME = os.environ.get("MYSQL_DATABASE", "data05")

CREATE_HOUSE_TABLE_SQL = f"""
CREATE TABLE IF NOT EXISTS {HOUSE_TABLE_NAME} (
    id BIGINT NOT NULL AUTO_INCREMENT COMMENT 'pk',
    sigungu VARCHAR(100) NOT NULL COMMENT '시군구',
    jibeon VARCHAR(20) NULL COMMENT '번지',
    house_type VARCHAR(20) NULL COMMENT '주택유형',
    road_condition VARCHAR(20) NULL COMMENT '도로조건',
    total_floor_area DECIMAL(12,2) NULL COMMENT '연면적(㎡)',
    site_area DECIMAL(12,2) NULL COMMENT '대지면적(㎡)',
    contract_year_month CHAR(6) NOT NULL COMMENT '계약년월(YYYYMM)',
    contract_day TINYINT UNSIGNED NOT NULL COMMENT '계약일',
    transaction_amount BIGINT NULL COMMENT '거래금액(만원)',
    buyer VARCHAR(100) NULL COMMENT '매수자',
    seller VARCHAR(100) NULL COMMENT '매도자',
    built_year SMALLINT NULL COMMENT '건축년도',
    road_name VARCHAR(100) NULL COMMENT '도로명',
    cancellation_date VARCHAR(20) NULL COMMENT '해제사유발생일',
    transaction_type VARCHAR(20) NULL COMMENT '거래유형',
    brokerage_location VARCHAR(100) NULL COMMENT '중개사소재지',
    confirmed_jibeon VARCHAR(20) NULL COMMENT '확정번지',
    has_overall_title BOOLEAN NOT NULL COMMENT '총괄표제 존재여부',
    pnu VARCHAR(20) NOT NULL COMMENT '필지고유번호(PNU)',
    land_area DECIMAL(12,2) NULL COMMENT '토지면적(㎡)',
    official_land_price BIGINT NULL COMMENT '공시지가(원/㎡)',
    coordinates POINT NOT NULL SRID 4326 COMMENT '좌표(경도 x, 위도 y / WGS84, 매칭 실패 시 0,0)',
    PRIMARY KEY (id),
    INDEX idx_pnu (pnu),
    SPATIAL INDEX idx_coordinates (coordinates)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COMMENT='단독다가구(매매) 실거래가 - 거래 1건당 1행';
"""

CREATE_MAPPING_TABLE_SQL = f"""
CREATE TABLE IF NOT EXISTS {MAPPING_TABLE_NAME} (
    id BIGINT NOT NULL AUTO_INCREMENT COMMENT 'pk',
    traded_house_id BIGINT NOT NULL COMMENT '{HOUSE_TABLE_NAME}.id',
    building_pk VARCHAR(30) NULL COMMENT '건축물대장 pk(대장pk)',
    PRIMARY KEY (id),
    INDEX idx_traded_house_id (traded_house_id)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COMMENT='거래된 주택 - 건축물대장 매핑 테이블';
"""

# VALUES 안에 ST_SRID(POINT(...)) 함수가 있어 pymysql executemany가 multi-row INSERT로
# 합쳐주지 않고 행마다 execute한다. 그래서 행 템플릿을 mogrify로 직접 이어붙여
# "INSERT ... VALUES (...), (...), ..." 한 문장으로 보낸다.
INSERT_HOUSE_PREFIX = f"""
INSERT INTO {HOUSE_TABLE_NAME}
    (sigungu, jibeon, house_type, road_condition, total_floor_area,
     site_area, contract_year_month, contract_day, transaction_amount, buyer,
     seller, built_year, road_name, cancellation_date, transaction_type,
     brokerage_location, confirmed_jibeon, has_overall_title, pnu, land_area,
     official_land_price, coordinates)
VALUES
"""

INSERT_HOUSE_ROW_TEMPLATE = (
    "(%s, %s, %s, %s, %s, "
    "%s, %s, %s, %s, %s, "
    "%s, %s, %s, %s, %s, "
    "%s, %s, %s, %s, %s, "
    "%s, ST_SRID(POINT(%s, %s), 4326))"
)

INSERT_MAPPING_SQL = f"""
INSERT INTO {MAPPING_TABLE_NAME}
    (traded_house_id, building_pk)
VALUES
    (%s, %s)
"""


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


# 대장pk를 콤마로 분리해 개별 값 리스트로 반환한다. 값이 없으면 빈 리스트를 반환한다.
def split_building_pks(value):
    cleaned = none_if_dash(value)
    if cleaned is None:
        return []
    return [pk.strip() for pk in str(cleaned).split(",") if pk.strip()]


xlsx_paths = sorted(glob.glob(os.path.join(XLSX_DIR, XLSX_GLOB)))
if not xlsx_paths:
    print(f"처리할 xlsx 파일이 없습니다: {os.path.join(XLSX_DIR, XLSX_GLOB)}")
    sys.exit(0)

house_rows = []
total_count = 0
total_skipped = 0
total_no_coord = 0

for xlsx_path in xlsx_paths:
    df = pd.read_excel(xlsx_path, header=HEADER_ROW, dtype={"PNU": str, "대장pk": str}, engine="calamine")
    df = df.rename(
        columns={
            "거래금액(만원)": "거래금액",
            "연면적(㎡)": "연면적",
            "대지면적(㎡)": "대지면적",
            "총괄표제 존재여부": "총괄표제존재여부",
        }
    )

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
        built_year = none_if_dash(row.건축년도)
        # 첫 번째 원소는 건물 매핑에 쓸 대장pk 리스트, 나머지는 INSERT 파라미터
        house_rows.append(
            (
                split_building_pks(row.대장pk),
                row.시군구,
                none_if_dash(row.번지),
                none_if_dash(row.주택유형),
                none_if_dash(row.도로조건),
                none_if_dash(row.연면적),
                none_if_dash(row.대지면적),
                f"{row.계약년월}",
                int(row.계약일),
                parse_amount(none_if_dash(row.거래금액)),
                none_if_dash(row.매수자),
                none_if_dash(row.매도자),
                int(built_year) if built_year is not None else None,
                none_if_dash(row.도로명),
                none_if_dash(row.해제사유발생일),
                none_if_dash(row.거래유형),
                none_if_dash(row.중개사소재지),
                none_if_dash(row.확정번지),
                row.총괄표제존재여부 == "O",
                row.PNU,
                none_if_dash(row.토지면적),
                none_if_dash(row.공시지가),
                zero_if_missing(row.경도x),
                zero_if_missing(row.위도y),
            )
        )

print(
    f"\n=== 전체 {len(xlsx_paths)}개 파일 취합 ===\n"
    f"총 행 수: {total_count}, 저장 대상(거래된 주택) 행 수: {len(house_rows)}, "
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
        cursor.execute(CREATE_HOUSE_TABLE_SQL)
        cursor.execute(CREATE_MAPPING_TABLE_SQL)
        conn.commit()

        # 거래된 주택: 배치 단위로 multi-row insert하고, 새 TBL_TRADED_HOUSE.id로 건물 매핑 파라미터를 만든다.
        # multi-row INSERT의 lastrowid는 첫 행의 id이며, InnoDB는 한 문장의 행들에 연속된 id를
        # 부여하므로 i번째 행의 id는 lastrowid + i 이다. (MAX(id)로 연속 여부를 검증한다.)
        inserted_house = 0
        inserted_mapping = 0
        for i in range(0, len(house_rows), INSERT_BATCH_SIZE):
            batch = house_rows[i : i + INSERT_BATCH_SIZE]
            values_sql = ",\n".join(
                cursor.mogrify(INSERT_HOUSE_ROW_TEMPLATE, r[1:]) for r in batch
            )
            cursor.execute(INSERT_HOUSE_PREFIX + values_sql)
            first_id = cursor.lastrowid
            cursor.execute(f"SELECT MAX(id) FROM {HOUSE_TABLE_NAME}")
            if cursor.fetchone()[0] != first_id + len(batch) - 1:
                raise RuntimeError("삽입된 id가 연속되지 않아 건물 매핑을 만들 수 없습니다.")

            # 건물 매핑: 대장pk가 콤마로 구분된 경우 값마다 개별 행으로 저장한다.
            # (VALUES가 %s만으로 되어 있어 executemany가 multi-row INSERT로 합쳐 보낸다.)
            mapping_params = [
                (first_id + j, pk) for j, r in enumerate(batch) for pk in r[0]
            ]
            if mapping_params:
                cursor.executemany(INSERT_MAPPING_SQL, mapping_params)

            # 주택과 매핑을 같은 트랜잭션으로 커밋한다.
            conn.commit()
            inserted_house += len(batch)
            inserted_mapping += len(mapping_params)
            print(
                f"거래된 주택 삽입 진행: {inserted_house}/{len(house_rows)} "
                f"(건물 매핑 누적 {inserted_mapping}건)"
            )

    print(
        f"완료: 거래된 주택 {inserted_house}건, 건물 매핑 {inserted_mapping}건 삽입 "
        f"(스킵 {total_skipped}건)"
    )
finally:
    conn.close()
