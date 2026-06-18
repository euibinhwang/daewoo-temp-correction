# ============================================================
# 대우건설 건축지역품질팀 기온보정강도 조회 시스템
# 
# ============================================================

from flask import Flask, render_template, jsonify, request, send_file
import requests
from datetime import datetime, timedelta
from collections import defaultdict
from concurrent.futures import ThreadPoolExecutor, as_completed
import numpy as np
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
import io
import os
import json

def get_target_year():
    """조회 대상 연도: 현재 연도 자동 감지 (매년 자동 전환)"""
    return datetime.now().year

app = Flask(__name__)


API_KEY      = 'LsqByiyYQqeKgcosmIKnCw'
API_BASE     = 'https://apihub.kma.go.kr/api/typ01/url/sts_ta.php'
API_AWS_BASE = 'https://apihub.kma.go.kr/api/typ02/openApi/AwsMtlyInfoService/getDailyAwsData'
STATION_JSON = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'station_info.json')

_station_json_cache = {}

def load_station_json():
    """station_info.json 로드 (update_stations.py 실행 후 생성됨)"""
    global _station_json_cache
    if _station_json_cache:
        return _station_json_cache
    try:
        if os.path.exists(STATION_JSON):
            with open(STATION_JSON, 'r', encoding='utf-8') as f:
                data = json.load(f)
            _station_json_cache = {int(k): v for k, v in data.get('stations', {}).items()}
            print(f'[관측소] station_info.json {len(_station_json_cache)}개 로드')
        else:
            print('[관측소] station_info.json 없음 → STATION_INFO 기본값 사용')
    except Exception as e:
        print(f'[관측소] JSON 로드 실패: {e}')
    return _station_json_cache



# ── 인메모리 캐시 ──────────────────────────────────────────
_cache = {}

# ── 주요 관측소 정보 (지점번호: (이름, 시도, 시군구)) ──────
STATION_INFO = {
    # 서울/인천/경기
    98:  ('동두천', '경기도', '동두천시'),
    99:  ('파주',   '경기도', '파주시'),
    95:  ('포천',   '경기도', '포천시'),
    108: ('서울',   '서울특별시', '종로구'),
    112: ('인천',   '인천광역시', '중구'),
    119: ('수원',   '경기도', '수원시'),
    201: ('강화',   '인천광역시', '강화군'),
    202: ('이천',   '경기도', '이천시'),
    102: ('백령도', '인천광역시', '옹진군'),
    # 강원도
    90:  ('속초',   '강원도', '속초시'),
    93:  ('철원',   '강원도', '철원군'),
    100: ('대관령', '강원도', '평창군'),
    101: ('춘천',   '강원도', '춘천시'),
    104: ('북강릉', '강원도', '강릉시'),
    105: ('강릉',   '강원도', '강릉시'),
    106: ('동해',   '강원도', '동해시'),
    114: ('원주',   '강원도', '원주시'),
    120: ('영월',   '강원도', '영월군'),
    203: ('인제',   '강원도', '인제군'),
    211: ('홍천',   '강원도', '홍천군'),
    212: ('태백',   '강원도', '태백시'),
    216: ('정선',   '강원도', '정선군'),
    310: ('삼척',   '강원도', '삼척시'),
    # 충청북도
    121: ('충주',   '충청북도', '충주시'),
    127: ('제천',   '충청북도', '제천시'),
    131: ('청주',   '충청북도', '청주시'),
    135: ('추풍령', '충청북도', '영동군'),
    226: ('보은',   '충청북도', '보은군'),
    # 충청남도/대전
    133: ('대전',   '대전광역시', '유성구'),
    129: ('서산',   '충청남도', '서산시'),
    177: ('홍성',   '충청남도', '홍성군'),
    229: ('보령',   '충청남도', '보령시'),
    230: ('부여',   '충청남도', '부여군'),
    232: ('금산',   '충청남도', '금산군'),
    # 전라북도
    140: ('군산',   '전라북도', '군산시'),
    146: ('전주',   '전라북도', '전주시'),
    172: ('고창',   '전라북도', '고창군'),
    235: ('임실',   '전라북도', '임실군'),
    236: ('정읍',   '전라북도', '정읍시'),
    238: ('장수',   '전라북도', '장수군'),
    239: ('부안',   '전라북도', '부안군'),
    244: ('남원',   '전라북도', '남원시'),
    # 전라남도/광주
    156: ('광주',   '광주광역시', '북구'),
    165: ('목포',   '전라남도', '목포시'),
    168: ('여수',   '전라남도', '여수시'),
    169: ('흑산도', '전라남도', '신안군'),
    170: ('완도',   '전라남도', '완도군'),
    174: ('순천',   '전라남도', '순천시'),
    175: ('진도',   '전라남도', '진도군'),
    252: ('광양',   '전라남도', '광양시'),
    259: ('해남',   '전라남도', '해남군'),
    260: ('강진',   '전라남도', '강진군'),
    262: ('고흥',   '전라남도', '고흥군'),
    # 경상북도/대구
    96:  ('울릉도', '경상북도', '울릉군'),
    130: ('울진',   '경상북도', '울진군'),
    136: ('안동',   '경상북도', '안동시'),
    137: ('상주',   '경상북도', '상주시'),
    138: ('포항',   '경상북도', '포항시'),
    143: ('대구',   '대구광역시', '동구'),
    271: ('영주',   '경상북도', '영주시'),
    272: ('영천',   '경상북도', '영천시'),
    273: ('경주',   '경상북도', '경주시'),
    277: ('영덕',   '경상북도', '영덕군'),
    311: ('문경',   '경상북도', '문경시'),
    312: ('영덕',   '경상북도', '영덕군'),
    # 경상남도/부산/울산
    152: ('울산',   '울산광역시', '중구'),
    155: ('창원',   '경상남도', '창원시'),
    159: ('부산',   '부산광역시', '동래구'),
    162: ('통영',   '경상남도', '통영시'),
    192: ('진주',   '경상남도', '진주시'),
    247: ('함양',   '경상남도', '함양군'),
    248: ('거창',   '경상남도', '거창군'),
    255: ('밀양',   '경상남도', '밀양시'),
    263: ('합천',   '경상남도', '합천군'),
    288: ('창녕',   '경상남도', '창녕군'),
    294: ('거제(동부)', '경상남도', '거제시'),
    313: ('거제 양지암', '경상남도', '거제시'),
    # 제주도
    182: ('제주',   '제주특별자치도', '제주시'),
    184: ('서귀포', '제주특별자치도', '서귀포시'),
    185: ('고산',   '제주특별자치도', '제주시'),
    188: ('성산',   '제주특별자치도', '서귀포시'),
}

# ── ASOS 관측소 위경도 (지점번호: (위도, 경도)) ─────────────
ASOS_COORDS = {
    98:  (37.904, 127.060), 99:  (37.763, 126.780), 95:  (37.895, 127.200),
    108: (37.571, 126.966), 112: (37.478, 126.625), 119: (37.271, 127.000),
    201: (37.711, 126.453), 202: (37.271, 127.483), 102: (37.963, 124.712),
    90:  (38.251, 128.564), 93:  (38.147, 127.313), 100: (37.677, 128.719),
    101: (37.903, 127.736), 104: (37.803, 128.867), 105: (37.751, 128.891),
    106: (37.514, 129.124), 114: (37.338, 127.946), 120: (37.183, 128.462),
    203: (38.057, 128.172), 211: (37.683, 127.881), 212: (37.101, 128.988),
    216: (37.380, 128.661), 310: (37.440, 129.163),
    121: (36.991, 127.925), 127: (37.161, 128.190), 131: (36.638, 127.441),
    135: (36.221, 127.990), 226: (36.489, 127.728),
    133: (36.372, 127.374), 129: (36.777, 126.494), 177: (36.601, 126.660),
    229: (36.332, 126.560), 230: (36.273, 126.908), 232: (36.105, 127.488),
    140: (35.967, 126.736), 146: (35.820, 127.154), 172: (35.433, 126.702),
    235: (35.612, 127.317), 236: (35.570, 126.838), 238: (35.647, 127.516),
    239: (35.730, 126.616), 244: (35.414, 127.332),
    156: (35.172, 126.892), 165: (34.817, 126.381), 168: (34.740, 127.744),
    169: (34.683, 125.450), 170: (34.394, 127.022), 174: (34.971, 127.489),
    175: (34.486, 126.265), 252: (34.943, 127.695), 259: (34.554, 126.567),
    260: (34.642, 126.771), 262: (34.618, 127.278),
    96:  (37.481, 130.899), 130: (36.992, 129.412), 136: (36.568, 128.707),
    137: (36.411, 128.159), 138: (36.033, 129.380), 143: (35.884, 128.619),
    271: (36.872, 128.517), 272: (35.974, 128.953), 273: (35.846, 129.212),
    277: (36.533, 129.412), 311: (36.627, 128.147), 312: (36.533, 129.412),
    152: (35.560, 129.320), 155: (35.167, 128.566), 159: (35.180, 129.075),
    162: (34.846, 128.433), 192: (35.163, 128.041), 247: (35.521, 127.727),
    248: (35.687, 127.910), 255: (35.492, 128.746), 263: (35.565, 128.166),
    288: (35.539, 128.486), 294: (34.882, 128.701), 313: (34.787, 128.612),
    182: (33.514, 126.530), 184: (33.246, 126.565), 185: (33.294, 126.163),
    188: (33.386, 126.881),
}

SIDO_ORDER = [
    '서울특별시','인천광역시','경기도',
    '강원도',
    '충청북도','충청남도','대전광역시',
    '전라북도','전라남도','광주광역시',
    '경상북도','대구광역시','경상남도','부산광역시','울산광역시',
    '제주특별자치도',
]

WEEKDAYS = ['월','화','수','목','금','토','일']

# ── 좌표 → 시도 추정 ────────────────────────────────────────
def get_sido_from_coords(lat, lon):
    if lat >= 33.1 and lat <= 33.6 and lon >= 126.0:
        return '제주특별자치도'
    if lat >= 34.5 and lat <= 34.7 and lon >= 126.9 and lon <= 128.7:
        return '경상남도'
    if lat >= 37.4 and lat <= 37.7 and lon >= 126.8 and lon <= 127.2:
        return '서울특별시'
    if lat >= 37.2 and lat <= 37.8 and lon >= 126.3 and lon <= 127.5:
        return '경기도'
    if lat >= 37.0 and lat <= 38.6 and lon >= 127.6 and lon <= 129.4:
        return '강원도'
    if lat >= 35.9 and lat <= 37.2 and lon >= 125.9 and lon <= 127.3:
        return '충청남도'
    if lat >= 36.0 and lat <= 37.2 and lon >= 127.2 and lon <= 128.5:
        return '충청북도'
    if lat >= 35.2 and lat <= 36.1 and lon >= 126.3 and lon <= 127.8:
        return '전라북도'
    if lat >= 33.9 and lat <= 35.3 and lon >= 125.0 and lon <= 127.8:
        return '전라남도'
    if lat >= 35.5 and lat <= 37.4 and lon >= 127.8 and lon <= 129.6:
        return '경상북도'
    if lat >= 34.5 and lat <= 35.7 and lon >= 127.5 and lon <= 129.5:
        return '경상남도'
    return '기타'

    return {'name': f'관측소 {stn_id}', 'sido': '기타',
            'sigungu': '', 'type': 'AWS', 'lat': 0, 'lon': 0}

# ── 관측소 타입 판별 ─────────────────────────────────────────
def is_asos_station(stn_id):
    """STATION_INFO에 있으면 ASOS, 없으면 AWS"""
    if stn_id in STATION_INFO:
        return True
    stn_json = load_station_json()
    if stn_id in stn_json:
        return stn_json[stn_id].get('type', 'AWS') == 'ASOS'
    return False

# ── API 호출: ASOS 일평균기온 (월별) ──────────────────────────
def fetch_monthly_data_asos(stn_id, year, month):
    """ASOS: sts_ta.php 월별 쿼리 (타임아웃 시 1회 재시도)"""
    import calendar as cal
    last_day = cal.monthrange(year, month)[1]
    for attempt in range(2):
        try:
            resp = requests.get(API_BASE, params={
                'tm1': f'{year}{month:02d}01',
                'tm2': f'{year}{month:02d}{last_day:02d}',
                'stn_id': stn_id,
                'disp': 1, 'help': 0,
                'authKey': API_KEY
            }, timeout=60)
            resp.encoding = 'euc-kr'
            data = {}
            for line in resp.text.splitlines():
                line = line.strip()
                if not line or line.startswith('#'):
                    continue
                parts = line.split()
                if len(parts) < 6:
                    continue
                try:
                    date_str = parts[0]
                    stn      = int(parts[1])
                    if stn != int(stn_id):
                        continue
                    ta = float(parts[5])
                    if ta == -99.9:
                        continue
                    date = datetime.strptime(date_str, '%Y%m%d').date()
                    data[date] = ta
                except (ValueError, IndexError):
                    continue
            return data
        except requests.exceptions.Timeout:
            if attempt == 0:
                print(f"[재시도 ASOS] stn={stn_id} {year}/{month:02d} 타임아웃, 재시도 중...")
            else:
                print(f"[오류 ASOS] stn={stn_id} {year}/{month:02d}: 타임아웃 (2회)")
        except Exception as e:
            print(f"[오류 ASOS] stn={stn_id} {year}/{month:02d}: {e}")
            break
    return {}

# ── API 호출: AWS 일평균기온 (월별) ───────────────────────────
def fetch_monthly_data_aws(stn_id, year, month):
    """AWS: AwsMtlyInfoService XML API 월별 쿼리"""
    try:
        import xml.etree.ElementTree as ET
        resp = requests.get(API_AWS_BASE, params={
            'pageNo': 1, 'numOfRows': 50,
            'dataType': 'XML',
            'year': year, 'month': f'{month:02d}',
            'station': stn_id,
            'authKey': API_KEY
        }, timeout=30)
        root = ET.fromstring(resp.content)
        # 오류 체크
        result_code = root.findtext('.//resultCode', '')
        if result_code != '00':
            msg = root.findtext('.//resultMsg', '') or root.findtext('.//message', '')
            # 99: 발간되지 않은 기간 (관측소 운영 전) → 정상, 로그 생략
            if result_code != '99':
                print(f"[오류 AWS] stn={stn_id} {year}/{month:02d}: [{result_code}] {msg}")
            return {}
        data = {}
        for info in root.findall('.//info'):
            tm = info.findtext('tm', '').strip()
            # 숫자(일자)만 처리, 상순/중순/하순/null 제외
            if not tm.isdigit():
                continue
            ta_text = info.findtext('ta_day', '').strip()
            if not ta_text or ta_text.lower() == 'null':
                continue
            try:
                ta = float(ta_text)
                day = int(tm)
                from datetime import date as date_cls
                d = date_cls(year, month, day)
                data[d] = ta
            except (ValueError, TypeError):
                continue
        return data
    except Exception as e:
        print(f"[오류 AWS] stn={stn_id} {year}/{month:02d}: {e}")
        return {}

# ── API 호출: ASOS/AWS 자동 분기 ─────────────────────────────
def fetch_monthly_data(stn_id, year, month):
    """관측소 타입에 따라 ASOS/AWS API 자동 선택"""
    if is_asos_station(stn_id):
        return fetch_monthly_data_asos(stn_id, year, month)
    else:
        return fetch_monthly_data_aws(stn_id, year, month)

def fetch_yearly_data(stn_id, year):
    """연간 데이터를 월별 쿼리로 취합"""
    data = {}
    for month in range(1, 13):
        data.update(fetch_monthly_data(stn_id, year, month))
    return data

# ── 보정강도 계산 ────────────────────────────────────────────
def calc_correction(stn_id, target_year=None):
    TARGET_YEAR = target_year or get_target_year()
    key = f'corr_{stn_id}_{TARGET_YEAR}'
    if key in _cache:
        return _cache[key]

    # 최근 10년치 병렬 수집 (있는 데이터로 평균 - 모수 자동 조정)
    fetch_start = TARGET_YEAR - 10
    all_daily = {}
    tasks = [(yr, mo) for yr in range(fetch_start, TARGET_YEAR) for mo in range(1, 13)]
    with ThreadPoolExecutor(max_workers=10) as ex:
        futures = {ex.submit(fetch_monthly_data, stn_id, yr, mo): (yr, mo)
                   for yr, mo in tasks}
        for f in as_completed(futures):
            all_daily.update(f.result())

    # 날짜별(월/일) 집계 → 10개 연도 이상 있는 날만 평균
    bucket = defaultdict(list)
    for d, t in all_daily.items():
        bucket[(d.month, d.day)].append(t)
    # 있는 데이터로 평균 (모수로 나누기 - 결측 연도 자동 제외)
    daily_avg = {k: round(float(np.mean(v)), 2)
                 for k, v in bucket.items() if v}

    # 대상 연도 날짜 시퀀스 (윤년 자동 처리, 미래는 오늘까지만)
    TODAY = datetime.now().date()
    dates = []
    cur = datetime(TARGET_YEAR, 1, 1).date()
    while cur.year == TARGET_YEAR:
        dates.append(cur)
        cur += timedelta(days=1)
    n = len(dates)

    avg_list = [daily_avg.get((d.month, d.day)) for d in dates]

    # 재령 28일 전진 이동평균 (연말 wrap-around)
    r28_list = []
    for i in range(n):
        vals = [avg_list[(i+j) % n] for j in range(28) if avg_list[(i+j) % n] is not None]
        r28_list.append(round(float(np.mean(vals)), 1) if vals else None)

    # 보정강도 분류
    def classify(r28):
        if r28 is None:             return ('none',   '데이터 없음',     None)
        if r28 <= 4:                return ('pink',   '+6 MPa (한중)',   6)
        if r28 < 8:                 return ('orange', '+6 MPa',         6)
        if r28 < 18:                return ('yellow', '+3 MPa',         3)
        return                             ('white',  '보정 없음',         0)

    # 연도별 데이터 정리
    DISPLAY_YEARS = list(range(TARGET_YEAR - 10, TARGET_YEAR))
    year_data_by_md = defaultdict(dict)
    for d_obj, temp in all_daily.items():
        try:
            year_data_by_md[(d_obj.month, d_obj.day)][d_obj.year] = round(float(temp), 1)
        except (TypeError, ValueError):
            pass  # 변환 불가 데이터 무시

    result = []
    for i, d in enumerate(dates):
        color, label, mpa = classify(r28_list[i])
        md      = (d.month, d.day)
        yr_map  = year_data_by_md.get(md, {})
        yr_temps = [yr_map.get(yr) for yr in DISPLAY_YEARS]
        missing  = sum(1 for t in yr_temps if t is None)
        result.append({
            'date':          d.strftime('%Y-%m-%d'),
            'month':         d.month,
            'day':           d.day,
            'weekday':       WEEKDAYS[d.weekday()],
            'avg10':         avg_list[i],
            'year_temps':    yr_temps,
            'missing':       missing,
            'display_years': DISPLAY_YEARS,
            'r28':           r28_list[i],
            'color':         color,
            'label':         label,
            'mpa':           mpa,
            'no_data':       avg_list[i] is None,
            'is_future':     d > TODAY,
        })

    _cache[key] = result
    return result

# ── 엑셀 생성 ───────────────────────────────────────────────
def build_excel(stn_id, data, stn_name, target_year=None):
    TARGET_YEAR = target_year or get_target_year()
    DISPLAY_YEARS = list(range(TARGET_YEAR - 10, TARGET_YEAR))

    wb = Workbook()
    ws = wb.active
    ws.title = f"기온보정강도_{TARGET_YEAR}"
    NL = chr(10); DEG = chr(8451)

    CLR = {"pink":"FFCCCC","orange":"FFB347","yellow":"FFFF99","white":"FFFFFF",
           "hdr1":"1F3864","hdr2":"2E5496","lbl":"F2F2F2","miss":"DDDDDD",
           "none":"F0F0F0","total":"DDDDDD","basis":"FFF2CC"}
    s   = Side(style="thin")
    ALL = Border(left=s,right=s,top=s,bottom=s)
    MID = Alignment(horizontal="center",vertical="center",wrap_text=True)
    LFT = Alignment(horizontal="left",vertical="center",wrap_text=True)

    def fh(c): return PatternFill("solid",fgColor=c)
    def fd(k): return PatternFill("solid",fgColor=CLR.get(k,"FFFFFF"))
    def fn(bold=False,size=10,color="000000",italic=False):
        return Font(name="맑은 고딕",bold=bold,size=size,color=color,italic=italic)

    def set_outer_border(ws, cell_range):
        from openpyxl.utils import range_boundaries
        mn_c,mn_r,mx_c,mx_r = range_boundaries(cell_range)
        for row in range(mn_r, mx_r+1):
            for col in range(mn_c, mx_c+1):
                c = ws.cell(row=row, column=col)
                c.border = Border(
                    left   = s if col==mn_c else None,
                    right  = s if col==mx_c else None,
                    top    = s if row==mn_r else None,
                    bottom = s if row==mx_r else None
                )

    def merge_styled(rng, fill_clr=None, txt=None, bold=True, size=10,
                     color="000000", italic=False, halign="center"):
        ws.merge_cells(rng)
        from openpyxl.utils import range_boundaries
        mc,mr,_,_ = range_boundaries(rng)
        c = ws.cell(row=mr, column=mc)
        if txt is not None: c.value = txt
        c.font = fn(bold=bold,size=size,color=color,italic=italic)
        if fill_clr: c.fill = fh(fill_clr)
        c.alignment = Alignment(horizontal=halign,vertical="center",wrap_text=True)
        set_outer_border(ws, rng)

    title_name = stn_name if "관측소" in stn_name else stn_name + " 관측소"

    # ── 열 너비 ────────────────────────────────────────
    ws.column_dimensions["A"].width = 12.62
    ws.column_dimensions["B"].width = 6.62
    ws.column_dimensions["M"].width = 11.62
    ws.column_dimensions["N"].width = 11.0
    ws.column_dimensions["O"].width = 14.12
    ws.column_dimensions["P"].width = 20.12

    DS = 9; DE = DS + len(data) - 1
    FMT_IL = '0"일"'
    T_6HAN="+6 MPa (한중)"; T_6="+6 MPa"; T_3="+3 MPa"; T_0="보정 없음"
    REG_TEXT = ("KCS 14 20 10 일반콘크리트 2.2 배합"+NL+
                "KCS 14 20 40 한중콘크리트 2.2 배합")

    # ── 행1 타이틀 ──────────────────────────────────────
    merge_styled("A1:P1", fill_clr=CLR["hdr1"],
                 txt=f"{TARGET_YEAR}년 기온보정강도 조회 결과  -  {title_name}",
                 size=14, color="FFFFFF")
    ws.row_dimensions[1].height = 30

    # ── 행2 부제 (A2, P2 분리) ───────────────────────────
    c=ws["A2"]
    c.value="※ 조회 결과 결측치가 많은 경우, 데이터 신뢰도가 떨어지므로 가까운 다른 관측지점을 활용하시기 바랍니다."
    c.font=fn(italic=True,size=9,color="FF0000")
    c.alignment=Alignment(horizontal="left",vertical="center",wrap_text=False)
    c2=ws["P2"]; c2.value="건축지역품질팀"
    c2.font=fn(italic=True,size=9,color="555555")
    c2.alignment=Alignment(horizontal="right",vertical="center")
    ws.row_dimensions[2].height = 16

    # ── 행3~5 통계 ──────────────────────────────────────
    cats  = [("B3:D3","pink",T_6HAN),("E3:G3","orange",T_6),
             ("H3:J3","yellow",T_3), ("K3:M3","white",T_0)]
    temps = [("B4:D4","pink","4"+DEG+" 미만"),
             ("E4:G4","orange","4"+DEG+" 이상 ~ 8"+DEG+" 미만"),
             ("H4:J4","yellow","8"+DEG+" 이상 ~ 18"+DEG+" 미만"),
             ("K4:M4","white","18"+DEG+" 이상")]

    for rng,lbl in [("A3","구분"),("A4","온도"),("A5","적용 일자")]:
        c=ws[rng]; c.value=lbl; c.font=fn(bold=True,size=10)
        c.fill=fh(CLR["lbl"]); c.alignment=MID; c.border=ALL

    for rng,key,txt in cats:
        merge_styled(rng, fill_clr=CLR[key], txt=txt, size=10)
    for rng,key,txt in temps:
        merge_styled(rng, fill_clr=CLR[key], txt=txt, size=10)

    for rng,key,ref in [("B5:D5","pink","B3"),("E5:G5","orange","E3"),
                         ("H5:J5","yellow","H3"),("K5:M5","white","K3")]:
        merge_styled(rng, fill_clr=CLR[key],
                     txt=f"=COUNTIF(O${DS}:O${DE},{ref})", size=10, bold=True)
        from openpyxl.utils import range_boundaries
        mc,mr,_,_ = range_boundaries(rng)
        ws.cell(row=mr,column=mc).number_format = FMT_IL

    # N3=합계(회색), O3:P3=적용근거(연노랑)
    c=ws["N3"]; c.value="합계"; c.font=fn(bold=True,size=10)
    c.fill=fh(CLR["total"]); c.alignment=MID; c.border=ALL
    merge_styled("O3:P3", fill_clr=CLR["basis"], txt="적용 근거", size=10)

    # N4:N5=합계수식(회색), O4:P5=KCS규정(연노랑)
    merge_styled("N4:N5", fill_clr=CLR["total"],
                 txt="=B5+E5+H5+K5", size=10, bold=True)
    from openpyxl.utils import range_boundaries as rb
    mc,mr,_,_ = rb("N4:N5")
    ws.cell(row=mr,column=mc).number_format = FMT_IL
    merge_styled("O4:P5", fill_clr=CLR["basis"],
                 txt=REG_TEXT, size=9, bold=False)

    for r in [3,4]: ws.row_dimensions[r].height = 22
    ws.row_dimensions[5].height = 24
    ws.row_dimensions[6].height = 6

    # ── 행7~8 헤더 ──────────────────────────────────────
    merge_styled("A7:A8", fill_clr=CLR["hdr2"], txt="날짜", color="FFFFFF")
    merge_styled("B7:L7", fill_clr=CLR["hdr2"],
                 txt="연도별 평년기온 (℃)", color="FFFFFF")
    merge_styled("M7:M8", fill_clr=CLR["hdr2"],
                 txt="10년치"+NL+"평균년 값"+NL+"("+DEG+")", color="FFFFFF")
    merge_styled("N7:N8", fill_clr=CLR["hdr2"],
                 txt="예상평균기온"+NL+"(재령28일)"+NL+"("+DEG+")", color="FFFFFF")
    merge_styled("O7:O8", fill_clr=CLR["hdr2"], txt="기온보정강도", color="FFFFFF")
    # P7: "적용 기준\n(재령 28일)" (2줄)
    merge_styled("P7:P8", fill_clr=CLR["hdr2"],
                 txt="적용 기준"+NL+"(재령 28일)", color="FFFFFF")

    for i, yr in enumerate(DISPLAY_YEARS):
        col = chr(66+i)
        c=ws[f"{col}8"]; c.value=str(yr)
        c.font=fn(bold=True,size=9,color="FFFFFF")
        c.fill=fh(CLR["hdr2"]); c.alignment=MID; c.border=ALL
    # L8: "결측치" (회색)
    c=ws["L8"]; c.value="결측치"
    c.font=fn(bold=True,size=9,color="FFFFFF")
    c.fill=fh(CLR["hdr2"]); c.alignment=MID; c.border=ALL
    ws.row_dimensions[7].height = 24
    ws.row_dimensions[8].height = 24

    # ── 데이터 행 ─────────────────────────────────────────
    for i, row in enumerate(data):
        r  = i + DS; bg = row["color"]
        yr_temps = row.get("year_temps", [None]*10)
        missing  = row.get("missing", 0)

        def sc(col, val, halign="center", num_fmt=None, bold=False,
               color="000000", italic=False, fill_ovr=None):
            c = ws[col + str(r)]
            c.value = val; c.border = ALL
            c.fill = fh(fill_ovr) if fill_ovr else fd(bg)
            c.font = Font(name="맑은 고딕",size=9,bold=bold,color=color,italic=italic)
            c.alignment = Alignment(horizontal=halign,vertical="center")
            if num_fmt: c.number_format = num_fmt

        sc("A", row["date"])

        for j, temp in enumerate(yr_temps):
            col = chr(66+j)
            if temp is None:
                c=ws[col+str(r)]; c.value="-"; c.border=ALL
                c.fill=fh(CLR["miss"])  # DDDDDD 회색
                c.font=Font(name="맑은 고딕",size=9,color="999999",italic=True)
                c.alignment=Alignment(horizontal="center",vertical="center")
            else:
                sc(col, temp, num_fmt="0.0",
                   color="0000AA" if temp<0 else "000000")

        # L열: 결측치 수 표시 (0이면 비움) — 빨간색 bold, 배경 회색
        if missing > 0:
            c=ws["L"+str(r)]; c.value=missing; c.border=ALL
            c.fill=fh(CLR["miss"])  # DDDDDD 회색 배경
            c.font=Font(name="맑은 고딕",size=9,bold=True,color="FF0000")
            c.alignment=Alignment(horizontal="center",vertical="center")
        else:
            sc("L", "")

        # M열: 해당 날짜 10년 평균기온 (B~K 같은 행만) — 소수점 1자리
        m_fml = f"=ROUND(AVERAGE(B{r}:K{r}),1)"
        sc("M", m_fml, num_fmt="0.0")

        # N열: M열 기준 재령 28일 이동평균 (타설일~+27일)
        end_r = r + 27
        if end_r <= DE:
            n_fml = f"=ROUND(AVERAGE(M{r}:M{end_r}),1)"
        else:
            we = DS + (end_r - DE) - 1
            if we >= DS:
                n_fml = f"=ROUND(AVERAGE(M{r}:M{DE},M{DS}:M{we}),1)"
            else:
                n_fml = f"=ROUND(AVERAGE(M{r}:M{DE}),1)"
        sc("N", n_fml, num_fmt="0.0")

        sc("O", f"=IF(N{r}=\"\",\"-\",IF(N{r}<=4,\"{T_6HAN}\",IF(N{r}<8,\"{T_6}\",IF(N{r}<18,\"{T_3}\",\"{T_0}\"))))", bold=True)

        t_han="4"+DEG+" 미만(한중)"; t_48="4"+DEG+" 이상 ~ 8"+DEG+" 미만"
        t_818="8"+DEG+" 이상 ~ 18"+DEG+" 미만"; t_18="18"+DEG+" 이상"
        sc("P", f"=IF(N{r}=\"\",\"-\",IF(N{r}<=4,\"{t_han}\",IF(N{r}<8,\"{t_48}\",IF(N{r}<18,\"{t_818}\",\"{t_18}\"))))", halign="center")
        ws.row_dimensions[r].height = 14

    ws.freeze_panes = f"A{DS}"
    buf = io.BytesIO(); wb.save(buf); buf.seek(0)
    return buf

@app.route('/')
def index():
    return render_template('index.html')

@app.route('/api/stations')
def api_stations():
    if 'stations' in _cache:
        return jsonify(_cache['stations'])
    try:
        resp = requests.get(API_BASE, params={
            'tm1': '20250101', 'tm2': '20250101',
            'stn_id': 0, 'disp': 1, 'help': 0,
            'authKey': API_KEY
        }, timeout=30)
        resp.encoding = 'euc-kr'

        stations = []
        seen = set()
        for line in resp.text.splitlines():
            line = line.strip()
            if not line or line.startswith('#'):
                continue
            parts = line.split()
            if len(parts) < 5:
                continue
            try:
                sid = int(parts[1])
                lat = float(parts[2])
                lon = float(parts[3])
                if sid in seen:
                    continue
                seen.add(sid)
                stn_json = load_station_json()
                if sid in stn_json:
                    inf     = stn_json[sid]
                    name    = inf['name']
                    sido    = inf['sido'] or get_sido_from_coords(lat, lon)
                    sigungu = inf.get('sigungu', '')
                    stype   = inf.get('type', 'AWS')
                elif sid in STATION_INFO:
                    name, sido, sigungu = STATION_INFO[sid]
                    stype = 'ASOS'
                else:
                    name    = f'관측소 {sid}'
                    sido    = get_sido_from_coords(lat, lon)
                    sigungu = ''
                    stype   = 'AWS'
                stations.append({
                    'id': sid, 'name': name,
                    'lat': lat, 'lon': lon,
                    'sido': sido, 'sigungu': sigungu,
                    'type': stype,
                })
            except (ValueError, IndexError):
                continue

        # ── STATION_INFO 기반 ASOS 관측소 type/name 강제 보정 ─────
        # API 응답에 포함된 경우 type을 ASOS로 덮어쓰고,
        # 없는 경우 ASOS_COORDS 좌표로 강제 추가
        asos_ids_in_list = {s['id'] for s in stations if s['id'] in STATION_INFO}
        for s in stations:
            if s['id'] in STATION_INFO:
                name, sido, sigungu = STATION_INFO[s['id']]
                s['type']    = 'ASOS'
                s['name']    = name
                s['sido']    = sido
                s['sigungu'] = sigungu

        for sid, (name, sido, sigungu) in STATION_INFO.items():
            if sid not in asos_ids_in_list and sid in ASOS_COORDS:
                lat, lon = ASOS_COORDS[sid]
                stations.append({
                    'id': sid, 'name': name,
                    'lat': lat, 'lon': lon,
                    'sido': sido, 'sigungu': sigungu,
                    'type': 'ASOS',
                })

        stations.sort(key=lambda x: (
            SIDO_ORDER.index(x['sido']) if x['sido'] in SIDO_ORDER else 99,
            x['sigungu'], x['name']
        ))
        _cache['stations'] = stations
        return jsonify(stations)
    except Exception as e:
        import traceback
        print(f'[오류] api_correction stn_id={stn_id}: {e}')
        print(traceback.format_exc())
        return jsonify({'error': str(e)}), 500

@app.route('/api/refresh')
def api_refresh():
    """관측소 캐시 갱신 (update_stations.py 실행 후 호출)"""
    global _station_json_cache
    _station_json_cache = {}
    _cache.pop('stations', None)
    stn = load_station_json()
    return jsonify({'status': 'OK', 'loaded': len(stn)})

def get_station_meta(stn_id):
    """관측소 이름/시도/타입 반환 (STATION_INFO → station_info.json → 기본값 순)"""
    if stn_id in STATION_INFO:
        name, sido, sigungu = STATION_INFO[stn_id]
        return name, sido, 'ASOS'
    stn_json = load_station_json()
    if stn_id in stn_json:
        inf = stn_json[stn_id]
        return inf['name'], inf.get('sido', '기타'), inf.get('type', 'AWS')
    return f'관측소 {stn_id}', '기타', 'AWS'


@app.route('/api/correction/<int:stn_id>')
def api_correction(stn_id):
    try:
        year = request.args.get('year', type=int) or get_target_year()
        data = calc_correction(stn_id, target_year=year)
        stn_name_out, stn_sido_out, stn_type_out = get_station_meta(stn_id)
        return jsonify({'stn_id': stn_id, 'name': stn_name_out,
                        'sido': stn_sido_out, 'type': stn_type_out,
                        'data': data, 'year': year})
    except Exception as e:
        return jsonify({'error': str(e)}), 500

@app.route('/api/download/<int:stn_id>')
def api_download(stn_id):
    try:
        year = request.args.get('year', type=int) or get_target_year()
        data = calc_correction(stn_id, target_year=year)
        stn_name, _, _ = get_station_meta(stn_id)
        buf = build_excel(stn_id, data, stn_name, target_year=get_target_year())
        return send_file(
            buf,
            as_attachment=True,
            download_name=f'{get_target_year()}_기온보정강도_{stn_name}.xlsx',
            mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
        )
    except Exception as e:
        return jsonify({'error': str(e)}), 500

@app.route('/api/test')
def api_test():
    """KMA API 연결 상태 확인"""
    try:
        import requests as req
        r = req.get(API_BASE, params={
            'tm1':'20250101','tm2':'20250101',
            'stn_id':313,'disp':1,'help':0,
            'authKey':API_KEY
        }, timeout=10)
        lines = [l for l in r.text.splitlines() if l.strip() and not l.startswith('#')]
        return jsonify({
            'status': 'OK',
            'http_code': r.status_code,
            'encoding': r.encoding,
            'lines': len(lines),
            'sample': lines[0] if lines else '(없음)'
        })
    except Exception as e:
        return jsonify({'status': 'ERROR', 'message': str(e)}), 500

@app.errorhandler(Exception)
def handle_exception(e):
    import traceback
    print(f'[서버오류] {e}')
    print(traceback.format_exc())
    return jsonify({'error': str(e)}), 500

@app.route('/api/year')
def api_year():
    """현재 조회 대상 연도 반환 (UI 자동 업데이트용)"""
    return jsonify({'year': get_target_year()})

if __name__ == '__main__':
    port = int(os.environ.get('PORT', 5000))
    print('\n' + '='*60)
    print(' 대우건설 건축지역품질팀 기온보정강도 조회 시스템')
    print(f' 브라우저에서 http://localhost:{port} 을 열어주세요')
    print('='*60 + '\n')
    app.run(debug=False, host='0.0.0.0', port=port, threaded=True)
