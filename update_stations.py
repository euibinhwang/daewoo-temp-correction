"""
대우건설 건축지역품질팀 - 관측소 정보 자동 업데이트
"""
import requests, json, os, sys, time, warnings
from datetime import datetime
warnings.filterwarnings('ignore')  # SSL 경고 무시

API_KEY  = 'LsqByiyYQqeKgcosmIKnCw'
INF_URL  = 'https://apihub.kma.go.kr/api/typ01/url/stn_inf.php'
OUT_FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'station_info.json')

HEADERS = {
    'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 Chrome/120.0 Safari/537.36',
    'Accept': 'text/html,application/xhtml+xml,*/*',
}

LAW_ID_SIDO = {
    '11':'서울특별시', '21':'부산광역시', '22':'대구광역시',
    '23':'인천광역시', '24':'광주광역시', '25':'대전광역시',
    '26':'울산광역시', '29':'세종특별자치시',
    '41':'경기도',     '42':'강원특별자치도', '51':'강원특별자치도',
    '43':'충청북도',   '44':'충청남도',
    '45':'전북특별자치도', '52':'전북특별자치도',
    '46':'전라남도',   '47':'경상북도',
    '48':'경상남도',   '50':'제주특별자치도',
}

def get_sido_from_coords(lat, lon):
    if 33.1<=lat<=33.65 and 125.9<=lon<=127.1: return '제주특별자치도'
    if 34.95<=lat<=35.42 and 128.80<=lon<=129.35: return '부산광역시'
    if 35.30<=lat<=35.76 and 128.90<=lon<=129.42: return '울산광역시'
    if 35.58<=lat<=36.00 and 128.35<=lon<=128.82: return '대구광역시'
    if 35.04<=lat<=35.28 and 126.70<=lon<=127.00: return '광주광역시'
    if 36.40<=lat<=36.75 and 127.10<=lon<=127.42: return '세종특별자치시'
    if 36.20<=lat<=36.55 and 127.25<=lon<=127.65: return '대전광역시'
    if 37.42<=lat<=37.70 and 126.73<=lon<=127.18: return '서울특별시'
    if 37.20<=lat<=37.80 and 126.10<=lon<=126.85: return '인천광역시'
    if lat>=36.80 and 127.55<=lon<=129.45: return '강원특별자치도'
    if 36.85<=lat<=38.30 and 126.10<=lon<=127.90: return '경기도'
    if 36.00<=lat<=37.10 and 125.80<=lon<=127.60: return '충청남도'
    if 36.00<=lat<=37.30 and 127.20<=lon<=128.62: return '충청북도'
    if 35.50<=lat<=37.52 and 127.80<=lon<=129.65: return '경상북도'
    if 34.45<=lat<=35.75 and 127.80<=lon<=129.42: return '경상남도'
    if 35.10<=lat<=36.30 and 126.10<=lon<=127.95: return '전북특별자치도'
    if 33.80<=lat<=35.50 and 124.95<=lon<=127.90: return '전라남도'
    return '기타'

def fetch(inf_type, label, max_retry=3):
    for attempt in range(1, max_retry+1):
        try:
            print(f'  {label} 수집 중... (시도 {attempt}/{max_retry})', end=' ', flush=True)
            resp = requests.get(INF_URL,
                params={'inf':inf_type,'stn':'','tm':'202501010900','help':1,'authKey':API_KEY},
                headers=HEADERS,
                timeout=60,
                verify=False)  # SSL 인증서 검증 우회 (회사 네트워크 대응)
            resp.encoding = 'euc-kr'

            if 'Host not in allowlist' in resp.text:
                print('❌ API 권한 없음')
                return {}

            result = {}
            for line in resp.text.splitlines():
                line = line.strip()
                if not line or line.startswith('#'): continue
                parts = line.split()
                if len(parts) < 9: continue
                try:
                    sid    = int(parts[0])
                    lon    = float(parts[1])
                    lat    = float(parts[2])
                    name   = parts[8] if parts[8] != '----' else f'관측소 {sid}'
                    law_id = parts[11] if len(parts) > 11 else ''
                    sido   = LAW_ID_SIDO.get(law_id[:2], '') if law_id else ''
                    if not sido:
                        sido = get_sido_from_coords(lat, lon)
                    result[str(sid)] = {
                        'name':name, 'sido':sido,
                        'sigungu':'', 'type':label,
                        'lat':lat, 'lon':lon
                    }
                except: continue

            print(f'{len(result)}개 완료')
            return result

        except requests.exceptions.Timeout:
            print('⏱ 타임아웃')
            if attempt < max_retry:
                print(f'  {attempt+1}번째 재시도 대기 중...')
                time.sleep(3)
        except Exception as e:
            print(f'❌ {e}')
            return {}
    return {}

def main():
    print('='*50)
    print(' 대우건설 건축지역품질팀 관측소 정보 업데이트')
    print('='*50)

    # ASOS, AWS 각각 수집 후 합치기
    # 겹치는 지점번호는 ASOS 우선, AWS 전용 지점은 AWS로 유지
    asos_data = fetch('SFC', 'ASOS')
    aws_data  = fetch('AWS', 'AWS')
    all_stations = {}
    all_stations.update(aws_data)   # AWS 먼저
    all_stations.update(asos_data)  # ASOS로 겹치는 지점 덮어쓰기 (ASOS 우선)
    print(f'  ASOS: {len(asos_data)}개, AWS: {len(aws_data)}개, 합계: {len(all_stations)}개 (중복 제거)')

    if not all_stations:
        print('\n❌ 수집 실패 - 기본값으로 서버를 시작합니다.')
        sys.exit(0)  # 실패해도 서버는 시작되게 0으로 종료

    with open(OUT_FILE, 'w', encoding='utf-8') as f:
        json.dump({
            'updated': datetime.now().strftime('%Y-%m-%d %H:%M'),
            'total': len(all_stations),
            'stations': all_stations
        }, f, ensure_ascii=False, indent=2)

    print(f'\n✅ {len(all_stations)}개 저장 완료 → station_info.json')
    print('서버 시작 중...\n')

if __name__ == '__main__':
    main()
