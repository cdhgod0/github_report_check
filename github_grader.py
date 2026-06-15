"""
자바웹프로그래밍(1) 깃허브 보고서 자동 평가 도구
=====================================================
사용법:
  1. students.csv 파일 준비 (아래 CSV 형식 참고)
  2. GITHUB_TOKEN 설정 (선택, 없으면 rate limit 60회/시간)
  3. python github_grader.py 실행
  4. 결과: github_grade_result.xlsx 생성

CSV 형식 (students.csv):
  학번,이름,깃허브주소
  20210001,홍길동,https://github.com/hong123/lol-project
  20210002,김철수,https://github.com/kim456/java-web
  20210003,이영희,https://github.com/lee789
"""

import requests
import pandas as pd
import base64
import time
import re
import os
from datetime import datetime

# ──────────────────────────────────────────
# 설정
# ──────────────────────────────────────────
GITHUB_TOKEN = ""          # GitHub Personal Access Token (없어도 동작, 있으면 5000회/시간)
CSV_FILE     = "students.csv"   # 학생 목록 CSV 파일
OUTPUT_FILE  = "github_grade_result.xlsx"  # 결과 Excel 파일
REQUEST_DELAY = 0.5        # API 호출 간격 (초) - rate limit 방지

# 수업 기간 설정 (커밋 날짜 검증용)
SEMESTER_START = "2026-03-01"
SEMESTER_END   = "2026-06-30"

# ──────────────────────────────────────────
# 핵심 파일 검색 목록 (파일명만 검색)
# ──────────────────────────────────────────
CORE_FILES = {
    # 중간 범위 (2~7주차)
    "index.html":              ("중간", "2~3주차 기본 HTML"),
    "main.css":                ("중간", "4~5주차 LOL 테마 CSS"),
    "search.js":               ("중간", "6~7주차 검색 기능"),
    "toggle.js":               ("중간", "6~7주차 다크/라이트 모드"),
    # 기말 범위 (9~13주차)
    "AuthResource.java":       ("기말", "10주차 로그인 엔드포인트"),
    "User.java":               ("기말", "10주차 사용자 엔티티"),
    "SessionConfig.java":      ("기말", "10~11주차 세션 설정"),
    "DataSeeder.java":         ("기말", "10~11주차 초기 데이터"),
    "login.html":              ("기말", "10주차 로그인 페이지"),
    "register.html":           ("기말", "11주차 회원가입 페이지"),
    "input_check.js":          ("기말", "11주차 유효성 검사"),
    "input_sha256.js":         ("기말", "11주차 SHA-256 해시"),
    "login.js":                ("기말", "12주차 로그인 암호화"),
    "profile.html":            ("기말", "12~13주차 프로필 페이지"),
    "profile.js":              ("기말", "12~13주차 프로필 JS"),
    "application.properties":  ("공통", "DB 설정"),
}

# ──────────────────────────────────────────
# 코드 내 핵심 키워드 검색
# ──────────────────────────────────────────
CODE_KEYWORDS = {
    "세션체크":       ("AuthResource.java", 'context.session().get'),
    "SHA256함수":     ("input_sha256.js",   'crypto.subtle.digest'),
    "유효성정규식":   ("input_check.js",    'usernameRegex'),
    "해시적용":       ("DataSeeder.java",   'cbfdac6008'),  # 123123 해시값
    "Bootstrap연동":  ("index.html",        'bootstrap'),
    "모달구현":       ("index.html",        'data-bs-toggle="modal"'),
    "검색기능":       ("search.js",         'filter'),
    "토글함수":       ("toggle.js",         'toggleTheme'),
    "프로필업로드":   ("AuthResource.java", '/profile/upload'),
    "비밀번호변경":   ("AuthResource.java", '/profile/password'),
}

# ──────────────────────────────────────────
# GitHub API 헬퍼
# ──────────────────────────────────────────
def get_headers():
    h = {"Accept": "application/vnd.github.v3+json"}
    if GITHUB_TOKEN:
        h["Authorization"] = f"token {GITHUB_TOKEN}"
    return h

def api_get(url, timeout=10):
    """GitHub API GET 요청 + 예외처리"""
    try:
        res = requests.get(url, headers=get_headers(), timeout=timeout)
        time.sleep(REQUEST_DELAY)
        return res
    except requests.exceptions.ConnectionError:
        return None
    except requests.exceptions.Timeout:
        return None
    except Exception:
        return None

def parse_github_url(url):
    """
    GitHub URL에서 owner, repo 추출
    지원 형식:
      https://github.com/owner/repo
      https://github.com/owner/repo/
      https://github.com/owner  (저장소명 없는 경우)
    """
    if not url or not isinstance(url, str):
        return None, None

    url = url.strip().rstrip('/')

    # github.com 포함 여부 확인
    if 'github.com' not in url:
        return None, None

    # URL 파싱
    pattern = r'github\.com[:/]([^/]+)(?:/([^/]+))?'
    match = re.search(pattern, url)
    if not match:
        return None, None

    owner = match.group(1)
    repo  = match.group(2) if match.group(2) else None

    # .git 제거
    if repo and repo.endswith('.git'):
        repo = repo[:-4]

    return owner, repo

def get_repo_info(owner, repo):
    """저장소 기본 정보 조회"""
    url = f"https://api.github.com/repos/{owner}/{repo}"
    res = api_get(url)
    if res is None:
        return None, "연결 실패"
    if res.status_code == 404:
        return None, "저장소 없음(404)"
    if res.status_code == 403:
        return None, "접근 권한 없음(403)"
    if res.status_code == 200:
        return res.json(), "OK"
    return None, f"오류({res.status_code})"

def get_all_files(owner, repo):
    """
    저장소 전체 파일 트리 조회 (재귀적)
    반환: {파일명: 경로} 딕셔너리
    """
    url = f"https://api.github.com/repos/{owner}/{repo}/git/trees/HEAD?recursive=1"
    res = api_get(url)
    if res is None or res.status_code != 200:
        return {}

    data = res.json()
    files = {}
    for item in data.get('tree', []):
        if item['type'] == 'blob':
            path = item['path']
            fname = os.path.basename(path)
            # 같은 파일명이 여러 경로에 있으면 목록으로 저장
            if fname not in files:
                files[fname] = []
            files[fname].append(path)
    return files

def get_file_content(owner, repo, path):
    """파일 내용 가져오기 (base64 디코딩)"""
    url = f"https://api.github.com/repos/{owner}/{repo}/contents/{path}"
    res = api_get(url)
    if res is None or res.status_code != 200:
        return None
    data = res.json()
    if isinstance(data, list):  # 폴더인 경우
        return None
    content = data.get('content', '')
    try:
        return base64.b64decode(content).decode('utf-8', errors='ignore')
    except Exception:
        return None

def get_commits(owner, repo):
    """커밋 이력 조회 (최대 100개)"""
    url = f"https://api.github.com/repos/{owner}/{repo}/commits?per_page=100"
    res = api_get(url)
    if res is None or res.status_code != 200:
        return []
    return res.json()

def find_all_readmes(owner, repo, file_tree):
    """
    저장소 내 모든 README.md 파일 경로 반환
    최상위 + 하위 폴더 모두 포함
    """
    readmes = []
    for fname, paths in file_tree.items():
        if fname.lower() == 'readme.md':
            readmes.extend(paths)
    return readmes

# ──────────────────────────────────────────
# 평가 함수들
# ──────────────────────────────────────────
def check_readme(owner, repo, file_tree):
    """
    README.md 평가 (최대 4점)
    - 최상위 존재: 1점
    - 주차별 내용: 1점
    - 스크린샷 존재: 1점
    - 기술 스택 명시: 1점
    """
    score = 0
    details = []
    readme_paths = find_all_readmes(owner, repo, file_tree)

    if not readme_paths:
        return 0, "README.md 없음"

    # 최상위 README 존재 여부
    root_readme = [p for p in readme_paths if '/' not in p]
    if root_readme:
        score += 1
        details.append("최상위 README✅")
    else:
        details.append("최상위 README❌(하위폴더만 존재)")
        score += 0.5  # 하위 폴더에만 있어도 부분 점수

    # 모든 README 내용 합쳐서 분석
    all_content = ""
    for path in readme_paths:
        content = get_file_content(owner, repo, path)
        if content:
            all_content += content + "\n"

    if not all_content:
        return score, " / ".join(details)

    # 주차별 내용 기술 여부 (9~13주차 키워드)
    week_keywords = ["주차", "9주차", "10주차", "11주차", "12주차", "13주차",
                     "로그인", "회원가입", "암호화", "프로필", "세션"]
    week_count = sum(1 for kw in week_keywords if kw in all_content)
    if week_count >= 3:
        score += 1
        details.append(f"주차내용✅({week_count}개 키워드)")
    else:
        details.append(f"주차내용❌({week_count}개 키워드)")

    # 스크린샷 존재 여부 (이미지 파일 또는 이미지 링크)
    image_extensions = ['.png', '.jpg', '.jpeg', '.gif', '.webp']
    has_image_file = any(
        any(p.lower().endswith(ext) for ext in image_extensions)
        for paths in file_tree.values()
        for p in paths
    )
    has_image_link = bool(re.search(r'!\[.*?\]\(.*?\)', all_content))

    if has_image_file or has_image_link:
        score += 1
        details.append("스크린샷✅")
    else:
        details.append("스크린샷❌")

    # 기술 스택 명시
    tech_keywords = ["quarkus", "bootstrap", "mysql", "java", "javascript",
                     "html", "css", "panache", "sha-256", "sha256"]
    tech_count = sum(1 for kw in tech_keywords if kw in all_content.lower())
    if tech_count >= 3:
        score += 1
        details.append(f"기술스택✅({tech_count}개)")
    else:
        details.append(f"기술스택❌({tech_count}개)")

    return min(score, 4), " / ".join(details)

def check_commits(owner, repo):
    """
    커밋 이력 평가 (최대 4점)
    - 중간 범위 커밋: 1점
    - 기말 범위 커밋: 1점
    - 총 5회 이상: 1점
    - 수업 기간 내 작성: 1점
    """
    score = 0
    details = []
    commits = get_commits(owner, repo)

    if not commits:
        return 0, "커밋 없음"

    total = len(commits)
    if total >= 5:
        score += 1
        details.append(f"총{total}회✅")
    else:
        details.append(f"총{total}회❌(5회 미만)")

    # 커밋 메시지에서 중간/기말 범위 확인
    messages = [c.get('commit', {}).get('message', '').lower() for c in commits]
    mid_kw   = ["2주", "3주", "4주", "5주", "6주", "7주", "중간", "html", "css", "javascript"]
    final_kw = ["9주", "10주", "11주", "12주", "13주", "기말", "로그인", "회원", "프로필"]

    has_mid   = any(any(kw in msg for kw in mid_kw) for msg in messages)
    has_final = any(any(kw in msg for kw in final_kw) for msg in messages)

    if has_mid:
        score += 1
        details.append("중간범위커밋✅")
    else:
        details.append("중간범위커밋❌")

    if has_final:
        score += 1
        details.append("기말범위커밋✅")
    else:
        details.append("기말범위커밋❌")

    # 수업 기간 내 커밋 여부
    semester_start = datetime.strptime(SEMESTER_START, "%Y-%m-%d")
    semester_end   = datetime.strptime(SEMESTER_END,   "%Y-%m-%d")
    in_semester = 0
    last_commit_date = None

    for c in commits:
        date_str = c.get('commit', {}).get('committer', {}).get('date', '')
        if date_str:
            try:
                dt = datetime.strptime(date_str[:10], "%Y-%m-%d")
                if semester_start <= dt <= semester_end:
                    in_semester += 1
                if last_commit_date is None:
                    last_commit_date = dt
            except Exception:
                pass

    if in_semester >= 3:
        score += 1
        details.append(f"수업기간내{in_semester}회✅")
    else:
        details.append(f"수업기간내{in_semester}회❌")

    last_str = last_commit_date.strftime("%Y-%m-%d") if last_commit_date else "알수없음"
    details.append(f"최근커밋:{last_str}")

    return min(score, 4), " / ".join(details)

def check_core_files(file_tree):
    """
    핵심 파일 존재 여부 (최대 7점)
    중간 1.5점 + 기말 5.5점
    """
    score = 0
    found = []
    missing = []

    # 점수 배분
    score_map = {
        # 중간 범위
        "index.html":             0.5,
        "main.css":               0.5,
        "search.js":              0.25,
        "toggle.js":              0.25,
        # 기말 범위
        "AuthResource.java":      1.0,
        "User.java":              0.5,
        "SessionConfig.java":     0.5,
        "DataSeeder.java":        0.5,
        "login.html":             0.5,
        "register.html":          0.5,
        "input_check.js":         0.5,
        "input_sha256.js":        0.5,
        "login.js":               0.5,
        "profile.html":           0.5,
        "profile.js":             0.5,
        "application.properties": 0.5,
    }

    for fname, pts in score_map.items():
        if fname.lower() in {k.lower() for k in file_tree.keys()}:
            score += pts
            found.append(fname)
        else:
            missing.append(fname)

    detail = f"존재({len(found)}): {', '.join(found[:5])}{'...' if len(found)>5 else ''}"
    if missing:
        detail += f" | 누락({len(missing)}): {', '.join(missing[:3])}{'...' if len(missing)>3 else ''}"

    return min(round(score, 2), 7), detail

def check_code_quality(owner, repo, file_tree):
    """
    코드 구현 완성도 (최대 5점)
    핵심 키워드 파일 내 검색
    """
    score = 0
    details = []

    # 파일별 캐시 (동일 파일 중복 다운로드 방지)
    file_cache = {}

    def get_cached(fname):
        if fname in file_cache:
            return file_cache[fname]
        # 저장소 내 해당 파일명 찾기
        paths = []
        for fn, ps in file_tree.items():
            if fn.lower() == fname.lower():
                paths = ps
                break
        if not paths:
            file_cache[fname] = None
            return None
        content = get_file_content(owner, repo, paths[0])
        file_cache[fname] = content
        return content

    # 점수 배분 (총 5점)
    checks = [
        # (설명, 파일명, 키워드, 점수)
        ("Bootstrap연동",   "index.html",          "bootstrap",                0.5),
        ("모달구현",        "index.html",          'data-bs-toggle="modal"',   0.5),
        ("검색기능",        "search.js",           "filter",                   0.5),
        ("토글함수",        "toggle.js",           "toggleTheme",              0.5),
        ("세션체크",        "AuthResource.java",   "context.session().get",    0.5),
        ("SHA256함수",      "input_sha256.js",     "crypto.subtle.digest",     0.5),
        ("유효성정규식",    "input_check.js",      "usernameRegex",            0.5),
        ("해시적용",        "DataSeeder.java",     "cbfdac6008",               0.5),
        ("프로필업로드",    "AuthResource.java",   "/profile/upload",          0.5),
        ("비밀번호변경",    "AuthResource.java",   "/profile/password",        0.5),
    ]

    for label, fname, keyword, pts in checks:
        content = get_cached(fname)
        if content and keyword in content:
            score += pts
            details.append(f"{label}✅")
        else:
            details.append(f"{label}❌")

    return min(round(score, 2), 5), " / ".join(details)

# ──────────────────────────────────────────
# 메인 평가 함수
# ──────────────────────────────────────────
def evaluate_student(row):
    """학생 1명 평가"""
    student_id = str(row.get('학번', '')).strip()
    name       = str(row.get('이름', '')).strip()
    github_url = str(row.get('깃허브주소', '')).strip()

    result = {
        '학번':         student_id,
        '이름':         name,
        '깃허브주소':   github_url,
        '상태':         '',
        'README(4점)':  0,
        '커밋(4점)':    0,
        '핵심파일(7점)': 0,
        '코드완성도(5점)': 0,
        '합계(20점)':   0,
        'README_상세':  '',
        '커밋_상세':    '',
        '파일_상세':    '',
        '코드_상세':    '',
        '비고':         '',
    }

    # ── URL 유효성 검사
    if not github_url or github_url in ('nan', '', 'None'):
        result['상태'] = '주소없음'
        result['비고'] = '깃허브 주소 미제출'
        return result

    owner, repo = parse_github_url(github_url)

    if not owner:
        result['상태'] = 'URL오류'
        result['비고'] = f'URL 파싱 실패: {github_url}'
        return result

    # ── 저장소명이 없는 경우 (계정 주소만 입력)
    if not repo:
        # 해당 계정의 저장소 목록에서 첫 번째 public 저장소 사용
        repos_url = f"https://api.github.com/users/{owner}/repos?per_page=10&sort=updated"
        res = api_get(repos_url)
        if res is None or res.status_code != 200:
            result['상태'] = '접근불가'
            result['비고'] = f'계정 접근 실패: {owner}'
            return result
        repos_list = res.json()
        if not repos_list:
            result['상태'] = '저장소없음'
            result['비고'] = '공개 저장소 없음'
            return result
        # 가장 최근 업데이트된 저장소 선택
        repo = repos_list[0]['name']
        result['비고'] = f'저장소명 추정: {repo}'

    # ── 저장소 접근 확인
    repo_info, status = get_repo_info(owner, repo)
    if repo_info is None:
        result['상태'] = status
        result['비고'] = f'{status}: {github_url}'
        return result

    result['상태'] = '정상'
    print(f"  ✅ {name} ({owner}/{repo}) 분석 중...")

    # ── 전체 파일 트리 조회
    file_tree = get_all_files(owner, repo)
    if not file_tree:
        result['상태'] = '파일조회실패'
        result['비고'] = '파일 트리 조회 실패'
        return result

    # ── 각 항목 평가
    readme_score, readme_detail   = check_readme(owner, repo, file_tree)
    commit_score, commit_detail   = check_commits(owner, repo)
    file_score,   file_detail     = check_core_files(file_tree)
    code_score,   code_detail     = check_code_quality(owner, repo, file_tree)

    total = readme_score + commit_score + file_score + code_score

    result['README(4점)']       = readme_score
    result['커밋(4점)']         = commit_score
    result['핵심파일(7점)']     = file_score
    result['코드완성도(5점)']   = code_score
    result['합계(20점)']        = round(total, 2)
    result['README_상세']       = readme_detail
    result['커밋_상세']         = commit_detail
    result['파일_상세']         = file_detail
    result['코드_상세']         = code_detail

    return result

# ──────────────────────────────────────────
# 실행
# ──────────────────────────────────────────
def main():
    print("=" * 60)
    print("자바웹프로그래밍(1) 깃허브 보고서 자동 평가 도구")
    print("=" * 60)

    # CSV 파일 로드
    if not os.path.exists(CSV_FILE):
        print(f"\n❌ '{CSV_FILE}' 파일이 없습니다.")
        print("\n📋 CSV 파일 형식:")
        print("  학번,이름,깃허브주소")
        print("  20210001,홍길동,https://github.com/hong123/lol-project")
        print("  20210002,김철수,https://github.com/kim456/java-web")
        print("\n같은 폴더에 students.csv 파일을 만들고 다시 실행하세요.")
        return

    try:
        df_students = pd.read_csv(CSV_FILE, dtype=str, encoding='utf-8-sig')
    except UnicodeDecodeError:
        df_students = pd.read_csv(CSV_FILE, dtype=str, encoding='cp949')

    # 컬럼명 정리
    df_students.columns = df_students.columns.str.strip()
    print(f"\n✅ 학생 수: {len(df_students)}명")
    print(f"✅ 컬럼: {list(df_students.columns)}\n")

    # 필수 컬럼 확인
    required_cols = ['학번', '이름', '깃허브주소']
    missing_cols = [c for c in required_cols if c not in df_students.columns]
    if missing_cols:
        print(f"❌ CSV 필수 컬럼 없음: {missing_cols}")
        print(f"   현재 컬럼: {list(df_students.columns)}")
        return

    # 평가 실행
    results = []
    for idx, row in df_students.iterrows():
        name = row.get('이름', '')
        url  = row.get('깃허브주소', '')
        print(f"[{idx+1}/{len(df_students)}] {name} 평가 중... ({url})")
        try:
            result = evaluate_student(row)
        except Exception as e:
            result = {
                '학번':             row.get('학번', ''),
                '이름':             row.get('이름', ''),
                '깃허브주소':       row.get('깃허브주소', ''),
                '상태':             '오류',
                'README(4점)':      0,
                '커밋(4점)':        0,
                '핵심파일(7점)':    0,
                '코드완성도(5점)':  0,
                '합계(20점)':       0,
                'README_상세':      '',
                '커밋_상세':        '',
                '파일_상세':        '',
                '코드_상세':        '',
                '비고':             f'예외 발생: {str(e)}',
            }
        results.append(result)
        print(f"   → 합계: {result['합계(20점)']}점 / 상태: {result['상태']}")

    # 결과 DataFrame 생성
    df_result = pd.DataFrame(results)

    # Excel 저장 (시트 2개: 요약 + 상세)
    with pd.ExcelWriter(OUTPUT_FILE, engine='openpyxl') as writer:

        # ── 시트 1: 요약 (점수만)
        summary_cols = ['학번', '이름', '깃허브주소', '상태',
                        'README(4점)', '커밋(4점)', '핵심파일(7점)',
                        '코드완성도(5점)', '합계(20점)', '비고']
        df_result[summary_cols].to_excel(writer, sheet_name='점수요약', index=False)

        # ── 시트 2: 상세 (모든 항목)
        df_result.to_excel(writer, sheet_name='상세분석', index=False)

        # ── 시트 3: 오류/주의 목록
        df_warn = df_result[df_result['상태'] != '정상']
        if not df_warn.empty:
            df_warn[summary_cols].to_excel(writer, sheet_name='주의학생', index=False)

    print(f"\n{'='*60}")
    print(f"✅ 평가 완료!")
    print(f"   결과 파일: {OUTPUT_FILE}")
    print(f"   정상 처리: {len(df_result[df_result['상태']=='정상'])}명")
    print(f"   오류/주의: {len(df_result[df_result['상태']!='정상'])}명")
    print(f"\n📊 점수 분포:")
    print(df_result[['이름', '합계(20점)', '상태']].to_string(index=False))
    print(f"{'='*60}")

if __name__ == "__main__":
    main()
