#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""광주·전남 늘봄 공고 — 정적 웹 데이터 자동 갱신 스크립트.

늘봄허브(neulbomhub.kosac.re.kr, 광주·전남)와 신나는 방과후(after.gen.go.kr)에서
최신 공고를 모아 정적 웹(GitHub Pages)이 읽는 두 파일을 다시 만든다.

    data/notices.json   공고 목록 + 광주 학교 정보 + 전남 교육청 공고(시드 유지)
    data/yoy.json       광주 초등학교 미공고학교 비교

상태(상세·첨부 추출 캐시, 학교·작년 데이터)는 scripts/state/ 에 두므로
외부 경로나 데이터베이스 없이 이 저장소 안에서만 동작한다.

사용:
    python scripts/update_data.py              # 수집 + 갱신
    python scripts/update_data.py --offline    # 네트워크 없이 캐시로만 다시 생성

의존성: requests, lxml, pymupdf(또는 pypdf), openpyxl, python-docx (없어도 일부 형식만 제한)
"""
import os
import re
import sys
import ssl
import json
import time
import shutil
import zipfile
import tempfile
import argparse
import uuid
import datetime
import subprocess
import xml.etree.ElementTree as ET
from urllib.parse import quote, unquote

import requests
from requests.adapters import HTTPAdapter

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DATA_DIR = os.path.join(ROOT, "data")
STATE_DIR = os.path.join(ROOT, "scripts", "state")
DATA_PATH = os.path.join(DATA_DIR, "notices.json")
YOY_PATH = os.path.join(DATA_DIR, "yoy.json")
CACHE_PATH = os.path.join(STATE_DIR, "cache.json")
HIST_PATH = os.path.join(STATE_DIR, "historical.json")

KST = datetime.timezone(datetime.timedelta(hours=9))
JNE_REGIONS = ["담양", "나주", "곡성", "장성", "화순"]

_TMP_DIR = None


def tmp_dir():
    global _TMP_DIR
    if _TMP_DIR is None:
        _TMP_DIR = tempfile.mkdtemp(prefix="neulbom-")
    return _TMP_DIR


# ==========================================================================
# 늘봄허브 · 신나는 방과후 상수와 수집기
# ==========================================================================
BASE = "https://neulbomhub.kosac.re.kr"
LIST_PAGE = BASE + "/hmpg/prpb/papr/paprListPage.do"
LIST_PGNG = BASE + "/hmpg/prpb/papr/paprListPgng.do"
DETAIL_PAGE = BASE + "/hmpg/prpb/papr/paprDetail.do"
FILE_DL = BASE + "/hmpg/comm/file/fileDownLoad.do"
UA = ("Mozilla/5.0 (Linux; Android 14; SM-S918B) AppleWebKit/537.36 "
      "(KHTML, like Gecko) Chrome/120.0.0.0 Mobile Safari/537.36")

REGION_CODES = [("R0500", "광주"), ("R1300", "전남")]
REGION_NAMES = ["광주", "전남"]

# 신나는 방과후 공고 — 광주늘봄지원센터 '늘봄학교 외부강사(구인)' 게시판
AFTER_BASE = "https://after.gen.go.kr"
AFTER_CATE = "003001001001"
AFTER_SINCE = "2026-12-14"       # 등록일 이 날 이후 공고만 모은다
AFTER_TTL_SECONDS = 30 * 60
AFTER_HEUR_VERSION = 5
STATUS_NAMES = ["모집중", "모집예정", "모집마감"]
STATUS_FROM_TEXT = {"모집중": 0, "모집예정": 1, "모집대기": 1, "모집마감": 2, "마감": 2,
                    "선정완료": 2, "종료": 2}

SUBJECTS = ["로봇과학", "컴퓨터", "코딩", "3D펜", "항공드론", "과학", "창의수학", "미술", "공예",
            "음악", "댄스", "체육", "영어", "중국어", "한자", "바둑·체스", "주산·암산",
            "논술", "역사", "요리", "보드게임", "기타"]

TTL_SECONDS = 30 * 60          # auto refresh when cached list is older than 30 minutes
WINDOW_BACK_DAYS = 14
WINDOW_FORWARD_DAYS = 60
HEUR_VERSION = 11               # bump when the field heuristics change (re-extract from cache)

def make_session():
    s = requests.Session()
    s.headers.update({
        "User-Agent": UA,
        "Accept-Language": "ko-KR,ko;q=0.9,en;q=0.8",
        "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
    })
    return s


def _list_form(code, page, size, bgng, end):
    return {
        "miv_pageNo": str(page), "miv_pageSize": str(size), "total_cnt": "", "LISTOP": "",
        "prgrm_pbanc_mng_no": "", "sort": "", "searchkey": "prrg", "scType": "PG1",
        "sel_oper_rgn_mclsf_cd": "",
        "recmnt_month": "0", "recmnt_bgng": bgng, "recmnt_end": end,
        "list_prgrm_status": "Y", "list_prgrm_status_ALL": "Y",
        "list_oper_rgn_lclsf_cd": code, "list_oper_rgn_mclsf_cd": "",
        "searchtxt": "",
    }

def _clean_cell(html_text):
    x = re.sub(r'<span class="w_hidden">.*?</span>', " ", html_text, flags=re.S)
    x = re.sub(r"<br\s*/?>", " ", x)
    x = re.sub(r"<[^>]+>", " ", x)
    x = x.replace("&nbsp;", " ").replace("&amp;", "&").replace("&lt;", "<").replace("&gt;", ">")
    x = x.replace("&#039;", "'").replace("&quot;", '"')
    return re.sub(r"\s+", " ", x).strip()


def parse_list_rows(page_html, region_idx_guess=0):
    rows = []
    for m in re.finditer(r"<tr>(.*?)</tr>", page_html, re.S):
        block = m.group(1)
        idm = re.search(r"paprDetail\('E',\s*'([0-9A-Fa-f]+)'\)", block)
        if not idm:
            continue
        cells = re.findall(r"<td[^>]*>(.*?)</td>", block, re.S)
        if len(cells) < 10:
            continue
        c = [_clean_cell(x) for x in cells]
        nid = idm.group(1)
        title = c[5] or c[1]
        school = c[3]
        regcell = c[2]
        if "(전남)" in regcell:
            region_idx = 1
        elif "(광주)" in regcell:
            region_idx = 0
        else:
            region_idx = region_idx_guess
        parts = regcell.split()
        district = parts[-1] if parts else ""
        category = c[4]
        status_idx = STATUS_FROM_TEXT.get(c[9], 2)
        pm = re.search(r"(\d{4}-\d{2}-\d{2})\s*~\s*(\d{4}-\d{2}-\d{2})", c[6])
        start, end = (pm.group(1), pm.group(2)) if pm else ("", "")
        grades = "".join(re.findall(r"(\d)학년", c[7]))
        cap_m = re.search(r"운영\s*:?\s*(\d+)", c[8])
        ap_m = re.search(r"신청\s*:?\s*(\d+)", c[8])
        cap = int(cap_m.group(1)) if cap_m else 0
        applied = int(ap_m.group(1)) if ap_m else 0
        subj = classify_subject(title, category)
        rows.append([nid, title, school, district, region_idx, status_idx, start, end,
                     grades, cap, applied, subj])
    return rows


def fetch_all_rows():
    """Fetch the notice list for 광주 and 전남 (rolling window)."""
    today = datetime.date.today()
    bgng = (today - datetime.timedelta(days=WINDOW_BACK_DAYS)).isoformat()
    end = (today + datetime.timedelta(days=WINDOW_FORWARD_DAYS)).isoformat()
    s = make_session()
    r = s.get(LIST_PAGE, timeout=(5, 12))
    r.raise_for_status()
    rows = []
    seen = set()
    for ri, (code, _label) in enumerate(REGION_CODES):
        page = 1
        total_pages = 1
        while page <= total_pages and page <= 25:
            data = _list_form(code, page, 200, bgng, end)
            resp = s.post(LIST_PGNG, data=data, timeout=(5, 14), headers={
                "Referer": LIST_PAGE, "X-Requested-With": "XMLHttpRequest"})
            resp.raise_for_status()
            txt = resp.text
            m = re.search(r"검색결과 총 <span>(\d+)</span>건 \(<span>(\d+)</span>/(\d+)\)", txt)
            if m:
                total_pages = max(1, int(m.group(3)))
            for row in parse_list_rows(txt, ri):
                if row[0] in seen:
                    continue
                seen.add(row[0])
                rows.append(row)
            page += 1
            if page <= total_pages:
                time.sleep(0.2)
        time.sleep(0.15)
    return rows, [bgng, end]

SUBJECT_RULES = [
    ("체육", ["음악줄넘기", "줄넘기", "배드민턴", "뉴스포츠", "스포츠", "놀이체육", "체육놀이", "체육",
              "축구", "풋살", "농구", "야구", "티볼", "태권도", "요가", "체조", "스태킹", "활쏘기",
              "신체활용", "검도", "외발자전거", "탁구", "피구", "플로어볼", "배구", "수영", "인라인",
              "스케이트", "승마", "골프", "양궁", "씨름", "유도", "합기도", "클라이밍", "자전거"]),
    ("로봇과학", ["로봇", "로보틱스"]),
    ("3D펜", ["3d펜", "3d프린", "3디펜"]),
    ("항공드론", ["드론", "항공"]),
    ("코딩", ["코딩", "프로그래밍", "소프트웨어", "인공지능", "ai놀이", "ai코딩", "ai융합",
              "ai교육", "ai체험", "생성형ai", "엔트리", "스크래치", "파이썬", "메타버스"]),
    ("컴퓨터", ["컴퓨터", "오피스", "문서작성", "엑셀", "파워포인트", "컴활", "정보화", "한컴", "타자"]),
    ("바둑·체스", ["바둑", "체스"]),
    ("주산·암산", ["주산", "암산"]),
    ("한자", ["한자", "한문"]),
    ("중국어", ["중국어"]),
    ("영어", ["영어", "english"]),
    ("논술", ["논술", "독서", "책놀이", "그림책", "동화", "토론", "스피치", "글쓰기", "문해력",
              "독해", "국어"]),
    ("역사", ["역사", "한국사"]),
    ("창의수학", ["수학"]),
    ("요리", ["요리", "쿠킹", "쿠키", "제과", "제빵", "베이킹", "푸드아트"]),
    ("보드게임", ["보드게임", "보드부", "창의보드", "퍼즐", "큐브", "전래놀이", "전통놀이",
              "교실놀이", "창의놀이"]),
    ("미술", ["미술", "회화", "캘리그래피", "캘리그라피", "pop", "일러스트", "손글씨", "바른글씨",
              "웹툰", "만화", "캐릭터", "드로잉", "수채화", "아크릴", "소묘", "조소",
              "미디어디자인", "디자인"]),
    ("공예", ["공예", "종이접기", "종이놀이", "클레이", "북아트", "만들기", "칼라믹스",
              "창의블럭", "창의블록", "블럭", "블록", "레고", "목공", "비즈", "레진", "라탄",
              "업사이클", "양말목", "미니어처", "점토", "가죽"]),
    ("댄스", ["댄스", "힙합", "발레", "무용", "k-pop", "케이팝", "kpop", "치어리딩"]),
    ("음악", ["음악", "바이올린", "피아노", "플루트", "플룻", "플릇", "가야금", "통기타", "기타부",
              "색소폰", "타악기", "우쿨렐레", "우쿠렐레", "오카리나", "오케스트라", "합창", "금관",
              "목관", "현악", "첼로", "드럼", "악기", "리코더", "난타", "밴드", "농악", "사물놀이",
              "국악", "모둠북", "장구", "단소", "칼림바", "해금", "대금", "소금", "피리", "거문고",
              "아쟁", "성악", "보컬", "뮤지컬", "실용음악"]),
    ("과학", ["과학", "실험", "생명", "생명탐구", "융합", "스팀", "발명", "생태", "천문", "우주"]),
]


def _enrich_title(title, req=""):
    if not req or _match_subject_rules(title) is not None:
        return title
    m = re.search(r"(?:방과후|맞춤형)\s*프로그램\s*\(([^)]+)\)", req)
    if m:
        prog = m.group(1).strip()
        if prog and len(prog) <= 24 and prog not in title and not re.search(r"주\s*\d+회", prog):
            return f"[{prog}] {title}"
    return title


def _match_subject_rules(text):
    t = re.sub(r"\s+", "", text or "").lower()
    if not t:
        return None
    if "통기타" in t or "기타부" in t:
        return SUBJECTS.index("음악")
    for subj, kws in SUBJECT_RULES:
        for k in kws:
            if k.replace(" ", "") in t:
                return SUBJECTS.index(subj)
    return None


def classify_subject(title, category="", req=""):
    t = re.sub(r"\s+", "", title or "").lower()
    c = category or ""
    if "기타" in t and "음악" in c:
        return SUBJECTS.index("음악")
    hit = _match_subject_rules(title)
    if hit is not None:
        return hit
    if req:
        for m in re.findall(r"(?:방과후|맞춤형)?\s*프로그램\s*\(([^)]+)\)", req):
            hit = _match_subject_rules(m)
            if hit is not None:
                return hit
        head = " ".join((req or "").splitlines()[:2])
        hit = _match_subject_rules(head)
        if hit is not None:
            return hit
    if "체육" in c:
        return SUBJECTS.index("체육")
    if "음악" in c:
        return SUBJECTS.index("음악")
    if "미술" in c:
        return SUBJECTS.index("미술")
    if "과학" in c:
        return SUBJECTS.index("과학")
    if "수학" in c:
        return SUBJECTS.index("창의수학")
    if "영어" in c:
        return SUBJECTS.index("영어")
    if "한자" in c or "한문" in c:
        return SUBJECTS.index("한자")
    if "중국어" in c:
        return SUBJECTS.index("중국어")
    if "바둑" in c:
        return SUBJECTS.index("바둑·체스")
    if "디지털" in c or "코딩" in c or "소프트웨어" in c:
        return SUBJECTS.index("코딩")
    if "컴퓨터" in c:
        return SUBJECTS.index("컴퓨터")
    if "문학" in c or "독서" in c:
        return SUBJECTS.index("논술")
    if "역사" in c:
        return SUBJECTS.index("역사")
    if "기술" in c:
        return SUBJECTS.index("과학")
    return SUBJECTS.index("기타")

def _txt(el):
    if el is None:
        return ""
    return re.sub(r"\s+", " ", el.text_content().replace("\xa0", " ")).strip()


def _lines(el):
    """Text lines of an element, keeping <br> as line breaks."""
    parts = []

    def walk(e):
        tag = e.tag if isinstance(e.tag, str) else ""
        if tag == "br":
            parts.append("\n")
            return
        if e.text:
            parts.append(e.text)
        for ch in e:
            walk(ch)
            if ch.tail:
                parts.append(ch.tail)

    walk(el)
    raw = "".join(parts).replace("\xa0", " ").replace("～", "~")
    out = []
    for ln in raw.split("\n"):
        ln = re.sub(r"[ \t]+", " ", ln).strip()
        if ln:
            out.append(ln)
    return out


DAY_NUM = {"월": 1, "화": 2, "수": 3, "목": 4, "금": 5, "토": 6, "일": 7}


def parse_detail(html_text, nid):
    from lxml import html as LH
    doc = LH.fromstring(html_text)
    d = {"id": nid}
    st = doc.xpath('//div[contains(@class,"txt_wrap")]//span[contains(@class,"state")]')
    d["state"] = _txt(st[0]) if st else ""
    h3 = doc.xpath('//div[contains(@class,"txt_wrap")]//h3')
    d["title"] = _txt(h3[0]) if h3 else ""

    head = {}
    for dl in doc.xpath('//div[contains(@class,"program_detail")]//dl'):
        dt = dl.xpath("./dt")
        dd = dl.xpath("./dd")
        if dt and dd:
            head[_txt(dt[0])] = _txt(dd[0])
    d["kind"] = head.get("구분", "")
    d["school"] = head.get("학교명", "")
    d["office"] = head.get("시도교육청", "")
    d["district"] = head.get("교육지원청", "")
    d["phone"] = head.get("전화번호", "")
    d["address"] = head.get("학교주소", "")

    fields = {}
    for tr in doc.xpath('//div[contains(@class,"boardview")]/table/tbody/tr'):
        ths = tr.xpath("./th")
        tds = tr.xpath("./td")
        for k in range(len(ths)):
            key = _txt(ths[k])
            val = tds[k] if k < len(tds) else None
            if key == "요일/시간대":
                fields[key] = None
            else:
                fields[key] = _lines(val) if val is not None else []

    def one(key):
        v = fields.get(key) or []
        return " ".join(v).strip()

    d["category"] = one("분류")
    d["class_type"] = one("학급분류")
    d["grades"] = one("대상")
    d["qualification"] = one("지원 자격")
    d["class_info"] = one("학급 정보")
    d["hours"] = one("운영 차시")
    d["recruit_period"] = one("모집 기간")
    d["operate_period"] = one("운영 기간")

    place_lines = fields.get("운영 장소") or []
    d["place"] = place_lines[0] if place_lines else ""
    d["place_detail"] = ""
    d["transport"] = ""
    for ln in place_lines[1:]:
        m = re.search(r"상세\s*위치\s*정보\s*:\s*(.*)", ln)
        if m:
            d["place_detail"] = m.group(1).strip()
        m = re.search(r"교통수단\s*제공\s*여부\s*:\s*(.*)", ln)
        if m:
            d["transport"] = m.group(1).strip()

    cost_lines = fields.get("비용(상한)") or []
    d["cost_lines"] = cost_lines
    d["transport_support"] = one("강사 교통비 지원 여부")
    d["linked_subject"] = one("연계과목")
    d["requirements"] = "\n".join(fields.get("세부 요청사항") or [])

    # 요일/시간대 table
    days = []
    schedule = []
    tbl = doc.xpath('//div[contains(@class,"boardview")]/table/tbody/tr/th[contains(.,"요일")]/following-sibling::td//table')
    if tbl:
        tb = tbl[0]
        hdr = [_txt(x) for x in tb.xpath("./thead/tr/th")]
        col_days = [DAY_NUM.get(h.strip()[:1], 0) for h in hdr[1:]]
        for tr in tb.xpath("./tbody/tr"):
            t = tr.xpath("./th")
            tds = tr.xpath("./td")
            tname = _txt(t[0]) if t else ""
            dl = []
            for j, td in enumerate(tds):
                if j < len(col_days) and _txt(td):
                    dl.append(col_days[j])
            if dl:
                schedule.append({"t": tname, "d": dl})
                for x in dl:
                    if x not in days:
                        days.append(x)
    d["schedule"] = schedule
    d["days"] = "".join(str(x) for x in sorted(days))

    atts = []
    for a in doc.xpath('//div[contains(@class,"boardview")]//a[contains(@href,"fileDownLoad")]'):
        href = a.get("href") or ""
        m = re.search(r"file_no=([0-9A-Fa-f]+)", href)
        if not m:
            continue
        url = BASE + href if href.startswith("/") else href
        atts.append({"name": _txt(a), "file_no": m.group(1), "url": url})
    d["attachments"] = atts
    d["url"] = DETAIL_PAGE + "?prgrm_pbanc_mng_no=" + nid
    return d


def fetch_detail(nid, session=None):
    s = session or make_session()
    r = s.get(DETAIL_PAGE, params={"prgrm_pbanc_mng_no": nid},
              headers={"Referer": LIST_PAGE}, timeout=(5, 14))
    r.raise_for_status()
    if r.status_code != 200:
        raise RuntimeError("detail status %s" % r.status_code)
    return parse_detail(r.text, nid)

class UnsupportedFormat(Exception):
    pass


def _decode_text_bytes(b):
    for enc in ("utf-8-sig", "utf-8", "cp949", "euc-kr", "utf-16"):
        try:
            t = b.decode(enc)
            if t.count("\ufffd") < len(t) * 0.01:
                return t
        except Exception:
            continue
    return b.decode("utf-8", errors="replace")


def extract_hwpx(path):
    z = zipfile.ZipFile(path)
    names = sorted(n for n in z.namelist() if re.match(r"Contents/section\d+\.xml$", n))
    if not names:
        names = sorted(n for n in z.namelist() if n.startswith("Contents/section") and n.endswith(".xml"))
    out = []
    for n in names:
        root = ET.fromstring(z.read(n))
        for p in root.iter():
            tag = p.tag if isinstance(p.tag, str) else ""
            if tag.endswith("}p") or tag == "p":
                s = "".join((t.text or "") for t in p.iter()
                            if isinstance(t.tag, str) and (t.tag.endswith("}t") or t.tag == "t")).strip()
                if s:
                    out.append(s)
    text = "\n".join(out)
    if not text.strip():
        raise ValueError("empty hwpx")
    return text, None


def _rhwp_extract(path):
    exe = shutil.which("rhwp")
    if not exe:
        raise RuntimeError("rhwp 없음")
    proc = subprocess.run([exe, "export-text", path, "--json"],
                          capture_output=True, timeout=30)
    if proc.returncode != 0:
        raise RuntimeError("rhwp 실패 (%s)" % proc.returncode)
    j = json.loads(proc.stdout.decode("utf-8", errors="replace"))
    pages = j.get("pages") or []
    text = "\n".join(p.get("text", "") for p in pages)
    return text, int(j.get("pageCount") or len(pages) or 0)


def extract_hwp(path):
    try:
        text, pages = _rhwp_extract(path)
        if text.strip():
            return text, pages
    except Exception as e:
        last = e
    else:
        last = RuntimeError("빈 문서")
    # fallback: HWP 5.0 preview text (PrvText, UTF-16LE) from the OLE container
    try:
        t = hwp_prvtext(path)
        if t.strip():
            return t, None
    except Exception:
        pass
    raise RuntimeError("hwp 내용을 읽지 못했어요 (%s)" % last)


def hwp_prvtext(path):
    """Minimal OLE/CFB reader to pull the PrvText stream (preview text, UTF-16LE)."""
    data = open(path, "rb").read()
    if data[:8] != b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1":
        raise ValueError("not ole")
    sector_size = 1 << int.from_bytes(data[30:32], "little")
    mini_size = 1 << int.from_bytes(data[32:34], "little")
    dir_start = int.from_bytes(data[48:52], "little")
    mini_cutoff = int.from_bytes(data[56:60], "little")
    fat_count = int.from_bytes(data[44:48], "little")
    difat = [int.from_bytes(data[76 + 4 * i:80 + 4 * i], "little") for i in range(109)]
    difat = [x for x in difat if x < 0xFFFFFFFE]
    fat = []
    for fs in difat[:fat_count]:
        off = (fs + 1) * sector_size
        chunk = data[off:off + sector_size]
        fat.extend(int.from_bytes(chunk[i:i + 4], "little") for i in range(0, len(chunk), 4))

    def read_chain(start, size=None):
        out = bytearray()
        sec = start
        n = 0
        while sec < 0xFFFFFFFE and n < 100000:
            off = (sec + 1) * sector_size
            out.extend(data[off:off + sector_size])
            if sec >= len(fat):
                break
            sec = fat[sec]
            n += 1
        if size is not None:
            out = out[:size]
        return bytes(out)

    dir_bytes = read_chain(dir_start)
    entries = []
    for i in range(0, len(dir_bytes), 128):
        e = dir_bytes[i:i + 128]
        if len(e) < 128:
            break
        name_len = int.from_bytes(e[64:66], "little")
        if name_len < 2:
            continue
        name = e[:name_len - 2].decode("utf-16-le", errors="ignore")
        start = int.from_bytes(e[116:120], "little")
        size = int.from_bytes(e[120:128], "little")
        entries.append((name, start, size))

    root = next((e for e in entries if e[0] == "Root Entry"), None)
    if not root:
        raise ValueError("no root")
    mini_stream = read_chain(root[1], root[2])
    minifat = []
    mf_start = int.from_bytes(data[60:64], "little")
    mf_bytes = read_chain(mf_start)
    minifat = [int.from_bytes(mf_bytes[i:i + 4], "little") for i in range(0, len(mf_bytes), 4)]

    def read_mini(start, size):
        out = bytearray()
        sec = start
        n = 0
        while sec < 0xFFFFFFFE and n < 100000:
            off = sec * mini_size
            out.extend(mini_stream[off:off + mini_size])
            if sec >= len(minifat):
                break
            sec = minifat[sec]
            n += 1
        return bytes(out[:size])

    for name, start, size in entries:
        if name == "PrvText":
            if size < mini_cutoff:
                raw = read_mini(start, size)
            else:
                raw = read_chain(start, size)
            return raw.decode("utf-16-le", errors="ignore").replace("\x00", "")
    raise ValueError("no PrvText")


def extract_pdf(path):
    try:
        import pymupdf
        doc = pymupdf.open(path)
        try:
            text = "\n".join(pg.get_text() for pg in doc)
            pages = doc.page_count
        finally:
            doc.close()
        return text, pages
    except Exception:
        import pypdf
        r = pypdf.PdfReader(path)
        text = "\n".join((p.extract_text() or "") for p in r.pages)
        return text, len(r.pages)


def extract_docx(path):
    try:
        import docx
        doc = docx.Document(path)
        parts = [p.text.strip() for p in doc.paragraphs if p.text.strip()]
        for t in doc.tables:
            for row in t.rows:
                cells = []
                for c in row.cells:
                    v = re.sub(r"\s+", " ", c.text).strip()
                    if not cells or cells[-1] != v:
                        cells.append(v)
                if any(cells):
                    parts.append(" | ".join(cells))
        return "\n".join(parts), None
    except Exception:
        z = zipfile.ZipFile(path)
        root = ET.fromstring(z.read("word/document.xml"))
        out = []
        for p in root.iter():
            tag = p.tag if isinstance(p.tag, str) else ""
            if tag.endswith("}p"):
                s = "".join((t.text or "") for t in p.iter() if isinstance(t.tag, str) and t.tag.endswith("}t")).strip()
                if s:
                    out.append(s)
        return "\n".join(out), None


def extract_document(path, ext):
    ext = (ext or "").lower().lstrip(".")
    if ext == "hwpx":
        try:
            return extract_hwpx(path)
        except Exception:
            return _rhwp_extract(path)
    if ext == "hwp":
        return extract_hwp(path)
    if ext == "pdf":
        return extract_pdf(path)
    if ext == "txt":
        return _decode_text_bytes(open(path, "rb").read()), None
    if ext == "docx":
        return extract_docx(path)
    if ext in ("xlsx", "pptx"):
        return _extract_zip_office(path, ext), None
    raise UnsupportedFormat(ext)


def _extract_zip_office(path, ext):
    z = zipfile.ZipFile(path)
    out = []
    if ext == "pptx":
        names = sorted(n for n in z.namelist() if re.match(r"ppt/slides/slide\d+\.xml$", n))
        for n in names:
            root = ET.fromstring(z.read(n))
            for t in root.iter():
                if isinstance(t.tag, str) and t.tag.endswith("}t") and (t.text or "").strip():
                    out.append(t.text.strip())
    else:
        try:
            import openpyxl
            wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
            for ws in wb.worksheets:
                out.append("[%s]" % ws.title)
                for row in ws.iter_rows(values_only=True):
                    cells = [str(c) for c in row if c is not None]
                    if cells:
                        out.append(" | ".join(cells))
            wb.close()
        except Exception:
            root = ET.fromstring(z.read("xl/sharedStrings.xml"))
            for t in root.iter():
                if isinstance(t.tag, str) and t.tag.endswith("}t") and t.text:
                    out.append(t.text)
    return "\n".join(out)

DATE_RES = [
    ("a", re.compile(r"(?P<y>20\d{2})\s*년\s*(?P<m>\d{1,2})\s*월\s*(?P<d>\d{1,2})\s*일\s*(?:\((?P<wd>[월화수목금토일])\))?")),
    ("b", re.compile(r"(?P<y>20\d{2})\s*\.+\s*(?P<m>\d{1,2})\s*\.+\s*(?P<d>\d{1,2})\s*(?:\.+\s*)?(?:\((?P<wd>[월화수목금토일])\))?")),
    ("c", re.compile(r"(?P<y>20\d{2})-(?P<m>\d{1,2})-(?P<d>\d{1,2})(?:\s*\((?P<wd>[월화수목금토일])\))?")),
    ("d", re.compile(r"(?<![\d년.])(?P<m>\d{1,2})\s*월\s*(?P<d>\d{1,2})\s*일\s*(?:\((?P<wd>[월화수목금토일])\))?")),
    ("e", re.compile(r"(?<![\d.])(?P<m>\d{1,2})\s*\.+\s*(?P<d>\d{1,2})\s*(?:\.+\s*)?(?:\((?P<wd>[월화수목금토일])\))?")),
    ("f", re.compile(r"(?<![\d/])(?P<m>\d{1,2})\s*/\s*(?P<d>\d{1,2})(?![\d/])(?!\s*(?:학년|회|부|쪽|시간|분|명|개))")),
]
TIME_RANGE = re.compile(r"(?P<ampm>오전|오후)?\s*(?P<h1>\d{1,2})\s*(?::|시)\s*(?P<m1>\d{2}|반)?\s*[~～]\s*(?P<ampm2>오전|오후)?\s*(?P<h2>\d{1,2})\s*(?::|시)\s*(?P<m2>\d{2}|반)?")
TIME_ONE = re.compile(r"(?P<ampm>오전|오후)?\s*(?P<h>\d{1,2})\s*(?::|시)\s*(?P<mi>\d{2}|반)?")

FIELD_TIER_RX = {
    "rec": [
        [r"서류\s*접수\s*(?:기간|일시|일정)?", r"온라인\s*접수"],
        [r"접수\s*(?:기간|일시|일정)", r"지원서\s*접수", r"신청\s*접수", r"서류\s*제출"],
        [r"접수(?=[\s:：]*(?:20\d{2}|\d{1,2}\s*[.월/]))"],
    ],
    "doc_result": [
        [r"1차\s*(?:서류)?\s*(?:심사|전형|평가|선정|합격자?)?\s*(?:결과\s*)?(?:발표|통보|통지)",
         r"서류\s*(?:심사|전형|평가)\s*(?:합격자?\s*)?(?:결과\s*)?(?:발표|통보|통지)",
         r"서류\s*합격자?\s*(?:발표|통보|통지)",
         r"(?:2차|면접)\s*(?:심사\s*)?대상자\s*(?:선정|발표|통보|통지)"],
        [r"1차\s*서류\s*(?:심사|평가|전형)",
         r"1차\s*(?:심사|평가)\s*(?:일시|일정|평가)?",
         r"서류\s*심사(?:\s*\(1차\s*평가\)|\s*일시|\s*일정)?",
         r"1차\s*(?:서류)?\s*합격",
         r"서류\s*(?:심사|전형)\s*결과"],
    ],
    "interview": [
        [r"면접\s*(?:심사|일시|일정|시간|평가)", r"2차\s*(?:프로그램\s*)?운영\s*능력\s*(?:평가|심사)", r"운영\s*능력\s*(?:평가|심사)"],
        [r"면접"],
    ],
    "result": [
        [r"(?:최종\s*)?합격자?\s*(?:발표|통보|통지)", r"최종\s*합격자?\s*(?:에\s*한[해여])?\s*(?:개별\s*)?(?:통보|통지|발표)", r"최종\s*선정자?\s*(?:발표|통보|통지)?", r"최종\s*합격"],
        [r"합격자?\s*(?:발표|통보|통지)", r"선정\s*결과", r"심사\s*결과\s*발표", r"선정\s*(?:및\s*)?발표"],
        [r"발표", r"통보", r"통지"],
    ],
}
NEG_WORDS = {
    "rec": ["방법", "장소", "완료", "문의", "제외", "없음", "안내", "불가", "가능시간", "접수처", "인정"],
    "doc_result": ["방법", "기준", "문의", "없음", "제외", "생략", "최종"],
    "interview": ["대상", "방법", "불참", "포기", "기준", "문의", "없음", "취소", "제한", "제외"],
    "result": ["포기", "취소", "불참", "문의", "결격", "방법", "기준", "제외", "없음", "서류심사", "서류 심사"],
}


def norm_text(text):
    t = (text or "").replace("\xa0", " ").replace("\u200b", "")
    t = t.replace("～", "~")
    t = re.sub(r"[ \t]+", " ", t)
    t = re.sub(r"\n\s*\n+", "\n", t)
    return t


def _infer_year(m, d):
    today = datetime.date.today()
    best = None
    for y in (today.year - 1, today.year, today.year + 1):
        try:
            dt = datetime.date(y, m, d)
        except Exception:
            continue
        diff = abs((dt - today).days)
        if best is None or diff < best[0]:
            best = (diff, y)
    return best[1] if best else today.year


def _find_dates(s):
    out = []
    used = []
    for _k, rx in DATE_RES:
        for m in rx.finditer(s):
            sp = m.span()
            if any(not (sp[1] <= a or sp[0] >= b) for a, b in used):
                continue
            g = m.groupdict()
            mm, dd = int(g["m"]), int(g["d"])
            if not (1 <= mm <= 12 and 1 <= dd <= 31):
                continue
            used.append(sp)
            yy = int(g["y"]) if g.get("y") else _infer_year(mm, dd)
            if g.get("y"):
                # guard against year typos in source documents (e.g. 2025년 1월 8일)
                try:
                    dt = datetime.date(yy, mm, dd)
                    today = datetime.date.today()
                    if (today - dt).days > 200 or (dt - today).days > 500:
                        yy = _infer_year(mm, dd)
                except Exception:
                    pass
            out.append({"s": sp[0], "e": sp[1], "y": yy, "m": mm, "d": dd})
    out.sort(key=lambda x: x["s"])
    return out


def _conv(h, mi, ampm=None):
    h = int(h)
    if mi in (None, "반"):
        mi = "00" if mi is None else "30"
    if ampm == "오후" and h < 12:
        h += 12
    if not (0 <= h <= 24):
        return None
    return "%02d:%s" % (h, mi)


def _time_at(s, pos, limit=14):
    seg = s[pos:pos + limit]
    m = TIME_RANGE.search(seg)
    if m and m.start() <= 3:
        a = _conv(m.group("h1"), m.group("m1"), m.group("ampm"))
        b = _conv(m.group("h2"), m.group("m2"), m.group("ampm2"))
        if a and b:
            return a + "~" + b, pos + m.end()
    m = TIME_ONE.search(seg)
    if m and m.start() <= 3:
        a = _conv(m.group("h"), m.group("mi"), m.group("ampm"))
        if a:
            return a, pos + m.end()
    return None, pos


def _period_at(t, pos, maxlen=150):
    win = t[pos:pos + maxlen]
    ds = _find_dates(win)
    if not ds:
        return None, None
    d1 = ds[0]
    out = "%d.%d.%d" % (d1["y"], d1["m"], d1["d"])
    t1, t1e = _time_at(win, d1["e"])
    if t1:
        out += " " + t1
    range_done = False
    g0 = t1e if t1 else d1["e"]
    if len(ds) > 1:
        d2 = ds[1]
        gap = win[g0:d2["s"]]
        gs = gap.strip()
        if d2["s"] - g0 <= 14 and (gs in ("~", "-", "부터", "∼") or (len(gs) <= 4 and "~" in gs)):
            y2 = d2["y"]
            # second date of a range: usually same year unless it wraps around
            if (d1["m"] - d2["m"]) >= 6:
                y2 = d1["y"] + 1
            elif d2["y"] != d1["y"] and d2["y"] != _infer_year(d2["m"], d2["d"]):
                y2 = d1["y"] if d2["m"] >= d1["m"] - 6 else d1["y"] + 1
            s2 = ("%d.%d.%d" % (y2, d2["m"], d2["d"])) if y2 != d1["y"] else ("%d.%d" % (d2["m"], d2["d"]))
            out += " ~ " + s2
            t2, _ = _time_at(win, d2["e"])
            if t2:
                out += " " + t2
            range_done = True
    if not range_done:
        # day-only continuation, e.g. "12월 23일(수)~28일(월)10시까지"
        mm = re.match(r"\s*[~∼\-]\s*(\d{1,2})\s*일", win[g0:g0 + 18])
        if mm:
            dd2 = int(mm.group(1))
            if 1 <= dd2 <= 31:
                out += " ~ %d.%d" % (d1["m"], dd2)
                t2, _ = _time_at(win, g0 + mm.end())
                if t2:
                    out += " " + t2
    return out, d1["s"]


def _label_ctx(t, pos, width=22):
    return t[max(0, pos - width):pos]


def _field_candidates(t, field):
    out = []
    for ti, tier in enumerate(FIELD_TIER_RX[field]):
        for rx in tier:
            for m in re.finditer(rx, t):
                lab = m.group(0)
                left = _label_ctx(t, m.start(), 22)
                if field == "rec" and re.search(r"(미응시|완료|없음)\s*$", left):
                    continue
                if field == "rec" and "제출" in lab and re.search(r"(추가|증빙|계약|안내)\s*$", left[-6:]):
                    continue
                # before-direction (prose style): "…2027년 1월 8일(금), 최종 합격자에 한해 개별통보"
                if field == "result" and ti == 0:
                    ls = t.rfind("\n", 0, m.start()) + 1
                    pre_start = max(ls, m.start() - 40)
                    pre = t[pre_start:m.start()]
                    pds = _find_dates(pre)
                    if pds:
                        dd = pds[-1]
                        gap = pre[dd["e"]:]
                        gc = re.sub(r"(?:오전|오후)?\s*\d{1,2}\s*(?::\d{2}|시)\s*(?:\d{1,2}\s*분)?\s*(?:이후|이전|부터|까지|경)?", "", gap).strip()
                        if len(gap) <= 16 and len(gc) <= 3 and not re.search(r"[가-힣]", gc):
                            pp = "%d.%d.%d" % (dd["y"], dd["m"], dd["d"])
                            tt, _ = _time_at(pre, dd["e"])
                            if tt:
                                pp += " " + tt
                            bsc = 20 - 6 - len(gc) * 0.3
                            if "최종" in lab:
                                bsc += 5
                            if "최종" in left[-8:]:
                                bsc += 3
                            out.append((round(bsc, 1), pp, 0))
                p, dist = _period_at(t, m.end(), 150)
                if not p:
                    continue
                seg = t[m.end():m.end() + min(150, dist)]
                sc = 20 - ti * 10 - dist * 0.25
                if field == "rec":
                    if "서류" in lab:
                        sc += 3
                    if "기간" in lab:
                        sc += 4
                if field == "interview" and re.search(r"(심사|일시|일정|시간|평가)", lab):
                    sc += 3
                if field == "result" and ("최종" in lab or "최종" in left[-8:]):
                    sc += 5
                if field == "result" and re.search(r"(서류\s*심사|1차|2차\s*심사\s*대상)", left[-14:] + lab):
                    sc -= 10
                if field == "doc_result" and re.search(r"(최종|2차\s*합격)", left[-14:] + lab):
                    sc -= 10
                for w in NEG_WORDS[field]:
                    if w.replace(" ", "") in re.sub(r"\s+", "", seg[:70]):
                        sc -= 5
                        break
                if re.search(r"재\s*공고", seg):
                    sc -= 14
                out.append((round(sc, 1), p, dist))
    out.sort(key=lambda x: -x[0])
    return out


def extract_schedule_fields(text):
    """Return dict rec/interview/result (strings or None) from attachment text."""
    t = norm_text(text)
    res = {}
    for field in ("rec", "doc_result", "interview", "result"):
        c = _field_candidates(t, field)
        res[field] = c[0][1] if c and c[0][0] > -8 else None
    return res


DAY_PAIR_RX = re.compile(r"(?<![가-힣])([월화수목금토일])\s*[,/및·]\s*([월화수목금토일])\s*(?:[,/·]\s*([월화수목금토일]))?")
DAY_RANGE_RX = re.compile(r"([월화수목금토일])\s*[~\-]\s*([월화수목금토일])(?:\s*[~\-]\s*([월화수목금토일]))?")


def days_from_text(text, subject_name=""):
    """Heuristic: find class-day pattern near the subject/program keyword in attachment text."""
    t = norm_text(text)
    if not t:
        return None
    order = "월화수목금토일"
    pats = []

    def add_days(chars):
        nums = sorted({DAY_NUM.get(c, 0) for c in chars if DAY_NUM.get(c)})
        if nums:
            pats.append("".join(str(x) for x in nums))

    for m in DAY_PAIR_RX.finditer(t):
        add_days([m.group(1), m.group(2), m.group(3)])
    for m in DAY_RANGE_RX.finditer(t):
        a = order.find(m.group(1))
        b = order.find(m.group(2))
        if a >= 0 and b >= a:
            add_days(list(order[a:b + 1]))
    if not pats:
        return None
    if subject_name:
        key = re.sub(r"\s+", "", subject_name)
        for m in re.finditer(re.escape(key), t):
            win = t[m.end():m.end() + 40]
            ds = []
            for mm in DAY_PAIR_RX.finditer(win):
                ds.append([mm.group(1), mm.group(2), mm.group(3)])
            if ds:
                nums = sorted({DAY_NUM.get(c, 0) for c in ds[0] if c and DAY_NUM.get(c)})
                return "".join(str(x) for x in nums)
    return pats[0]

AFTER_EXTRA_KW = {
    "음악": ["국악", "관현악", "오케스트라", "대금", "소금", "아쟁", "해금", "피리", "거문고", "타악", "관악"],
    "미술": ["창의예술", "예술"],
}


def make_after_session():
    """after.gen.go.kr 세션. 이 사이트 TLS는 DH 키가 작아 OpenSSL 보안수준을 낮춰야 한다."""
    s = requests.Session()
    s.headers.update({
        "User-Agent": UA,
        "Accept-Language": "ko-KR,ko;q=0.9,en;q=0.8",
        "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
    })
    try:
        import ssl
        ctx = ssl.create_default_context()
        ctx.set_ciphers("DEFAULT:@SECLEVEL=1")

        class _LowSecAdapter(HTTPAdapter):
            def init_poolmanager(self, *a, **kw):
                kw["ssl_context"] = ctx
                return super().init_poolmanager(*a, **kw)

        s.mount("https://", _LowSecAdapter())
    except Exception:
        pass
    return s


def _after_html_text(frag):
    x = re.sub(r"<br\s*/?>", " ", frag or "")
    x = re.sub(r"<[^>]+>", " ", x)
    x = (x.replace("&nbsp;", " ").replace("&amp;", "&").replace("&lt;", "<").replace("&gt;", ">")
          .replace("&#039;", "'").replace("&quot;", '"'))
    return re.sub(r"\s+", " ", x).strip()


_AFTER_VIEW_RE = re.compile(r"type=view&(?:amp;)?num=(\d+)")
_AFTER_DATE_RE = re.compile(r"(\d{2})\.(\d{1,2})\.(\d{1,2})")


def parse_after_list(page_html):
    """Return rows [num, no, full_title, school, reg_date(YYYY-MM-DD), views]."""
    titles = {}
    mi = page_html.find("docListMobile")
    if mi >= 0:
        for m in re.finditer(r"type=view&(?:amp;)?num=(\d+)[^>]*>(.*?)</a>", page_html[mi:mi + 60000], re.S):
            titles[m.group(1)] = _after_html_text(m.group(2))
    rows = []
    for m in re.finditer(r"<tr[^>]*>(.*?)</tr>", page_html, re.S):
        block = m.group(1)
        nm = _AFTER_VIEW_RE.search(block)
        if not nm:
            continue
        num = nm.group(1)
        cells = re.findall(r"<td[^>]*>(.*?)</td>", block, re.S)
        if len(cells) < 6:
            continue
        c = [_after_html_text(x) for x in cells]
        dm = _AFTER_DATE_RE.search(c[5])
        if not dm:
            continue
        reg = "20%s-%02d-%02d" % (dm.group(1), int(dm.group(2)), int(dm.group(3)))
        rows.append([num, c[0], titles.get(num) or c[1], c[2], reg, c[4]])
    return rows


def fetch_after_rows():
    """Fetch the after board list from page 1 down to the first notice older than AFTER_SINCE.
    Time-bounded so one backend request (10 s limit) can refresh both sources."""
    s = make_after_session()
    rows = []
    seen = set()
    t_start = time.monotonic()
    for page in range(1, 13):
        if page > 1 and (time.monotonic() - t_start) > 4.0:
            break
        url = AFTER_BASE + "/index.php?cate=%s&currentPage=%d" % (AFTER_CATE, page)
        r = s.get(url, timeout=(5, 14))
        r.raise_for_status()
        prows = parse_after_list(r.text)
        if not prows:
            break
        stop = False
        for pr in prows:
            if pr[4] >= AFTER_SINCE:
                if pr[0] not in seen:
                    seen.add(pr[0])
                    rows.append(["a" + pr[0], pr[0], pr[2], pr[3], pr[4], pr[5]])
            else:
                stop = True
                break
        if stop:
            break
        time.sleep(0.12)
    if not rows:
        raise RuntimeError("after_list returned 0 rows (site error or maintenance)")
    return rows

def after_detail_url(num):
    return (AFTER_BASE + "/index.php?cate=%s&currentPage=1&productSeq=0&menu=0&sub=0&sh=&shc=&mode=&type=view&num=%s"
            % (AFTER_CATE, num))


def parse_after_detail(html_text, num):
    from lxml import html as LH
    doc = LH.fromstring(html_text)
    nid = "a" + str(num)

    def first_text(xp):
        els = doc.xpath(xp)
        if not els:
            return ""
        return re.sub(r"\s+", " ", els[0].text_content().replace("\xa0", " ")).strip()

    d = {"id": nid, "num": str(num)}
    d["title"] = first_text('//div[contains(@class,"readHeader")]//div[@class="title"]')
    d["school"] = first_text('//div[contains(@class,"readHeader")]//div[contains(@class,"author")]')
    date_txt = first_text('//div[contains(@class,"dateAndCount")]/div[contains(@class,"date")]')
    dm = re.search(r"(20\d{2})\.\s*(\d{1,2})\.\s*(\d{1,2})", date_txt)
    d["reg_date"] = ("%s-%02d-%02d" % (dm.group(1), int(dm.group(2)), int(dm.group(3)))) if dm else ""
    body = ""
    body_els = doc.xpath('//div[contains(@class,"contentBody")]')
    if body_els:
        body = body_els[0].text_content().replace("\xa0", " ")
        body = re.sub(r"[ \t]+", " ", body)
        body = re.sub(r"\n\s*\n+", "\n", body)
    d["body"] = body.strip()
    atts = []
    for a in doc.xpath('//div[contains(@class,"fileAttatch")]//a'):
        href = a.get("href") or ""
        if not href:
            continue
        name = re.sub(r"\s+", " ", a.text_content().replace("\xa0", " ")).strip()
        if not name:
            q = re.search(r"[?&]name=([^&]+)", href)
            if q:
                name = unquote(q.group(1).replace("+", " "))
        name = name or ("attachment_%d" % len(atts))
        atts.append({"name": name, "key": "%s:%d" % (num, len(atts)), "href": href})
    d["atts"] = atts
    d["url"] = after_detail_url(num)
    return d


def fetch_after_detail(num, session=None):
    s = session or make_after_session()
    r = s.get(after_detail_url(num), timeout=(5, 14))
    r.raise_for_status()
    return parse_after_detail(r.text, num)

def _after_download_href(s, href, view_url):
    url = AFTER_BASE + href if href.startswith("/") else href
    r = s.get(url, headers={"Referer": view_url}, timeout=(5, 25))
    r.raise_for_status()
    data = r.content or b""
    if not data:
        return None
    if "attachment" not in (r.headers.get("Content-Disposition", "") or "").lower():
        return None   # 게시판이 돌려주는 안내(alert) 페이지
    return data

def _after_subject_rules():
    out = []
    for subj, kws in SUBJECT_RULES:
        out.append((subj, list(kws) + AFTER_EXTRA_KW.get(subj, [])))
    return out


_AFTER_BAD_TOKEN = re.compile(r"(예시|발차기|민간참여|위탁업체|남/?여|성\s*명)")
_AFTER_ROOM_TOKEN = re.compile(r"(과학교실|놀이교실|체육교실|영어교실)$")


def _after_token_subject(tok):
    t = re.sub(r"\s+", "", tok or "")
    if not t or len(t) > 22:
        return None
    if _AFTER_BAD_TOKEN.search(tok):
        return None
    if re.search(r"(실|교실|관)$", t) and not _AFTER_ROOM_TOKEN.search(t):
        return None
    tl = t.lower()
    for subj, kws in _after_subject_rules():
        for k in kws:
            kk = k.replace(" ", "").lower()
            if kk and kk in tl:
                return subj
    return None


def _after_subjects_from_text(text):
    out = []
    for tok in re.split(r"[\n\r,，、/·•:;()\[\]<>“”\"'~∼]+", text or ""):
        tok = tok.strip()
        s = _after_token_subject(tok)
        if s and s not in out:
            out.append(s)
    return out


_AFTER_SEC_RE = re.compile(r"(?:^|\n)\s*2\s*\.\s*(계약|공고|모집|추진|심사|지원|채용|일정|근무|제출|평가|응시)")
_AFTER_HDR_RE = re.compile(r"(모집\s*분야|모집\s*부서|채용\s*분야|선정\s*분야|모집분야|채용분야)")


def _after_att_window(text):
    """'모집 분야' 구간만 잘라 부서/과목 이름을 찾는다(자격요건·서식의 잡음 방지)."""
    text = text or ""
    m = _AFTER_HDR_RE.search(text)
    if not m:
        return text[:2500]
    start = max(0, m.start() - 1500)
    m2 = _AFTER_SEC_RE.search(text, m.end())
    end = m2.start() if m2 else min(len(text), m.end() + 2500)
    if end - m.end() > 3500:
        end = m.end() + 3500
    return text[start:end]


def after_subjects(title, body, att_texts):
    subs = []
    for txt in [body or ""] + [_after_att_window(x) for x in (att_texts or [])] + [title or ""]:
        for s in _after_subjects_from_text(txt):
            if s not in subs:
                subs.append(s)
    idxs = sorted({SUBJECTS.index(s) for s in subs})
    if not idxs:
        idxs = [SUBJECTS.index("기타")]
    return idxs


DAY_ORDER = "월화수목금토일"


def after_days_from_text(text):
    """수업 요일: 부서 표에 나온 요일을 모두 모은다(여러 부서 공고이므로)."""
    t = norm_text(text or "")
    if not t:
        return None
    nums = set()

    def add(chars):
        for c in chars:
            if c and c in DAY_NUM:
                nums.add(DAY_NUM[c])

    for m in DAY_PAIR_RX.finditer(t):
        ctx = t[m.end():m.end() + 12]
        if "제외" in ctx or "공휴일" in ctx:
            continue
        add([m.group(1), m.group(2), m.group(3)])
    for m in DAY_RANGE_RX.finditer(t):
        ctx = t[m.end():m.end() + 12]
        if "제외" in ctx or "공휴일" in ctx:
            continue
        a = DAY_ORDER.find(m.group(1))
        b = DAY_ORDER.find(m.group(2))
        if 0 <= a <= b:
            nums.update(range(a + 1, b + 2))
    lines = t.split("\n")
    for i, ln in enumerate(lines):
        s = re.sub(r"\s+", "", ln)
        if 2 <= len(s) <= 5 and all(ch in DAY_ORDER for ch in s):
            add(list(s))
        elif len(s) == 1 and s in DAY_ORDER:
            nxt = "".join(lines[i + 1:i + 3])
            if re.search(r"(A반|1부|방과후|오케스트라|~\d|\d{1,2}:\d{2}|시)", nxt):
                nums.add(DAY_NUM[s])
    for m in re.finditer(r"([월화수목금토일])요일", t):
        ctx = t[m.end():m.end() + 12]
        if "제외" in ctx or "공휴일" in ctx:
            continue
        nums.add(DAY_NUM[m.group(1)])
    return "".join(str(x) for x in sorted(nums)) or None


def _strip_date_days(s):
    """Date notations like '2026.12.21.(월)' or '3월' must not count as class days."""
    sp = r"[ \t]*"
    s = re.sub(r"\d{1,4}" + sp + r"[./\-]" + sp + r"\d{1,2}" + sp + r"[./\-]" + sp + r"\d{1,2}" + sp + r"\.?" + sp
               + r"(?:\(\s*[월화수목금토일]\s*\))?", " ", s)
    s = re.sub(r"\d{1,4}" + sp + r"년" + sp + r"\d{1,2}" + sp + r"월" + sp + r"\d{1,2}" + sp + r"일" + sp
               + r"(?:\(\s*[월화수목금토일]\s*\))?", " ", s)
    s = re.sub(r"\d{1,2}" + sp + r"월" + sp + r"\d{1,2}" + sp + r"일" + sp
               + r"(?:\(\s*[월화수목금토일]\s*\))?", " ", s)
    s = re.sub(r"\d{1,2}" + sp + r"\." + sp + r"\d{1,2}" + sp + r"\.?" + sp
               + r"(?:\(\s*[월화수목금토일]\s*\))?", " ", s)
    s = re.sub(r"\d{1,2}" + sp + r"월", " ", s)
    return s


def _days_in_fragment(seg):
    """수업 요일 문자(월, 화목, 월·수, 월~금 등)를 숫자 문자열로 뽑는다."""
    s = _strip_date_days(seg or "")
    nums = set()
    # ranges: 월~금, 월-금, 월=금
    s = re.sub(r"(?<![가-힣0-9])([월화수목금토일])\s*=\s*([월화수목금토일])(?![가-힣0-9])", r"\1~\2", s)
    for m in re.finditer(r"(?<![가-힣0-9])([월화수목금토일])\s*[~\-–∼]\s*([월화수목금토일])(?![가-힣0-9])", s):
        a = DAY_ORDER.find(m.group(1))
        b = DAY_ORDER.find(m.group(2))
        if 0 <= a <= b:
            nums.update(range(a + 1, b + 2))
    s = re.sub(r"(?<![가-힣0-9])([월화수목금토일])\s*[~\-–∼]\s*([월화수목금토일])(?![가-힣0-9])", " ", s)
    # compact runs: 화목, 월수금
    for m in re.finditer(r"(?<![가-힣0-9])([월화수목금토일]{2,7})(?![가-힣0-9])", s):
        for c in m.group(1):
            if c in DAY_NUM:
                nums.add(DAY_NUM[c])
    s = re.sub(r"(?<![가-힣0-9])[월화수목금토일]{2,7}(?![가-힣0-9])", " ", s)
    # separated runs: 월, 수 / 월·수 / 월/수 / 월.목
    for m in re.finditer(r"(?<![가-힣0-9])([월화수목금토일])((?:\s*[,/·ㆍ및.]\s*[월화수목금토일])+)(?![가-힣0-9])", s):
        for c in m.group(0):
            if c in DAY_NUM:
                nums.add(DAY_NUM[c])
    s = re.sub(r"(?<![가-힣0-9])([월화수목금토일])((?:\s*[,/·ㆍ및.]\s*[월화수목금토일])+)(?![가-힣0-9])", " ", s)
    # '월요일' style
    for m in re.finditer(r"(?<![가-힣0-9])([월화수목금토일])요일", s):
        nums.add(DAY_NUM[m.group(1)])
    s = re.sub(r"(?<![가-힣0-9])([월화수목금토일])요일", " ", s)
    # single day tokens with context (alone on a line, or next to a time/교시)
    for m in re.finditer(r"(?<![가-힣0-9])([월화수목금토일])(?![가-힣0-9])", s):
        c = m.group(1)
        ls = s.rfind("\n", 0, m.start()) + 1
        le = s.find("\n", m.end())
        if le < 0:
            le = len(s)
        line = s[ls:le].strip()
        after = s[m.end():m.end() + 14]
        before = s[max(0, m.start() - 5):m.start()]
        ok = False
        if line in (c, "(" + c + ")", c + "요일", "(" + c + ")요일"):
            ok = True
        elif re.match(r"^\s*[)]?\s*(?:요일|[(]?\s*\d{1,2}\s*(?:[:시]|[-~–]\s*\d{1,2}\s*교시|[-~–]\s*\d{1,2}|[시교]))", after):
            ok = True
        elif re.match(r"^\s*\)", after) and re.search(r"회\s*\($", before):
            ok = True
        if ok:
            nums.add(DAY_NUM[c])
    return "".join(str(x) for x in sorted(nums))


_SUBJ_DAYS_BOUNDARY_RE = re.compile(
    r"^(?:\d+\s*[.)]\s*)?(?:계약\s*조건|계약\s*해지|추진\s*일정|제출\s*서류|평가\s*및|기타\s*사항|"
    r"지원\s*조건|모집\s*분야|채용\s*분야|선정\s*분야|운영\s*조건|근무\s*조건)(?:\s|$)")
_SUBJ_DAYS_DNUM_RE = re.compile(r"^\d{1,2}$")
_SUBJ_DAYS_STOP_WORDS = ("학기중", "방학중", "학기", "방학", "돌봄", "맞춤형", "방과후", "비고", "모집인원")


def _subj_days_row_start(lines, k):
    """번호 줄(1, 2, ...) 다음에 프로그램명 같은 짧은 말이 오면 새 행으로 본다."""
    if k >= len(lines):
        return False
    a = lines[k].strip()
    if not _SUBJ_DAYS_DNUM_RE.match(a):
        return False
    if k + 1 >= len(lines):
        return False
    b = lines[k + 1].strip()
    if not b or len(b) > 26:
        return False
    if _SUBJ_DAYS_DNUM_RE.match(b):
        return False
    if re.match(r"^\(?[월화수목금토일]\)?$", b):
        return False
    if re.match(r"^\d{1,2}:\d{2}", b):
        return False
    if re.match(r"^[\d,.]+", b):
        return False
    bb = re.sub(r"[\s()/,·ㆍ~\-및]", "", b)
    if bb and all(ch in "월화수목금토일" for ch in bb):
        return False
    if re.match(r"^\(?[월화수목금토일]\)?(?:요일|\s|[,/·ㆍ.\-~]|\(|$|\d)", b):
        return False
    if re.match(r"^\d{1,2}\s*(?:부|반|회|명|시|분|초|개|원|%|,)", b):
        return False
    if re.match(r"^(?:오전|오후|매주|주\s*\d)", b):
        return False
    if re.sub(r"\s+", "", b) in _SUBJ_DAYS_STOP_WORDS:
        return False
    if not re.search(r"[가-힣]", b):
        return False
    return True


def subj_days_from_text(text, max_lines=18):
    """통합 공고 첨부의 부서/과목 줄 근처에서 과목별 수업 요일을 뽑는다.

    반환: {str(subjIdx): dayDigits} (예: {"0": "1", "9": "24"}).
    같은 과목 인덱스가 여러 부서(예: 토탈공예 A/B)로 나오면 요일을 합친다.
    접수일 괄호 표기(2026.12.21.(월) 등)는 날짜로 지워서 오인하지 않는다.
    """
    t = norm_text(text or "")
    if not t:
        return {}
    lines = t.split("\n")
    # 뒤쪽 지원서 서식(성명 한글/한자 같은 칸)이 과목 단어로 잡히지 않게 잘라낸다
    for _i, _ln in enumerate(lines):
        if _i < 4:
            continue
        _r = _ln.strip()
        if not _r:
            continue
        if (re.match(r"^\s*(?:[<〈\[]\s*)?(?:서식\s*\d|붙임\s*\d)", _r)
                and ("제안서" in _r or "서식" in _r or "인적" in _r or _r[:1] in "<〈[")):
            lines = lines[:_i]
            break
        if re.match(r"^\s*\d*\.?\s*인적\s*사항", _r):
            lines = lines[:_i]
            break
    row_sub = {}
    for i, ln in enumerate(lines):
        raw = ln.strip()
        if not raw or len(raw) > 40:
            continue
        if len(re.sub(r"\s+", "", raw)) > 22:
            continue
        if re.search(r"[:~]|\d{2,}|[.,]", raw):
            continue
        s = _after_token_subject(raw)
        if s is not None and s in SUBJECTS:
            row_sub[i] = SUBJECTS.index(s)
    out = {}
    for i in sorted(row_sub):
        sidx = row_sub[i]
        buf = [lines[i]]
        j = i + 1
        cnt = 0
        while j < len(lines) and cnt < max_lines:
            if j in row_sub:
                break
            raw = lines[j].strip()
            if raw and _SUBJ_DAYS_BOUNDARY_RE.match(raw):
                break
            if _subj_days_row_start(lines, j):
                break
            if raw.startswith("※"):
                break
            buf.append(lines[j])
            j += 1
            cnt += 1
        d = _days_in_fragment("\n".join(buf))
        if d:
            k = str(sidx)
            if k in out:
                out[k] = "".join(str(x) for x in sorted({int(c) for c in out[k]} | {int(c) for c in d}))
            else:
                out[k] = d
    return out


def _kst_today():
    return datetime.datetime.now(datetime.timezone(datetime.timedelta(hours=9))).date()


def _after_period(rec):
    ds = _find_dates(rec or "")
    if not ds:
        return "", ""
    try:
        d1 = datetime.date(ds[0]["y"], ds[0]["m"], ds[0]["d"])
    except Exception:
        return "", ""
    d2 = d1
    if len(ds) >= 2:
        try:
            d2 = datetime.date(ds[1]["y"], ds[1]["m"], ds[1]["d"])
        except Exception:
            d2 = d1
    if d2 < d1:
        d2 = d1
    return d1.isoformat(), d2.isoformat()


def after_status(start, end, today=None):
    today = today or _kst_today()
    if not start:
        return 0
    try:
        s = datetime.date.fromisoformat(start)
        e = datetime.date.fromisoformat(end) if end else s
    except Exception:
        return 0
    if today < s:
        return 1
    if today > e:
        return 2
    return 0

# ==========================================================================
# 학교 정보(광주) · 미공고학교 비교
# ==========================================================================

def get_school_index(hist):
    """광주 학교 색인 {학교명: [구, 동, 학생수, 학교급, 1학년반수, 2학년반수, 학교급코드]}."""
    return (hist.get("school_info") or {}).get("schools") or {}


def resolve_school_name(name, idx):
    """Match a notice school name (full name, or short name like '풍암초' / '동성여중')
    to a key of the school index. Returns None when it is not a known Gwangju school."""
    if not name:
        return None
    s = name.strip()
    if s in idx:
        return s
    cands = []
    if s.endswith("초"):
        cands += [s + "등학교", "광주" + s + "등학교"]
    elif s.endswith("중"):
        cands += [s + "학교", "광주" + s + "학교", s[:-1] + "자중학교", "광주" + s[:-1] + "자중학교"]
    elif s.endswith("고"):
        cands += [s + "등학교", "광주" + s + "등학교", s[:-1] + "자고등학교", "광주" + s[:-1] + "자고등학교"]
    cands += ["광주" + s, s]
    for c in cands:
        if c in idx:
            return c
    return None


def build_school_map(hub_rows, after_st, hist):
    """Gwangju school metadata for the school names that appear in the notices.
    {name_in_notice: [gu, dong, students, full_name_or_None, grade1_classes, grade2_classes]}
    (students/grades are None when unknown; full_name is the official school name when
    the notice used a short name like '풍암초', otherwise None.
    Jeonnam notices (hub region != 0, 전남 교육청 tab) are not included.)"""
    idx = get_school_index(hist)
    out = {}
    if not idx:
        return out
    names = []
    for r in hub_rows or []:
        try:
            if len(r) > 4 and r[4] == 0:      # 늘봄허브 광주 공고만
                names.append(r[2])
        except Exception:
            continue
    for r in (after_st or {}).get("rows", []):
        if len(r) > 3:
            names.append(r[3])
    for nm in names:
        if not nm or nm in out:
            continue
        full = resolve_school_name(nm, idx)
        if not full:
            continue
        v = idx.get(full) or []
        gu = v[0] if len(v) > 0 else ""
        dong = v[1] if len(v) > 1 else ""
        students = v[2] if len(v) > 2 else None
        g1 = v[4] if len(v) > 4 else None
        g2 = v[5] if len(v) > 5 else None
        out[nm] = [gu, dong, students, (full if full != nm else None), g1, g2]
    return out

YOY_LEVELS = [["02", "초등"]]
YOY_KIND_BY_NAME = {"초등학교": "02", "중학교": "03", "고등학교": "04", "특수학교": "05"}


def _school_kind_code(v):
    if len(v) > 6 and v[6]:
        return str(v[6])
    return YOY_KIND_BY_NAME.get(v[3] if len(v) > 3 else "", "")


def build_yoy_payload(rows, updated_at, after_rows, after_updated_at, cache, hist):
    """광주 초등학교의 올해 공고와 작년(26·25학년도) 공고를 비교한다.

    schools[i] = [name, gu, dong, students, g1, g2, kind_code,
                  cur_notice_count, [[subj_idx, count], ...] (올해),
                  [subj_idx, ...] (예상 부서),
                  [[subj_idx, count], ...] (26학년도 공고 부서 = 작년),
                  last_notice_count (26학년도),
                  [[subj_idx, days], ...] (예상 부서별 수업 요일, days는 '135' 같은 숫자열 또는 ''),
                  old_notice_count (25학년도 공고 수; 공고 안 뜬 학교만)]
    """
    import collections as _collections
    idx = get_school_index(hist)
    last = hist.get("yoy_last_year") or {}
    last_schools = last.get("schools") or {}
    old = hist.get("yoy_2025") or {}
    old_schools = old.get("schools") or {}
    st = {"rows": rows, "updated_at": updated_at}
    ast = {"rows": after_rows, "updated_at": after_updated_at}

    cur = {}
    for row in st.get("rows", []):
        try:
            if len(row) > 11 and row[4] == 0:
                full = resolve_school_name(row[2], idx)
                if not full:
                    continue
                ent = cur.setdefault(full, {"n": 0, "c": _collections.Counter()})
                ent["n"] += 1
                ent["c"][int(row[11])] += 1
        except Exception:
            continue
    attf = {}
    for nid, ent in (cache.get("after") or {}).items():
        f = (ent or {}).get("f")
        if isinstance(f, dict):
            attf[nid] = f
    for row in ast.get("rows", []):
        try:
            full = resolve_school_name(row[3], idx)
            if not full:
                continue
            af = attf.get(row[0]) or {}
            subs = af.get("subjects") or [classify_subject(row[2])]
            ent = cur.setdefault(full, {"n": 0, "c": _collections.Counter()})
            ent["n"] += 1
            for si in subs:
                ent["c"][int(si)] += 1
        except Exception:
            continue

    schools = []
    for name, v in idx.items():
        v = v or []
        code = _school_kind_code(v)
        if code != "02":          # 광주 초등학교만 (중·고·특수·기타·늘봄센터 제외)
            continue
        gu = v[0] if len(v) > 0 else ""
        dong = v[1] if len(v) > 1 else ""
        students = v[2] if len(v) > 2 else None
        g1 = v[4] if len(v) > 4 else None
        g2 = v[5] if len(v) > 5 else None
        ce = cur.get(name) or {}
        cc = ce.get("c") or {}
        cur_total = int(ce.get("n") or 0)
        cur_pairs = [[si, cnt] for si, cnt in sorted(cc.items(), key=lambda kv: (-kv[1], kv[0]))]
        ls = last_schools.get(name) or {}
        lc = {}
        for k, x in (ls.get("c") or {}).items():
            try:
                lc[int(k)] = int(x)
            except Exception:
                continue
        os_ = old_schools.get(name) or {}
        oc = {}
        for k, x in (os_.get("c") or {}).items():
            try:
                oc[int(k)] = int(x)
            except Exception:
                continue
        if cur_total == 0:
            # 공고 안 뜬 학교: 25학년도 공고 부서 중 26학년도에는 없던 부서 = 올해 뜰 예상 부서
            exp = sorted(si for si in oc if si not in lc)
            odd = os_.get("dd") or {}
            exp_details = [[si, odd.get(str(si), "")] for si in exp]
        else:
            # 공고 뜬 학교: 기존처럼 26학년도에 있었는데 올해 아직 안 뜬 부서
            exp = sorted(si for si in lc if si not in cc)
            dd = ls.get("dd") or {}
            exp_details = [[si, dd.get(str(si), "")] for si in exp]
        last_pairs = [[si, lc[si]] for si in sorted(lc, key=lambda s: (-lc[s], s))]
        schools.append([name, gu, dong, students, g1, g2, code, cur_total, cur_pairs, exp,
                        last_pairs, int(ls.get("n") or 0), exp_details,
                        int(os_.get("n") or 0) if cur_total == 0 else 0])
    return {
        "ok": True,
        "subjects": SUBJECTS,
        "levels": YOY_LEVELS,
        "school_count": len(schools),
        "updated_at": updated_at or "",
        "after_updated_at": after_updated_at or "",
        "last_year": {
            "range": last.get("range") or ["2025-12-01", "2026-02-28"],
            "school_year": last.get("school_year") or 2026,
            "updated": last.get("updated") or "",
            "notice_count": int(last.get("notice_count") or 0),
            "hub_count": int(last.get("hub_count") or 0),
            "after_count": int(last.get("after_count") or 0),
            "school_count": int(last.get("school_count") or 0),
            "days_updated": last.get("days_updated") or "",
            "days_stats": last.get("days_stats") or {},
        },
        "yoy_2025": {
            "range": old.get("range") or ["2024-12-01", "2025-02-28"],
            "school_year": old.get("school_year") or 2025,
            "updated": old.get("updated") or "",
            "notice_count": int(old.get("notice_count") or 0),
            "hub_count": int(old.get("hub_count") or 0),
            "after_count": int(old.get("after_count") or 0),
            "school_count": int(old.get("school_count") or 0),
        },
        "schools": schools,
    }


# ==========================================================================
# 첨부파일 → 일정 4종 추출 (서버 캐시 대신 브라우저 없이 메모리/임시파일 사용)
# ==========================================================================

def fetch_attachment_bytes(session, att):
    """늘봄허브 첨부파일 원본 바이트."""
    r = session.get(FILE_DL, params={"file_no": att["file_no"]},
                    headers={"Referer": DETAIL_PAGE}, timeout=(5, 25))
    r.raise_for_status()
    if r.status_code != 200 or not r.content:
        raise RuntimeError("download failed %s" % r.status_code)
    return r.content


def extract_from_bytes(name, data):
    """파일 이름(확장자 판별)과 바이트 → (text, pages)."""
    ext = name.rsplit(".", 1)[-1].lower() if "." in name else ""
    fd, path = tempfile.mkstemp(suffix="." + (ext or "bin"), dir=tmp_dir())
    try:
        with os.fdopen(fd, "wb") as f:
            f.write(data)
        return extract_document(path, ext)
    finally:
        try:
            os.remove(path)
        except OSError:
            pass


def fetch_attachment_text(att, session):
    """첨부 하나를 받아 텍스트를 뽑는다. (app.ensure_file_text와 같은 결과 모양)"""
    name = att.get("name") or att.get("file_no") or "attachment"
    ext = name.rsplit(".", 1)[-1].lower() if "." in name else ""
    try:
        data = fetch_attachment_bytes(session, att)
        text, pages = extract_from_bytes(name, data)
        return {"name": name, "ext": ext, "text": text or "", "pages": pages, "ok": 1, "error": ""}
    except UnsupportedFormat as e:
        err = ".%s 형식은 내용을 미리 볼 수 없어요. 파일을 내려받아 확인해 주세요." % (str(e) or ext)
        return {"name": name, "ext": ext, "text": "", "pages": None, "ok": 0, "error": err}
    except Exception:
        err = "첨부파일을 불러오지 못했어요. 잠시 후 다시 시도해 주세요."
        return {"name": name, "ext": ext, "text": "", "pages": None, "ok": 0, "error": err}


def process_hub_attachments(title, detail, session):
    """이 공고의 첨부파일을 받아 일정 4종(접수·서류발표·면접·최종발표)과 요일을 뽑는다."""
    atts = detail.get("attachments") or []
    rec = interview = result = None
    days = None
    texts = []
    err = ""
    for a in atts[:2]:
        fr = fetch_attachment_text(a, session)
        if fr.get("ok") and fr.get("text"):
            texts.append(fr["text"])
        elif fr.get("error"):
            err = fr["error"]
    if texts:
        combined = "\n".join(texts)
        f = extract_schedule_fields(combined)
        rec, doc_result, interview, result = f.get("rec"), f.get("doc_result"), f.get("interview"), f.get("result")
        subj = SUBJECTS[classify_subject(title, detail.get("category", ""))]
        days = days_from_text(combined, subj)
    else:
        doc_result = None
    return {"v": HEUR_VERSION, "rec": rec or "", "doc_result": doc_result or "",
            "interview": interview or "", "result": result or "",
            "days": days or "", "n_files": len(atts), "error": err}


def after_fetch_file(detail, idx, session):
    """신나는 방과후 공고의 idx번째 첨부 바이트 → (data, name, ext, key)."""
    atts = detail.get("atts") or []
    if idx < 0 or idx >= len(atts):
        raise IndexError("no attachment")
    a = atts[idx]
    name = a.get("name") or ("attachment_%d" % idx)
    ext = name.rsplit(".", 1)[-1].lower() if "." in name else ""
    key = a.get("key") or ("%s:%d" % (detail.get("num", ""), idx))
    num = str(detail.get("num"))
    view_url = after_detail_url(num)
    data = None
    if a.get("href"):
        try:
            data = _after_download_href(session, a["href"], view_url)
        except Exception:
            data = None
    if not data:
        rv = session.get(view_url, timeout=(5, 14))
        rv.raise_for_status()
        fresh = parse_after_detail(rv.text, num)
        fats = fresh.get("atts") or []
        if idx >= len(fats):
            raise RuntimeError("attachment missing")
        data = _after_download_href(session, fats[idx].get("href") or "", view_url)
        if not data:
            raise RuntimeError("download blocked")
    return data, name, ext, key


def fetch_after_attachment_text(detail, idx, session):
    a = (detail.get("atts") or [])[idx]
    name = a.get("name") or ("attachment_%d" % idx)
    ext = name.rsplit(".", 1)[-1].lower() if "." in name else ""
    try:
        data, name, ext, key = after_fetch_file(detail, idx, session)
        text, pages = extract_from_bytes(name, data)
        return {"name": name, "ext": ext, "text": text or "", "pages": pages, "ok": 1, "error": ""}
    except UnsupportedFormat as e:
        err = ".%s 형식은 내용을 미리 볼 수 없어요. 파일을 내려받아 확인해 주세요." % (str(e) or ext)
        return {"name": name, "ext": ext, "text": "", "pages": None, "ok": 0, "error": err}
    except Exception:
        err = "첨부파일을 불러오지 못했어요. 잠시 후 다시 시도해 주세요."
        return {"name": name, "ext": ext, "text": "", "pages": None, "ok": 0, "error": err}


def process_after_notice(detail, session):
    texts = []
    err = ""
    for i in range(min(2, len(detail.get("atts") or []))):
        fr = fetch_after_attachment_text(detail, i, session)
        if fr and fr.get("ok") and fr.get("text"):
            texts.append(fr["text"])
        elif fr and fr.get("error"):
            err = fr["error"]
    body = detail.get("body") or ""
    combined = (body + "\n" + "\n".join(texts)).strip()
    f = extract_schedule_fields(combined) if combined else {}
    rec = f.get("rec") or ""
    doc_result = f.get("doc_result") or ""
    interview = f.get("interview") or ""
    result = f.get("result") or ""
    subjects = after_subjects(detail.get("title") or "", body, texts)
    days = after_days_from_text(combined) or ""
    subj_days = subj_days_from_text(combined)
    return {"v": AFTER_HEUR_VERSION, "subjects": subjects, "rec": rec, "doc_result": doc_result,
            "interview": interview, "result": result, "days": days, "subj_days": subj_days,
            "n_files": len(detail.get("atts") or []), "error": err}


# ==========================================================================
# 상태 파일 (scripts/state/)
# ==========================================================================

def load_json(path, default=None):
    try:
        with open(path, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return default


def save_json(path, obj, pretty=False):
    os.makedirs(os.path.dirname(path), exist_ok=True)
    if pretty:
        s = json.dumps(obj, ensure_ascii=False, indent=1)
    else:
        s = json.dumps(obj, ensure_ascii=False, separators=(",", ":"))
    tmp = path + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        f.write(s)
        f.write("\n")
    os.replace(tmp, path)
    return s


def kst_iso(ts=None):
    d = datetime.datetime.fromtimestamp(ts if ts is not None else time.time(), KST)
    return d.isoformat(timespec="seconds")


def hub_entry_needs_work(ent):
    """캐시 항목이 없거나, 추출 규칙 버전이 바뀌었거나, 일시적 오류 뒤 30분이 지났으면."""
    if not isinstance(ent, dict):
        return True
    f = ent.get("f")
    if not isinstance(f, dict):
        return True
    if f.get("v") != HEUR_VERSION:
        return True
    if not isinstance(ent.get("atts"), list):
        return True
    if f.get("error") and not (f.get("rec") or f.get("interview") or f.get("result")):
        if (time.time() - float(ent.get("ts") or 0)) > 1800:
            return True
    return False


def refresh_hub_entry(row, ent, session):
    """공고 하나의 상세(요일·첨부 목록)와 첨부 추출 결과를 새로 만들어 캐시 항목으로 돌려준다."""
    nid, title = row[0], row[1]
    detail = None
    atts = None
    days = ""
    cat = ""
    if isinstance(ent, dict) and isinstance(ent.get("atts"), list):
        atts = [{"name": a[0], "file_no": a[1]} for a in ent["atts"] if len(a) >= 2 and a[1]]
        days = ent.get("days") or ""
        cat = ent.get("cat") or ""
    if not (isinstance(ent, dict) and isinstance(ent.get("atts"), list)):
        # 첨부 목록이 아직 없다 → 상세 페이지를 받아야 한다
        try:
            detail = fetch_detail(nid, session=session)
        except Exception:
            detail = None
        if detail is None:
            return {"days": days, "atts": [], "cat": cat,
                    "f": {"v": HEUR_VERSION, "rec": "", "doc_result": "", "interview": "",
                          "result": "", "days": "", "n_files": 0, "error": "load failed"},
                    "ts": time.time()}
        days = detail.get("days") or ""
        cat = detail.get("category") or ""
        atts = [{"name": a.get("name") or "", "file_no": a.get("file_no") or ""}
                for a in (detail.get("attachments") or []) if a.get("file_no")]
        f = process_hub_attachments(title, detail, session)
        return {"days": days, "atts": [[a["name"], a["file_no"]] for a in atts], "cat": cat,
                "f": f, "ts": time.time()}
    # 상세 캐시는 있고 추출만 다시 한다 (규칙 버전 변경·오류 재시도)
    detail = {"attachments": atts, "category": cat, "days": days}
    f = process_hub_attachments(title, detail, session)
    return {"days": days, "atts": ent.get("atts"), "cat": cat, "f": f, "ts": time.time()}


def after_entry_needs_work(ent):
    if not isinstance(ent, dict):
        return True
    f = ent.get("f")
    if not isinstance(f, dict) or f.get("v") != AFTER_HEUR_VERSION:
        return True
    if not isinstance(ent.get("d"), dict) or not ent["d"].get("id"):
        return True
    if f.get("error") and not (f.get("rec") or f.get("interview") or f.get("result")):
        if (time.time() - float(ent.get("ts") or 0)) > 1800:
            return True
    return False


def refresh_after_entry(row, ent, session):
    num = row[1]
    d = (ent or {}).get("d") if isinstance(ent, dict) else None
    if not isinstance(d, dict) or not d.get("id"):
        try:
            d = fetch_after_detail(num, session=session)
        except Exception:
            d = None
    if d is None:
        f = {"v": AFTER_HEUR_VERSION, "subjects": [SUBJECTS.index("기타")], "rec": "", "doc_result": "",
             "interview": "", "result": "", "days": "", "n_files": 0, "error": "load failed"}
        return {"d": (ent or {}).get("d") or {}, "f": f, "ts": time.time()}
    f = process_after_notice(d, session)
    return {"d": d, "f": f, "ts": time.time()}


def rows_from_prev(prev):
    """사이트 수집에 실패했을 때 직전 data/notices.json의 목록 행을 되살린다."""
    out = []
    for n in (prev or {}).get("notices") or []:
        if isinstance(n, list) and len(n) >= 12:
            out.append([n[0], n[1], n[2], n[3], n[4], n[5], n[6], n[7], n[8], n[9], n[10], n[11]])
    return out


def after_rows_from_prev(prev):
    out = []
    for n in (prev or {}).get("after_notices") or []:
        if isinstance(n, list) and len(n) >= 19:
            out.append([n[0], str(n[0])[1:], n[1], n[2], n[18] or "", ""])
    return out


# ==========================================================================
# 산출물 만들기
# ==========================================================================

_UUID1_EPOCH_DIFF = 122192928000000000


def _hub_reg_date(nid):
    try:
        u = uuid.UUID(nid)
        if u.version == 1:
            ts = (u.time - _UUID1_EPOCH_DIFF) / 1e7
            return datetime.datetime.fromtimestamp(ts, KST).strftime("%Y-%m-%d")
    except Exception:
        pass
    return ""


def build_hub_notices(rows, cache):
    out = []
    for row in rows:
        nid = row[0]
        ent = (cache.get("hub") or {}).get(nid) or {}
        d = ent.get("d") if isinstance(ent.get("d"), dict) else {}
        af = ent.get("f") if isinstance(ent.get("f"), dict) else {}
        dd = ent.get("days") or ""
        days = dd if dd else (af.get("days") or None)
        if not dd and not af:
            days = None
        if af:
            rec = af.get("rec") or ""
            doc_result = af.get("doc_result") or ""
            interview = af.get("interview") or ""
            result = af.get("result") or ""
        else:
            rec = doc_result = interview = result = None
        cat = " ".join(x for x in (d.get("category") or "", d.get("linked_subject") or "") if x) if d else ""
        req = (d.get("requirements") or "") if d else ""
        subj = classify_subject(row[1], cat, req) if d else row[11]
        title = _enrich_title(row[1], req) if d else row[1]
        # 0..11 목록 행 · 12 요일 · 13 접수 · 14 면접 · 15 최종발표 · 16(첨부 없음: 원문 링크로 대체) · 17 서류발표 · 18 등록일
        out.append([row[0], title, row[2], row[3], row[4], row[5], row[6], row[7], row[8],
                    row[9], row[10], subj, days, rec, interview, result, [], doc_result, _hub_reg_date(row[0])])
    return out


def build_after_notices(after_rows, cache, today):
    out = []
    default_sub = SUBJECTS.index("기타")
    for row in after_rows:
        nid = row[0]
        ent = (cache.get("after") or {}).get(nid) or {}
        d = ent.get("d") if isinstance(ent.get("d"), dict) else {}
        af = ent.get("f") if isinstance(ent.get("f"), dict) else {}
        title = d.get("title") or row[2]
        school = d.get("school") or row[3]
        reg = row[4] or d.get("reg_date") or ""
        rec = af.get("rec") or ""
        start, end = _after_period(rec)
        status = after_status(start, end, today)
        subs = af.get("subjects") or [default_sub]
        primary = subs[0] if subs else default_sub
        # 16(첨부 없음) · 17 과목들 · 18 등록일 · 19 서류발표 · 20 과목별 요일
        out.append([nid, title, school, "", 0, status, start, end, "", 0, 0, primary,
                    af.get("days") or "", rec, af.get("interview") or "", af.get("result") or "",
                    [], subs, reg, af.get("doc_result") or "", af.get("subj_days") or {}])
    return out


def build_jne_notices(hist):
    items = []
    for d in hist.get("jne_notices") or []:
        if isinstance(d, dict) and d.get("id"):
            items.append((d.get("reg_date") or "", d.get("id") or "", d))
    items.sort(key=lambda x: (x[0], x[1]), reverse=True)
    notices = []
    for _rd, nid, d in items:
        state_idx = after_status(d.get("rec_start") or "", d.get("rec_end") or "")
        reg = d.get("region") or ""
        reg_idx = JNE_REGIONS.index(reg) if reg in JNE_REGIONS else -1
        subjs = d.get("subjects") or []
        # 16(첨부 없음) · 17 과목들 · 18 등록일 · 19 서류발표 · 20 과목별 요일 · 21 원문 URL
        notices.append([
            nid,
            d.get("title") or "",
            d.get("school") or "전남교육청",
            reg,
            reg_idx,
            state_idx,
            d.get("rec_start") or "",
            d.get("rec_end") or "",
            0, 0, "",
            subjs[0] if subjs else -1,
            d.get("days") or None,
            d.get("rec") or "",
            d.get("iv") or "",
            d.get("res") or "",
            [],
            subjs,
            d.get("reg_date") or "",
            d.get("doc_result") or "",
            d.get("subj_days") or {},
            d.get("url") or "",
        ])
    return notices


def build_notices_payload(rows, window, updated_ts, updated_at, cache, hist,
                          after_rows, after_updated_ts, after_updated_at, today):
    notices = build_hub_notices(rows, cache)
    after_notices = build_after_notices(after_rows, cache, today)
    payload = {
        "ok": True,
        "updated_ts": updated_ts,
        "updated_at": updated_at,
        "window": window,
        "statuses": STATUS_NAMES,
        "regions": REGION_NAMES,
        "subjects": SUBJECTS,
        "notice_count": len(notices),
        "notices": notices,
        "after_notices": after_notices,
        "after_updated_ts": after_updated_ts,
        "after_updated_at": after_updated_at,
        "after_window": [AFTER_SINCE],
        "after_total": len(after_notices),
        "jne_notices": build_jne_notices(hist),
        "jne_updated_ts": float(hist.get("jne_updated_ts") or 0),
        "jne_updated_at": hist.get("jne_updated_at") or "",
        "schools": build_school_map(rows, {"rows": after_rows}, hist),
    }
    return payload


# ==========================================================================
# 실행
# ==========================================================================

def parse_args():
    ap = argparse.ArgumentParser(description="광주·전남 늘봄 공고 정적 웹 데이터 갱신")
    ap.add_argument("--max-new", type=int, default=40,
                    help="한 번에 상세·첨부를 새로 수집할 공고 수 (기본 40)")
    ap.add_argument("--time-budget", type=int, default=420,
                    help="상세·첨부 수집에 쓸 최대 시간(초, 기본 420)")
    ap.add_argument("--offline", action="store_true",
                    help="사이트에 접속하지 않고 캐시와 직전 데이터만으로 다시 만들기")
    return ap.parse_args()


def main():
    args = parse_args()
    hist = load_json(HIST_PATH)
    if not isinstance(hist, dict):
        print("오류: %s 가 없습니다. 초기 시드 파일이 필요합니다." % HIST_PATH, file=sys.stderr)
        return 2
    cache = load_json(CACHE_PATH) or {}
    if not isinstance(cache, dict):
        cache = {}
    cache.setdefault("hub", {})
    cache.setdefault("after", {})
    prev = load_json(DATA_PATH) or {}
    today = _kst_today()
    now = time.time()
    t0 = time.monotonic()

    # 1) 늘봄허브 목록 (광주·전남, 오늘-14일 ~ 오늘+60일)
    hub_ok = False
    rows, window = None, None
    if not args.offline:
        try:
            rows, window = fetch_all_rows()
            hub_ok = bool(rows)
        except Exception as e:
            print("늘봄허브 목록 수집 실패: %s" % (repr(e)[:200],), file=sys.stderr)
    if not hub_ok:
        rows = rows_from_prev(prev)
        window = prev.get("window") or []
        if not rows:
            print("오류: 공고 목록을 가져오지 못했고 직전 데이터도 없습니다.", file=sys.stderr)
            return 1

    # 2) 신나는 방과후 목록
    after_ok = False
    after_rows = None
    if not args.offline:
        try:
            after_rows = fetch_after_rows()
            after_ok = True
        except Exception as e:
            print("신나는 방과후 목록 수집 실패: %s" % (repr(e)[:200],), file=sys.stderr)
    if not after_ok:
        after_rows = after_rows_from_prev(prev)

    # 3) 상세·첨부 추출이 필요한 공고 처리 (열린 공고 먼저, 시간/개수 예산 안에서)
    deadline = time.monotonic() + max(0, args.time_budget)
    done = 0
    if not args.offline:
        work = []
        for r in rows:
            if hub_entry_needs_work(cache["hub"].get(r[0])):
                work.append((0 if r[5] != 2 else 1, r))
        work.sort(key=lambda x: x[0])
        s = make_session()
        for _pri, r in work:
            if done >= args.max_new or time.monotonic() > deadline:
                break
            try:
                cache["hub"][r[0]] = refresh_hub_entry(r, cache["hub"].get(r[0]), s)
            except Exception as e:
                print("  허브 처리 실패 %s: %s" % (r[0], repr(e)[:140]), file=sys.stderr)
                continue
            done += 1
            time.sleep(0.05)

        sa = make_after_session()
        for r in after_rows:
            if not after_entry_needs_work(cache["after"].get(r[0])):
                continue
            if done >= args.max_new or time.monotonic() > deadline:
                break
            try:
                cache["after"][r[0]] = refresh_after_entry(r, cache["after"].get(r[0]), sa)
            except Exception as e:
                print("  방과후 처리 실패 %s: %s" % (r[0], repr(e)[:140]), file=sys.stderr)
                continue
            done += 1
            time.sleep(0.05)

    # 4) 창 밖으로 밀려난 캐시 정리
    keep_hub = {r[0] for r in rows}
    keep_after = {r[0] for r in after_rows}
    for k in list(cache["hub"].keys()):
        if k not in keep_hub:
            del cache["hub"][k]
    for k in list(cache["after"].keys()):
        if k not in keep_after:
            del cache["after"][k]

    # 5) 타임스탬프: 이번에 목록을 실제로 받았을 때만 새 시각으로
    if hub_ok:
        updated_ts, updated_at = now, kst_iso(now)
    else:
        updated_ts = float(prev.get("updated_ts") or 0)
        updated_at = prev.get("updated_at") or ""
    if after_ok:
        after_updated_ts, after_updated_at = now, kst_iso(now)
    else:
        after_updated_ts = float(prev.get("after_updated_ts") or 0)
        after_updated_at = prev.get("after_updated_at") or ""

    # 6) 산출물
    payload = build_notices_payload(rows, window, updated_ts, updated_at, cache, hist,
                                    after_rows, after_updated_ts, after_updated_at, today)
    yoy = build_yoy_payload(rows, updated_at, after_rows, after_updated_at, cache, hist)

    s_data = json.dumps(payload, ensure_ascii=False, separators=(",", ":")) + "\n"
    old_data = None
    try:
        old_data = open(DATA_PATH, encoding="utf-8").read()
    except Exception:
        pass
    data_changed = (s_data != old_data)
    if data_changed:
        save_json(DATA_PATH, payload)

    s_yoy = json.dumps(yoy, ensure_ascii=False, separators=(",", ":")) + "\n"
    old_yoy = None
    try:
        old_yoy = open(YOY_PATH, encoding="utf-8").read()
    except Exception:
        pass
    yoy_changed = (s_yoy != old_yoy)
    if yoy_changed:
        save_json(YOY_PATH, yoy)

    cache_out = {
        "_note": "update_data.py 상태 캐시 — 공고별 상세(요일·첨부 목록)와 첨부 추출 결과. 직접 고치지 않아도 된다.",
        "heur_version": HEUR_VERSION,
        "after_heur_version": AFTER_HEUR_VERSION,
        "hub": cache["hub"],
        "after": cache["after"],
    }
    save_json(CACHE_PATH, cache_out, pretty=True)

    st = {"모집중": 0, "모집예정": 0, "모집마감": 0}
    for r in rows:
        st[STATUS_NAMES[r[5]] if 0 <= r[5] < 3 else "모집마감"] += 1
    print("늘봄허브 %d건 (모집중 %d · 모집예정 %d · 모집마감 %d)%s" % (
        len(rows), st["모집중"], st["모집예정"], st["모집마감"],
        "" if hub_ok else " [직전 데이터 유지]"))
    print("신나는 방과후 %d건%s · 전남 교육청 %d건(시드)" % (
        len(after_rows), "" if after_ok else " [직전 데이터 유지]", len(payload["jne_notices"])))
    print("미공고학교 비교: 광주 초등학교 %d개교" % len(yoy["schools"]))
    pending_hub = sum(1 for r in rows if hub_entry_needs_work(cache["hub"].get(r[0])))
    pending_after = sum(1 for r in after_rows if after_entry_needs_work(cache["after"].get(r[0])))
    print("이번 실행에서 상세·첨부 처리 %d건 · %.1f초 · %s/%s 갱신%s" % (
        done, time.monotonic() - t0,
        "notices.json" if data_changed else "notices.json(변화 없음)",
        "yoy.json" if yoy_changed else "yoy.json(변화 없음)",
        "" if (hub_ok and after_ok) else (" [오프라인 모드: 직전 데이터 유지]" if args.offline else " (일부 수집 실패)")))
    if pending_hub or pending_after:
        print("다음 실행에서 이어서 처리할 공고: 늘봄허브 %d건 · 신나는 방과후 %d건" % (pending_hub, pending_after))
    if _TMP_DIR:
        shutil.rmtree(_TMP_DIR, ignore_errors=True)
    return 0


if __name__ == "__main__":
    sys.exit(main())
