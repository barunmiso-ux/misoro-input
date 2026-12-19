# -*- coding: utf-8 -*-
"""지점 상태(운영·예정·종료)의 단일 원천 = 주 시트 `_기준_지점` 탭 (2026-12-14 원장 결정).

이 파일은 미소로광고분석·ok차트 통계 수집·misoro-dashboard·초진유입수집웹앱에 같은 내용으로 둔다.
지점별 시트 ID·열 위치·계정 대응표는 각 코드에 그대로 두고, '지금 집계에 넣는가'만 여기서 판단한다.

  · 탭 칸: 지점명·상태(운영/예정/종료)·시작일·종료일·비고. 날짜는 YYYY-MM 또는 YYYY-MM-DD.
  · 읽기 실패(네트워크·권한) → 마지막으로 읽은 캐시(_기준_지점_cache.json) → 그것도 없으면 FALLBACK.
    어떤 경우에도 예외를 올리지 않는다(13:30 OK차트 수집 등이 이것 때문에 멈추면 안 된다).
  · 프로세스당 한 번만 읽는다.
"""
import json
import os
import re

SHEET_ID = "1uTkikVDCUfVry6l-GX2L8yvlhRSVFdUtEwlubrhpZLk"
TAB = "_기준_지점"
HERE = os.path.dirname(os.path.abspath(__file__))
CACHE = os.path.join(HERE, "_기준_지점_cache.json")
# 시트를 못 읽고 캐시도 없을 때 쓰는 목록 (2026-12-14 탭 내용과 같음)
FALLBACK = {
    "분당": {"상태": "운영"}, "수원": {"상태": "운영"}, "대전": {"상태": "운영"}, "천안": {"상태": "운영"},
    "평택": {"상태": "운영"}, "안산": {"상태": "운영"}, "전주": {"상태": "운영"}, "인천": {"상태": "운영"},
    "안양": {"상태": "예정", "시작일": "2026-12-28"},
    "영등포": {"상태": "종료", "종료일": "2026-12"},
    "부산": {"상태": "종료", "종료일": "2026-07"},
}
_KEY_CANDIDATES = [
    os.path.join(HERE, "service_account.json"),
    r"D:\Data\클로드 코드\미소로광고분석\service_account.json",
    r"D:\Data\클로드 코드\ok차트 통계 수집\service_account.json",
    r"D:\Data\클로드 코드\misoro-dashboard\service_account.json",
]
_loaded = None
SOURCE = ""          # 'sheet' | 'cache' | 'fallback' — 로그용


def _creds():
    from google.oauth2.service_account import Credentials
    scopes = ["https://www.googleapis.com/auth/spreadsheets.readonly"]
    raw = os.environ.get("GCP_SA_KEY") or os.environ.get("GOOGLE_SA_JSON")
    if raw:
        return Credentials.from_service_account_info(json.loads(raw), scopes=scopes)
    for p in _KEY_CANDIDATES:
        if os.path.exists(p):
            return Credentials.from_service_account_file(p, scopes=scopes)
    try:
        import streamlit as st
        if "gcp_service_account" in st.secrets:
            return Credentials.from_service_account_info(dict(st.secrets["gcp_service_account"]), scopes=scopes)
    except Exception:
        pass
    raise RuntimeError("서비스계정 키 없음")


def _read_sheet():
    from googleapiclient.discovery import build
    svc = build("sheets", "v4", credentials=_creds(), cache_discovery=False).spreadsheets()
    v = svc.values().get(spreadsheetId=SHEET_ID, range=f"'{TAB}'!A1:E50").execute().get("values", [])
    if not v or v[0][:2] != ["지점명", "상태"]:
        raise RuntimeError("_기준_지점 머리줄이 예상과 다름")
    out = {}
    for r in v[1:]:
        r = (r + [""] * 5)[:5]
        if r[0].strip() and r[1].strip() in ("운영", "예정", "종료"):
            out[r[0].strip()] = {"상태": r[1].strip(), "시작일": r[2].strip(), "종료일": r[3].strip()}
    if not out:
        raise RuntimeError("_기준_지점 이 비어 있음")
    return out


def load() -> dict:
    """{지점: {'상태','시작일','종료일'}}."""
    global _loaded, SOURCE
    if _loaded is not None:
        return _loaded
    try:
        _loaded, SOURCE = _read_sheet(), "sheet"
        try:
            json.dump(_loaded, open(CACHE, "w", encoding="utf-8"), ensure_ascii=False)
        except Exception:
            pass
    except Exception:
        try:
            _loaded, SOURCE = json.load(open(CACHE, encoding="utf-8")), "cache"
        except Exception:
            _loaded, SOURCE = dict(FALLBACK), "fallback"
    return _loaded


def _ym(s):
    m = re.match(r"(\d{4})-(\d{2})", str(s or ""))
    return f"{m.group(1)}-{m.group(2)}" if m else ""


def _start_ym(s):
    """시작일 → 첫 집계 달. 15일 이후 개원이면 다음 달부터 센다(2026-12-19 원장 결정, 안양 12/28 개원 → 2027-01).
    날짜 없이 'YYYY-MM' 만 적혀 있으면 그 달."""
    m = re.match(r"(\d{4})-(\d{2})(?:-(\d{2}))?", str(s or ""))
    if not m:
        return ""
    y, mo = int(m.group(1)), int(m.group(2))
    if m.group(3) and int(m.group(3)) >= 15:
        y, mo = (y + 1, 1) if mo == 12 else (y, mo + 1)
    return f"{y:04d}-{mo:02d}"


def in_service(branch: str, ym: str) -> bool:
    """ym('YYYY-MM') 달에 그 지점을 집계·화면에 넣는가. 표에 없는 지점은 넣는다."""
    s = load().get(branch)
    if not s:
        return True
    start, end = _start_ym(s.get("시작일")), _ym(s.get("종료일"))
    if s["상태"] == "종료" and (not end or ym >= end):
        return False
    if start and ym < start:
        return False
    if s["상태"] == "예정" and not start:
        return False
    return True


def closed() -> set:
    """지금 상태가 '종료'인 지점(조회·수집에서 아예 뺀다)."""
    return {b for b, s in load().items() if s["상태"] == "종료"}


def months_since_open(branch: str, ym: str):
    """첫 집계 달(시작일 15일 이후면 다음 달)을 1로 센 개월 수. 시작일이 없으면 None."""
    start = _start_ym((load().get(branch) or {}).get("시작일"))
    if not start:
        return None
    y1, m1 = map(int, start.split("-"))
    y2, m2 = map(int, ym.split("-"))
    return (y2 - y1) * 12 + (m2 - m1) + 1


def no_target(branch: str, ym: str) -> bool:
    """개원 3개월(시작 달 포함)은 목표 없이 실적만 (2026-12-14 원장 결정)."""
    n = months_since_open(branch, ym)
    return n is not None and 1 <= n <= 3


class LazySet:
    """`b in X`, `for b in X` 로 쓰는 기존 상수(CLOSED_BRANCHES 등)를 지연 로딩으로 바꿀 때 쓴다."""

    def __init__(self, fn):
        self._fn = fn

    def _v(self):
        return self._fn()

    def __contains__(self, x):
        return x in self._v()

    def __iter__(self):
        return iter(self._v())

    def __len__(self):
        return len(self._v())

    def __repr__(self):
        return repr(self._v())
