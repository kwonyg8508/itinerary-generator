     import re
from datetime import date, datetime, timedelta
from zoneinfo import ZoneInfo

import streamlit as st


AIRPORTS = {
    "PRG": "프라하", "BUD": "부다페스트", "VIE": "비엔나",
    "ZAG": "자그레브", "DBV": "두브로브니크", "SPU": "스플리트",
    "WAW": "바르샤바", "KRK": "크라쿠프", "LJU": "류블랴나",
    "CDG": "파리 샤를드골", "LHR": "런던 히드로", "AMS": "암스테르담",
    "MAD": "마드리드", "BCN": "바르셀로나", "LIS": "리스본",
    "FCO": "로마 피우미치노", "MXP": "밀라노 말펜사", "VCE": "베네치아",
    "ATH": "아테네", "FRA": "프랑크푸르트", "MUC": "뮌헨",
    "ZRH": "취리히", "CPH": "코펜하겐", "HEL": "헬싱키",
    "OSL": "오슬로", "ARN": "스톡홀름", "KEF": "레이캬비크",
    "IST": "이스탄불", "DXB": "두바이",
    "NRT": "도쿄 나리타",
    "HND": "도쿄 하네다",
    "KIX": "오사카 간사이",
    "FUK": "후쿠오카",
    "CTS": "삿포로",
    "NGO": "나고야",
    "OKA": "오키나와",
    "KOJ": "가고시마",
    "KMJ": "구마모토",
    "KMI": "미야자키",
    "TAK": "다카마쓰",
    "MYJ": "마쓰야마",
    "HIJ": "히로시마",
    "SDJ": "센다이",
    "KIJ": "니가타",
    "BKK": "방콕 수완나품",
    "DMK": "방콕 돈므앙",
    "CNX": "치앙마이",
    "HKT": "푸켓",
    "HAN": "하노이",
    "SGN": "호찌민",
    "DAD": "다낭",
    "CXR": "나트랑",
    "PQC": "푸꾸옥",
    "SIN": "싱가포르",
    "KUL": "쿠알라룸푸르",
    "BKI": "코타키나발루",
    "PEN": "페낭",
    "MNL": "마닐라",
    "CEB": "세부",
    "CRK": "클락",
    "KLO": "칼리보",
    "CGK": "자카르타",
    "DPS": "발리",
    "PNH": "프놈펜",
    "SAI": "시엠립",
    "VTE": "비엔티안",
    "LPQ": "루앙프라방",
    "RGN": "양곤",
    "BWN": "반다르스리브가완",
    "USM": "코사무이",
    "KBV": "끄라비",
    "LGK": "랑카위",
}


def parse_segment(segment):
    departure = segment["departure_airport"]
    arrival = segment["arrival_airport"]
    number = re.sub(r"\s+", "", str(segment["flight_number"])).upper()
    carrier = str(segment.get("airline_code") or "").strip().upper()
    if number.isdigit() and carrier:
        number = carrier + number
    if not re.fullmatch(r"[A-Z0-9]{2}\d+[A-Z]?", number):
        raise ValueError("편명 확인 필요")
    return {
        "number": number,
        "carrier": number[:2],
        "airline": segment.get("airline") or number[:2],
        "dep_airport": departure["id"],
        "arr_airport": arrival["id"],
        "dep": datetime.strptime(departure["time"], "%Y-%m-%d %H:%M"),
        "arr": datetime.strptime(arrival["time"], "%Y-%m-%d %H:%M"),
    }


def search_single_leg(dep_code, arr_code, flight_date, diagnostics=None, *, direct_only=False):
    key = st.secrets.get("SERPAPI_API_KEY", "")
    if not key:
        raise ValueError("Streamlit Secrets에 SERPAPI_API_KEY를 설정해 주세요.")
    try:
        from serpapi import GoogleSearch
    except ImportError as error:
        raise ValueError(
            "항공 검색 라이브러리를 불러오지 못했습니다. "
            "requirements.txt에 google-search-results가 설치되도록 설정해 주세요."
        ) from error
