from copy import copy
from datetime import datetime, timedelta
from io import BytesIO
from pathlib import Path
import re

from openpyxl import load_workbook
from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.cell.text import InlineFont
from openpyxl.worksheet.pagebreak import Break


TEMPLATE = Path(__file__).with_name("itinerary-template.xlsx")
BODY_ROW_HEIGHT = 25
WEEKDAYS = ("월요일", "화요일", "수요일", "목요일", "금요일", "토요일", "일요일")


def _set_text(cell, value):
    cell.value = value
    if cell.data_type == "f":
        cell.data_type = "s"


def _write_schedule(cell, value):
    parts = re.split(r"\*\*(.+?)\*\*", str(value or ""))
    if len(parts) == 1:
        _set_text(cell, value or None)
        return
    font = InlineFont(rFont=cell.font.name, sz=cell.font.sz, b=True)
    cell.value = CellRichText([
        TextBlock(font, part) if index % 2 else part
        for index, part in enumerate(parts) if part
    ])


def _display_transport(row):
    transport = str(row.get("transport") or "").strip()
    time = row.get("time") or ""
    schedule = str(row.get("schedule") or "")
    # Confirmed flight events must retain the selected local clock time.
    if row.get("flight_event") in ("dep", "arr"):
        return (transport or None) if row["flight_event"] == "dep" else None, str(time).strip()
    if transport == "전용버스":
        return transport, "전일"

    # A row that also describes boarding the next service may carry its name.
    arrival = re.search(r"도착|하선|하차|착륙|입항", schedule)
    departure = re.search(r"출발|출항|이륙|향발|탑승|승선", schedule)
    if arrival and not departure:
        return None, time
    return transport or None, time


def _order_departure_day(rows):
    first_departure = next((i for i, row in enumerate(rows) if row.get("flight_event") == "dep"), None)
    if first_departure is None:
        return rows
    meetings = []
    remaining = []
    for row in rows:
        schedule = str(row.get("schedule") or "")
        if not row.get("flight_event") and re.search(r"인천|ICN", schedule) and re.search(r"미팅|집결|출국 수속|출국수속", schedule):
            meetings.append({**row, "time": ""})
        else:
            remaining.append(row)
    index = next(i for i, row in enumerate(remaining) if row.get("flight_event") == "dep")
    return remaining[:index] + meetings + remaining[index:]


HOTEL_CHECK_IN = re.compile(
    r"호텔(?:에)?\s*(?:체크\s*인|투숙)(?:\s*(?:및|후|하고)\s*휴식)?"
)
DEFAULT_HOTEL = "HOTEL : ANY 4* HOTEL CLASS"
TURKEY_CITIES = ("튀르키예", "터키", "이스탄불", "카파도키아", "파묵칼레", "안탈리아", "앙카라", "이즈미르", "쿠샤다시", "차나칼레", "콘야", "부르사")
ONBOARD_STAY = re.compile(r"기내|선상|크루즈|페리|훼리|DFDS|실[자야]라인", re.IGNORECASE)


def _hotel_rows(rows, hotel):
    activities = []
    check_in = None
    for row in rows:
        schedule = str(row.get("schedule") or "")
        match = HOTEL_CHECK_IN.search(schedule)
        if not match:
            activities.append(row)
            continue

        before = re.sub(r"[,·/ ]*(?:하여|해서|한\s*후|후|및)\s*$", "", schedule[:match.start()]).strip()
        after = schedule[match.end():].strip(" ,·/;")
        if before or after:
            activities.append({**row, "schedule": " ".join(part for part in (before, after) if part)})
            check_in = {"schedule": "호텔 투숙 및 휴식"}
        else:
            check_in = {**row, "schedule": "호텔 투숙 및 휴식"}

    if check_in is not None:
        activities.append(check_in)
    elif hotel and not ONBOARD_STAY.search(hotel):
        activities.append({"schedule": "호텔 투숙 및 휴식"})
    return activities


def _order_return_day(rows):
    arrival = next((row for row in rows if row.get("flight_event") == "arr" and row.get("city") == "인천"), None)
    if arrival is None:
        return rows
    return [arrival] + [row for row in rows if row is not arrival]


def _place_transfer_cities(rows):
    """A destination belongs to the first activity after a ground transfer."""
    pending = ""
    for row in rows:
        schedule = str(row.get("schedule") or "")
        if row.get("flight_event"):
            pending = ""
            continue
        match = re.match(r"^\s*(.+?)(?:으로|로)\s*이동(?:\s|$|\()", schedule)
        if match and not schedule.lstrip().startswith(("▶", "※")):
            target = match.group(1).strip()
            city = str(row.get("city") or "").strip()
            if target not in ("공항", "호텔", "시내", "식당", "역", "항구", "선착장", "터미널"):
                pending = target
            elif city and city != pending:
                pending = city
            row["city"] = ""
            continue
        if pending and schedule.strip():
            row["city"] = pending
            pending = ""
    return rows


def render_itinerary(days, start_date, title):
    if not days:
        raise ValueError("출력할 일정이 없습니다.")
    workbook = load_workbook(TEMPLATE, rich_text=True, keep_links=False)
    # The itinerary template uses static cells; legacy names can still point outside it.
    workbook.defined_names.clear()
    sheet = workbook.active
    sheet.defined_names.clear()
    row_styles = {
        number: tuple(copy(cell._style) for cell in sheet[number][:7])
        for number in (4, 5, 6, 7, 8, 10, 13, 22, 23, 55, 72, 75, 76)
    }
    header = [cell.value for cell in sheet[4][:7]]
    notice = sheet["A76"].value
    date_format = sheet["A6"].number_format
    sheet.unmerge_cells("A76:G76")
    sheet.delete_rows(5, 73)
    for number in list(sheet.row_dimensions):
        if number >= 5:
            del sheet.row_dimensions[number]
    sheet.row_breaks.brk.clear()
    _set_text(sheet["A2"], title)

    def style_row(number, source, height=BODY_ROW_HEIGHT):
        sheet.row_dimensions[number].height = height
        for col, style in enumerate(row_styles[source], 1):
            sheet.cell(number, col)._style = copy(style)

    current = 5
    used_height = 0
    previous_city = ""
    previous_stay_city = ""
    for index, item in enumerate(days):
        day = item["day"]
        rows = _order_departure_day(item["rows"]) if day == 1 else item["rows"]
        meals = item.get("meals") or []
        hotel = str(item.get("hotel") or "").strip()
        rows = [dict(row) for row in rows]
        if rows and previous_stay_city and re.search(r"호텔\s*조식|조식\s*후", str(rows[0].get("schedule") or "")) and not rows[0].get("flight_event"):
            rows[0]["city"] = previous_stay_city
        stay_city = str(item.get("hotel_city") or "").strip() or next((str(row["city"]).strip() for row in reversed(rows) if row.get("city")), "")
        if not hotel and item is not days[-1]:
            overnight_onboard = any(
                re.search(r"기내\s*숙박|선상\s*숙박|선내\s*숙박|선상\s*투숙", str(row.get("schedule") or ""))
                for row in rows
            )
            last_schedule = str(rows[-1].get("schedule") or "") if rows else ""
            evening_sailing = (
                ONBOARD_STAY.search(last_schedule)
                and re.search(r"탑승|출항|승선", last_schedule)
                and not any(HOTEL_CHECK_IN.search(str(row.get("schedule") or "")) for row in rows)
                and any(not row.get("flight_event") and re.search(r"하선|입항|도착", str(row.get("schedule") or ""))
                        for row in days[index + 1]["rows"][:3])
            )
            if evening_sailing:
                hotel = "HOTEL : 선상숙박"
            elif not overnight_onboard:
                hotel = "HOTEL : ANY 5* HOTEL CLASS" if any(city in stay_city for city in TURKEY_CITIES) else DEFAULT_HOTEL
        if hotel and not ONBOARD_STAY.search(hotel):
            hotel = "HOTEL : ANY 5* HOTEL CLASS" if any(city in stay_city for city in TURKEY_CITIES) else DEFAULT_HOTEL
            previous_stay_city = stay_city
        else:
            previous_stay_city = ""
        previous_city = ""
        if item is days[-1]:
            rows = _order_return_day(rows)
        rows = _place_transfer_cities(_hotel_rows(rows, hotel))
        if rows and rows[-1].get("schedule") == "호텔 투숙 및 휴식" and len(rows) < 3:
            rows = rows[:-1] + [{}] * (3 - len(rows)) + rows[-1:]
        size = max(3, len(rows))
        block_height = BODY_ROW_HEIGHT * (size + bool(hotel))
        # Repeat the sample's spacer and header after approximately one page of rows.
        if used_height and used_height + block_height > 900:
            style_row(current, 55, 11.25)
            sheet.row_breaks.append(Break(id=current, max=6))
            current += 1
            style_row(current, 4, 15)
            for column, value in enumerate(header, 1):
                sheet.cell(current, column).value = value
            current += 1
            used_height = 0

        for offset in range(size):
            source = (5, 6, 7)[offset] if offset < 3 else 8
            if offset == size - 1 and not hotel and offset >= 2:
                source = 75
            row_number = current + offset
            style_row(row_number, source)
            if offset >= len(rows):
                continue
            row = rows[offset]
            schedule = row.get("schedule") or ""
            if schedule.lstrip().startswith(("▶", "※")):
                sheet.cell(row_number, 5)._style = copy(row_styles[22 if schedule.lstrip().startswith("▶") else 23][4])
            city = str(row.get("city") or "").strip()
            city_key = re.sub(r"\s+", "", city)
            if city_key and city_key != previous_city:
                _set_text(sheet.cell(row_number, 2), city)
                previous_city = city_key
            transport, time = _display_transport(row)
            duration = re.fullmatch(
                r"(?:약\s*)?(?:\d+\s*시간(?:\s*\d+\s*분)?|\d+\s*분)(?:\s*소요)?",
                str(row.get("time") or "").strip(),
            )
            if duration and not row.get("flight_event"):
                if not re.search(r"\d+\s*(?:시간|분)", schedule):
                    label = duration[0]
                    schedule = f"{schedule} ({label}{'' if label.endswith('소요') else ' 소요'})".strip()
                if transport != "전용버스":
                    time = ""
            for column in (3, 4):
                cell = sheet.cell(row_number, column)
                font = copy(cell.font)
                font.bold = bool(row.get("flight_event") or (column == 3 and re.fullmatch(r"[A-Z0-9]{2}\s*\d{1,4}[A-Z]?", str(transport or ""))) or (column == 4 and (re.fullmatch(r"[A-Z0-9]{2}\s*\d{1,4}[A-Z]?", str(transport or "")) or re.search(r"공항.*도착|항공.*(?:출발|도착)|착륙|이륙|향발", schedule)) and re.fullmatch(r"\d{1,2}:\d{2}", str(time))))
                cell.font = font
            _set_text(sheet.cell(row_number, 3), transport)
            if row.get("flight_event") and re.fullmatch(r"(?:[01]?\d|2[0-3]):[0-5]\d", str(row.get("time") or "").strip()):
                # Store confirmed flight times as visible text, independent of template number formats.
                flight_time = sheet.cell(row_number, 4)
                flight_time.number_format = "@"
                _set_text(flight_time, str(row["time"]).strip())
            elif re.fullmatch(r"(?:[01]?\d|2[0-3]):[0-5]\d", time):
                sheet.cell(row_number, 4).value = datetime.strptime(time, "%H:%M").time()
                sheet.cell(row_number, 4).number_format = "hh:mm"
            else:
                _set_text(sheet.cell(row_number, 4), time or None)
            _write_schedule(sheet.cell(row_number, 5), schedule)

        day_date = start_date + timedelta(days=day - 1)
        sheet.cell(current, 1).value = f"제{day:02d}일"
        sheet.cell(current + 1, 1).value = day_date if index == 0 else f"=A{first_date_row}+{day - days[0]['day']}"
        if index == 0:
            first_date_row = current + 1
        sheet.cell(current + 1, 1).number_format = date_format
        sheet.cell(current + 2, 1).value = f'=TEXT(A{current + 1},"[$-ko-KR]aaaa")'
        visible_meals = list(zip("조중석", meals))
        visible_meals = [(label, value) for label, value in visible_meals if value and value != "-"]
        for offset, (label, value) in enumerate(visible_meals):
            sheet.cell(current + offset, 6).value = label
            _set_text(sheet.cell(current + offset, 7), value)
        current += size
        if hotel:
            style_row(current, 72 if "기내" in hotel else 10)
            _set_text(sheet.cell(current, 5), hotel)
            current += 1
        used_height += block_height

    style_row(current, 76, 15)
    sheet.cell(current, 1).value = notice
    sheet.merge_cells(start_row=current, start_column=1, end_row=current, end_column=7)
    sheet.print_area = f"A1:G{current}"
    output = BytesIO()
    workbook.save(output)
    return output.getvalue()
