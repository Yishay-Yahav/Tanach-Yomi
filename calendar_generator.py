import json
import re
from collections import deque
from pathlib import Path

import pandas as pd
import pyluach.dates as dates
import pyluach.hebrewcal as hebrewcal
from pyluach import parshios


def get_month_name(month_num):
    months = {
        1: "ניסן",
        2: "אייר",
        3: "סיון",
        4: "תמוז",
        5: "אב",
        6: "אלול",
        7: "תשרי",
        8: "חשון",
        9: "כסלו",
        10: "טבת",
        11: "שבט",
        12: "אדר",
        13: "אדר ב'",
    }
    return months.get(month_num, str(month_num))


def get_day_name(weekday_num):
    days = {
        1: "יום ראשון",
        2: "יום שני",
        3: "יום שלישי",
        4: "יום רביעי",
        5: "יום חמישי",
        6: "יום שישי",
        7: "שבת",
    }
    return days.get(weekday_num, str(weekday_num))


def to_hebrew_numeral(number):
    if number <= 0:
        return ""

    ones = {1: "א", 2: "ב", 3: "ג", 4: "ד", 5: "ה", 6: "ו", 7: "ז", 8: "ח", 9: "ט"}
    tens = {10: "י", 20: "כ", 30: "ל", 40: "מ", 50: "נ", 60: "ס", 70: "ע", 80: "פ", 90: "צ"}
    hundreds = {100: "ק", 200: "ר", 300: "ש", 400: "ת"}

    parts = []
    value = number

    while value >= 400:
        parts.append("ת")
        value -= 400

    for h in [300, 200, 100]:
        if value >= h:
            parts.append(hundreds[h])
            value -= h

    if value == 15:
        parts.extend(["ט", "ו"])
        value = 0
    elif value == 16:
        parts.extend(["ט", "ז"])
        value = 0

    for t in [90, 80, 70, 60, 50, 40, 30, 20, 10]:
        if value >= t:
            parts.append(tens[t])
            value -= t

    if value > 0:
        parts.append(ones[value])

    if not parts:
        return ""
    if len(parts) == 1:
        return f"{parts[0]}׳"
    return "".join(parts[:-1]) + "״" + parts[-1]


def to_hebrew_year(year):
    return to_hebrew_numeral(year % 1000)


def clean_value(value):
    if pd.isna(value):
        return ""
    return str(value).strip()


def build_study_workbook(source_file="study_data_0.xlsx", output_file="study_data.xlsx"):
    output_path = Path(output_file)
    if output_path.exists():
        return output_file

    source_path = Path(source_file)
    if not source_path.exists():
        raise FileNotFoundError(f"לא נמצא קובץ מקור: {source_file}")

    raw_sheet = pd.read_excel(source_path, sheet_name=1, header=None)
    headers = raw_sheet.iloc[1].tolist()
    full_data = raw_sheet.iloc[2:].copy()
    full_data.columns = headers
    full_data = full_data.dropna(how="all")

    needed_columns = [
        "סדר",
        "טקסט",
        "קישור לספריא",
        "קישור - קריאה",
        "קישור - הסבר",
        "צבע אימוג'י",
    ]

    for column in needed_columns:
        if column not in full_data.columns:
            full_data[column] = ""

    study_data = full_data.loc[:, needed_columns].copy()
    study_data = study_data.dropna(subset=["סדר"])

    with pd.ExcelWriter(output_file, engine="openpyxl") as writer:
        full_data.to_excel(writer, sheet_name="מקור מלא", index=False)
        study_data.to_excel(writer, sheet_name="לימוד", index=False)

    return output_file


BOOK_ALIASES = {
    "שמואל א׳": "שמואל א",
    "שמואל א'": "שמואל א",
    "שמואל ב׳": "שמואל ב",
    "שמואל ב'": "שמואל ב",
    "מלכים א׳": "מלכים א",
    "מלכים א'": "מלכים א",
    "מלכים ב׳": "מלכים ב",
    "מלכים ב'": "מלכים ב",
    "דברי הימים א׳": "דברי הימים",
    "דברי הימים א'": "דברי הימים",
    "דברי הימים ב׳": "דברי הימים",
    "דברי הימים ב'": "דברי הימים",
    "שיר השירים": "שיר השירים",
}

TORAH_BOOKS = {"בראשית", "שמות", "ויקרא", "במדבר", "דברים"}
NEVIIM_BOOKS = {
    "יהושע", "שופטים", "שמואל א", "שמואל ב", "מלכים א", "מלכים ב",
    "ישעיהו", "ירמיהו", "יחזקאל", "הושע", "יואל", "עמוס", "עובדיה", "יונה",
    "מיכה", "נחום", "חבקוק", "צפניה", "חגי", "זכריה", "מלאכי",
}
KETUVIM_BOOKS = {
    "תהלים", "משלי", "איוב", "שיר השירים", "רות", "איכה", "קהלת", "אסתר",
    "דניאל", "עזרא", "נחמיה", "דברי הימים",
}
NEVIIM_RISHONIM = {"יהושע", "שופטים", "שמואל א", "שמואל ב", "מלכים א", "מלכים ב"}


def normalize_book_name(raw_book):
    name = clean_value(raw_book)
    name = re.sub(r"\s+", " ", name)
    return BOOK_ALIASES.get(name, name)


def extract_book_name_from_seder(seder_text):
    seder = clean_value(seder_text)
    match = re.match(r"^(.*?)\s+סדר\b", seder)
    if match:
        return normalize_book_name(match.group(1))
    return normalize_book_name(seder.split(" ")[0] if seder else "")


def classify_category(book_name):
    if book_name in TORAH_BOOKS:
        return "torah"
    if book_name in NEVIIM_BOOKS:
        return "neviim"
    if book_name in KETUVIM_BOOKS:
        return "ketuvim"
    return "unknown"


def load_study_units(excel_file, start_index=0):
    df = pd.read_excel(excel_file, sheet_name="לימוד")

    required_columns = [
        "סדר",
        "טקסט",
        "קישור לספריא",
        "קישור - קריאה",
        "קישור - הסבר",
        "צבע אימוג'י",
    ]

    for column in required_columns:
        if column not in df.columns:
            df[column] = ""

    df = df.loc[:, required_columns].copy()
    df = df[df["סדר"].notna()]

    records = []
    for _, row in df.iterrows():
        seder = clean_value(row.get("סדר", ""))
        book = extract_book_name_from_seder(seder)
        records.append(
            {
                "seder": seder,
                "book": book,
                "category": classify_category(book),
                "text": clean_value(row.get("טקסט", "")),
                "link": clean_value(row.get("קישור לספריא", "")),
                "audio_read": clean_value(row.get("קישור - קריאה", "")),
                "audio_exp": clean_value(row.get("קישור - הסבר", "")),
                "emoji_color": clean_value(row.get("צבע אימוג'י", "")),
            }
        )

    return records[start_index:]


def format_hebrew_date(hdate):
    month_name = get_month_name(hdate.month)
    day_name = get_day_name(hdate.weekday())
    day_hebrew = to_hebrew_numeral(hdate.day)
    year_hebrew = to_hebrew_year(hdate.year)
    return f"{day_name}, {day_hebrew} {month_name} {year_hebrew}"


def daterange(start_date, end_date):
    current = start_date
    while current <= end_date:
        yield current
        current = current + 1


def is_chol_hamoed(hdate):
    # Israel-focused ranges
    if hdate.month == 1 and 16 <= hdate.day <= 20:  # Pesach Chol HaMoed
        return True
    if hdate.month == 7 and 16 <= hdate.day <= 21:  # Sukkot Chol HaMoed
        return True
    return False


def build_anchor_dates(year):
    leap = hebrewcal.Year(year).leap

    purim = dates.HebrewDate(year, 13, 14) if leap else dates.HebrewDate(year, 12, 14)
    pesach_1 = dates.HebrewDate(year, 1, 15)
    pesach_7 = dates.HebrewDate(year, 1, 21)
    shavuot = dates.HebrewDate(year, 3, 6)
    tisha_bav = dates.HebrewDate(year, 5, 9)
    rosh_hashana_1 = dates.HebrewDate(year, 7, 1)
    rosh_hashana_2 = dates.HebrewDate(year, 7, 2)
    yom_kippur = dates.HebrewDate(year, 7, 10)
    sukkot_1 = dates.HebrewDate(year, 7, 15)
    simchat_torah = dates.HebrewDate(year, 7, 22)
    yom_haatzmaut = dates.HebrewDate(year, 2, 5)

    anchors = {
        "purim": purim,
        "pesach_1": pesach_1,
        "pesach_7": pesach_7,
        "shavuot": shavuot,
        "tisha_bav": tisha_bav,
        "rosh_hashana_1": rosh_hashana_1,
        "rosh_hashana_2": rosh_hashana_2,
        "yom_kippur": yom_kippur,
        "sukkot_1": sukkot_1,
        "simchat_torah": simchat_torah,
        "yom_haatzmaut": yom_haatzmaut,
    }

    anchors["esther_window"] = [purim - 5, purim - 4, purim - 3, purim - 2, purim - 1]
    anchors["shir_hashirim_day"] = pesach_1 - 1
    anchors["divrei_deadline"] = pesach_7 - 1
    anchors["mishlei_window_start"] = pesach_7 + 1
    anchors["mishlei_window_end"] = shavuot - 1
    anchors["rut_day"] = shavuot - 1
    anchors["iyov_window_start"] = shavuot + 1
    anchors["iyov_window_end"] = tisha_bav - 1
    anchors["eicha_day"] = tisha_bav - 1
    anchors["daniel_start"] = tisha_bav + 1
    anchors["kohelet_days"] = [
        dates.HebrewDate(year, 7, d)
        for d in range(16, 22)
    ]

    return anchors


def create_base_entry(hdate):
    return {
        "date": format_hebrew_date(hdate),
        "day": hdate.day,
        "day_hebrew": to_hebrew_numeral(hdate.day),
        "month": get_month_name(hdate.month),
        "year_hebrew": to_hebrew_year(hdate.year),
        "weekday": get_day_name(hdate.weekday()),
        "gregorian_date": hdate.to_greg().strftime("%Y-%m-%d"),
        "study_unit": "",
        "text": "",
        "link": "",
        "audio_read": "",
        "audio_exp": "",
        "emoji_color": "",
        "is_no_study": False,
        "_slot_type": "empty",
        "_locked": False,
    }


def apply_unit_to_entry(entry, unit, slot_type):
    entry["study_unit"] = unit.get("seder", "")
    entry["text"] = unit.get("text", "")
    entry["link"] = unit.get("link", "")
    entry["audio_read"] = unit.get("audio_read", "")
    entry["audio_exp"] = unit.get("audio_exp", "")
    entry["emoji_color"] = unit.get("emoji_color", "")
    entry["is_no_study"] = False
    entry["_slot_type"] = slot_type
    entry["_locked"] = True


def apply_label_to_entry(entry, label, slot_type, no_study=False):
    entry["study_unit"] = label
    entry["text"] = ""
    entry["link"] = ""
    entry["audio_read"] = ""
    entry["audio_exp"] = ""
    entry["emoji_color"] = ""
    entry["is_no_study"] = no_study
    entry["_slot_type"] = slot_type
    entry["_locked"] = True


def index_calendar_days(calendar_data):
    return {(d["_hdate"].month, d["_hdate"].day): d for d in calendar_data}


def day_entry(day_map, hdate):
    return day_map.get((hdate.month, hdate.day))


def is_hard_no_study(hdate, anchors):
    month = hdate.month
    day = hdate.day

    if (month, day) in {
        (anchors["purim"].month, anchors["purim"].day),
        (anchors["pesach_1"].month, anchors["pesach_1"].day),
        (anchors["pesach_7"].month, anchors["pesach_7"].day),
        (anchors["yom_haatzmaut"].month, anchors["yom_haatzmaut"].day),
        (anchors["shavuot"].month, anchors["shavuot"].day),
        (anchors["tisha_bav"].month, anchors["tisha_bav"].day),
        (anchors["rosh_hashana_1"].month, anchors["rosh_hashana_1"].day),
        (anchors["rosh_hashana_2"].month, anchors["rosh_hashana_2"].day),
        (anchors["yom_kippur"].month, anchors["yom_kippur"].day),
        (anchors["sukkot_1"].month, anchors["sukkot_1"].day),
    }:
        return True

    return False


def build_unit_pools(study_units):
    by_book = {}
    by_category = {
        "neviim": deque(),
        "ketuvim": deque(),
        "torah": deque(),
        "unknown": deque(),
    }

    for unit in study_units:
        book = unit["book"]
        by_book.setdefault(book, deque()).append(unit)
        by_category.setdefault(unit["category"], deque()).append(unit)

    return by_book, by_category


def mark_no_study_days(calendar_data, anchors):
    for entry in calendar_data:
        hdate = entry["_hdate"]
        if is_hard_no_study(hdate, anchors):
            apply_label_to_entry(entry, "[אין לימוד]", "no_study", no_study=True)


def pop_book_unit(by_book, by_category, book_name):
    queue = by_book.get(book_name)
    if not queue:
        return None
    if len(queue) == 0:
        return None

    unit = queue.popleft()
    category = unit.get("category", "unknown")
    cat_queue = by_category.get(category)
    if cat_queue:
        # Remove first matching object from category queue
        for i, candidate in enumerate(cat_queue):
            if candidate is unit:
                del cat_queue[i]
                break

    return unit


def assign_units_to_specific_dates(day_map, by_book, by_category, book_name, dates_list, anchor_name, strict_count=None):
    if strict_count is not None and len(dates_list) != strict_count:
        raise ValueError(f"עוגן {anchor_name}: מספר תאריכים שגוי.")

    available = len(by_book.get(book_name, []))
    needed = strict_count if strict_count is not None else len(dates_list)
    if available < needed:
        raise ValueError(f"עוגן {anchor_name}: חסרות יחידות בספר {book_name}. נדרש {needed}, נמצא {available}.")

    for hdate in dates_list:
        entry = day_entry(day_map, hdate)
        if entry is None:
            raise ValueError(f"עוגן {anchor_name}: תאריך לא נמצא בלוח.")
        if entry["_locked"]:
            raise ValueError(f"עוגן {anchor_name}: תאריך תפוס {entry['date']}.")

        unit = pop_book_unit(by_book, by_category, book_name)
        if unit is None:
            raise ValueError(f"עוגן {anchor_name}: נגמרו יחידות בספר {book_name}.")
        apply_unit_to_entry(entry, unit, f"anchor:{anchor_name}")


def assign_single_book_day(day_map, by_book, by_category, book_name, hdate, anchor_name):
    assign_units_to_specific_dates(
        day_map,
        by_book,
        by_category,
        book_name,
        [hdate],
        anchor_name,
        strict_count=1,
    )


def eligible_window_dates(calendar_data, start_hdate, end_hdate):
    result = []
    for entry in calendar_data:
        hdate = entry["_hdate"]
        if start_hdate <= hdate <= end_hdate:
            if not entry["_locked"]:
                result.append(entry)
    return result


def assign_window_exact_count(calendar_data, by_book, by_category, book_name, start_hdate, end_hdate, count, anchor_name):
    available = len(by_book.get(book_name, []))
    if available < count:
        raise ValueError(f"עוגן {anchor_name}: נדרש {count} יחידות של {book_name}, נמצא {available}.")

    window = eligible_window_dates(calendar_data, start_hdate, end_hdate)
    if len(window) < count:
        raise ValueError(f"עוגן {anchor_name}: אין מספיק ימים פנויים בחלון.")

    for entry in window[:count]:
        unit = pop_book_unit(by_book, by_category, book_name)
        if unit is None:
            raise ValueError(f"עוגן {anchor_name}: נגמרו יחידות של {book_name}.")
        apply_unit_to_entry(entry, unit, f"anchor:{anchor_name}")


def assign_divrei_until_deadline(calendar_data, by_book, by_category, deadline_hdate):
    units_count = len(by_book.get("דברי הימים", []))
    if units_count == 0:
        return

    candidates = [
        entry for entry in calendar_data
        if entry["_hdate"] <= deadline_hdate and not entry["_locked"]
    ]

    if len(candidates) < units_count:
        raise ValueError("עוגן דברי הימים: אין מספיק ימים פנויים לפני היעד.")

    selected = list(reversed(candidates))[:units_count]
    selected.reverse()

    # Ensure the final unit lands exactly on the deadline date.
    if selected[-1]["_hdate"] != deadline_hdate:
        deadline_entry = None
        for entry in candidates:
            if entry["_hdate"] == deadline_hdate:
                deadline_entry = entry
                break
        if deadline_entry is None:
            raise ValueError("עוגן דברי הימים: יום היעד תפוס או אינו פנוי.")
        selected[-1] = deadline_entry
        selected = sorted(selected, key=lambda e: e["_hdate"])

    for entry in selected:
        unit = pop_book_unit(by_book, by_category, "דברי הימים")
        if unit is None:
            raise ValueError("עוגן דברי הימים: נגמרו יחידות באופן לא צפוי.")
        apply_unit_to_entry(entry, unit, "anchor:divrei_hayamim")


def assign_daniel_start(calendar_data, by_book, by_category, start_hdate):
    total = len(by_book.get("דניאל", []))
    if total == 0:
        return

    available_entries = [
        entry for entry in calendar_data
        if entry["_hdate"] >= start_hdate and not entry["_locked"]
    ]
    if not available_entries:
        raise ValueError("עוגן דניאל: אין יום פנוי מיד אחרי תשעה באב.")

    first = available_entries[0]
    if first["_hdate"] != start_hdate:
        raise ValueError("עוגן דניאל: חייב להתחיל מיד אחרי תשעה באב.")

    unit = pop_book_unit(by_book, by_category, "דניאל")
    if unit is None:
        raise ValueError("עוגן דניאל: לא נמצאו יחידות.")
    apply_unit_to_entry(first, unit, "anchor:daniel_start")

    # Continue Daniel chronologically in free days
    for entry in available_entries[1:]:
        unit = pop_book_unit(by_book, by_category, "דניאל")
        if unit is None:
            break
        apply_unit_to_entry(entry, unit, "anchor:daniel_continuation")


def assign_kohelet_in_chol_hamoed(day_map, by_book, by_category, kohelet_dates, count=4):
    available = len(by_book.get("קהלת", []))
    if available < count:
        raise ValueError(f"עוגן קהלת: נדרש {count}, נמצא {available}.")

    free_days = []
    for hdate in kohelet_dates:
        entry = day_entry(day_map, hdate)
        if entry and not entry["_locked"] and is_chol_hamoed(hdate):
            free_days.append(entry)

    if len(free_days) < count:
        raise ValueError("עוגן קהלת: אין מספיק ימי חול המועד פנויים.")

    for entry in free_days[:count]:
        unit = pop_book_unit(by_book, by_category, "קהלת")
        if unit is None:
            raise ValueError("עוגן קהלת: נגמרו יחידות באופן לא צפוי.")
        apply_unit_to_entry(entry, unit, "anchor:kohelet")


def assign_shabbat_parasha(calendar_data, anchors):
    simchat_tuple = (anchors["simchat_torah"].month, anchors["simchat_torah"].day)

    for entry in calendar_data:
        hdate = entry["_hdate"]

        if (hdate.month, hdate.day) == simchat_tuple:
            apply_label_to_entry(entry, "פרשת וזאת הברכה", "anchor:simchat_torah", no_study=False)
            continue

        if hdate.weekday() == 7 and not is_chol_hamoed(hdate) and not entry["_locked"]:
            try:
                parasha_name = parshios.getparsha_string(hdate, israel=True, hebrew=True)
                label = f"פרשת {parasha_name}" if parasha_name else "פרשת השבוע"
            except Exception:
                label = "פרשת השבוע"
            apply_label_to_entry(entry, label, "shabbat_parasha", no_study=False)


def pop_from_queue(queue):
    if not queue:
        return None
    if len(queue) == 0:
        return None
    return queue.popleft()


def remove_from_category_queue(by_category, unit):
    category = unit.get("category", "unknown")
    queue = by_category.get(category)
    if not queue:
        return
    for i, candidate in enumerate(queue):
        if candidate is unit:
            del queue[i]
            break


def routine_pick_unit(entry, by_book, by_category, anchors):
    hdate = entry["_hdate"]
    weekday = hdate.weekday()  # Sun=1 ... Sat=7

    neviim_queue = by_category.get("neviim", deque())
    ketuvim_queue = by_category.get("ketuvim", deque())
    torah_queue = by_category.get("torah", deque())
    unknown_queue = by_category.get("unknown", deque())

    # Milestone boost: exhaust Neviim Rishonim by/during Pesach window.
    if hdate <= anchors["pesach_7"] and weekday in {1, 2, 3, 4, 5}:
        for book in ["יהושע", "שופטים", "שמואל א", "שמואל ב", "מלכים א", "מלכים ב"]:
            if len(by_book.get(book, [])) > 0:
                unit = pop_book_unit(by_book, by_category, book)
                if unit:
                    return unit

    # Weekly routine priorities
    if weekday in {1, 2, 3, 4}:  # Sun-Wed
        preferred = [neviim_queue, ketuvim_queue, torah_queue, unknown_queue]
    elif weekday == 5:  # Thu
        if hdate <= anchors["pesach_7"] and any(len(by_book.get(b, [])) > 0 for b in NEVIIM_RISHONIM):
            preferred = [neviim_queue, ketuvim_queue, torah_queue, unknown_queue]
        else:
            preferred = [ketuvim_queue, neviim_queue, torah_queue, unknown_queue]
    elif weekday == 6:  # Fri
        preferred = [ketuvim_queue, neviim_queue, torah_queue, unknown_queue]
    else:
        preferred = [neviim_queue, ketuvim_queue, torah_queue, unknown_queue]

    for q in preferred:
        unit = pop_from_queue(q)
        if unit:
            # Keep by_book in sync
            book_queue = by_book.get(unit["book"])
            if book_queue:
                for i, candidate in enumerate(book_queue):
                    if candidate is unit:
                        del book_queue[i]
                        break
            return unit

    return None


def assign_anchor_rules(calendar_data, day_map, by_book, by_category, anchors):
    # 1) Simchat Torah explicit override
    sim_entry = day_entry(day_map, anchors["simchat_torah"])
    if sim_entry is None:
        raise ValueError("לא נמצא תאריך שמחת תורה בלוח.")
    apply_label_to_entry(sim_entry, "פרשת וזאת הברכה", "anchor:simchat_torah")

    # 2) Esther in the five days before Purim
    assign_units_to_specific_dates(
        day_map,
        by_book,
        by_category,
        "אסתר",
        anchors["esther_window"],
        "esther_before_purim",
        strict_count=5,
    )

    # 3) Shir HaShirim one day before Pesach
    assign_single_book_day(
        day_map,
        by_book,
        by_category,
        "שיר השירים",
        anchors["shir_hashirim_day"],
        "shir_hashirim_before_pesach",
    )

    # 4) Divrei HaYamim finishes right before Pesach day 7
    assign_divrei_until_deadline(
        calendar_data,
        by_book,
        by_category,
        anchors["divrei_deadline"],
    )

    # 5) Mishlei 8 between Pesach and Shavuot
    assign_window_exact_count(
        calendar_data,
        by_book,
        by_category,
        "משלי",
        anchors["mishlei_window_start"],
        anchors["mishlei_window_end"],
        8,
        "mishlei_between_pesach_shavuot",
    )

    # 6) Rut one day before Shavuot
    assign_single_book_day(
        day_map,
        by_book,
        by_category,
        "רות",
        anchors["rut_day"],
        "rut_before_shavuot",
    )

    # 7) Iyov 8 between Shavuot and Tisha B'Av
    assign_window_exact_count(
        calendar_data,
        by_book,
        by_category,
        "איוב",
        anchors["iyov_window_start"],
        anchors["iyov_window_end"],
        8,
        "iyov_between_shavuot_tishabav",
    )

    # 8) Eicha one day before Tisha B'Av
    assign_single_book_day(
        day_map,
        by_book,
        by_category,
        "איכה",
        anchors["eicha_day"],
        "eicha_before_tishabav",
    )

    # 9) Daniel starts immediately after Tisha B'Av
    assign_daniel_start(
        calendar_data,
        by_book,
        by_category,
        anchors["daniel_start"],
    )

    # 10) Kohelet (4) during Chol HaMoed Sukkot
    assign_kohelet_in_chol_hamoed(
        day_map,
        by_book,
        by_category,
        anchors["kohelet_days"],
        count=4,
    )


def routine_fill(calendar_data, by_book, by_category, anchors):
    for entry in calendar_data:
        if entry["_locked"]:
            continue

        hdate = entry["_hdate"]

        if is_hard_no_study(hdate, anchors):
            apply_label_to_entry(entry, "[אין לימוד]", "no_study", no_study=True)
            continue

        if hdate.weekday() == 7 and not is_chol_hamoed(hdate):
            # Shabbat should already be parasha by this stage; keep safe fallback.
            if entry["study_unit"] == "":
                apply_label_to_entry(entry, "פרשת השבוע", "shabbat_parasha", no_study=False)
            continue

        unit = routine_pick_unit(entry, by_book, by_category, anchors)
        if unit is None:
            apply_label_to_entry(entry, "[אין יחידות לימוד זמינות]", "exhausted", no_study=True)
            continue

        apply_unit_to_entry(entry, unit, "routine")


def validate_schedule(calendar_data, anchors):
    by_date = {(e["_hdate"].month, e["_hdate"].day): e for e in calendar_data}

    def get(hdate):
        return by_date.get((hdate.month, hdate.day))

    # Simchat Torah override
    sim = get(anchors["simchat_torah"])
    if not sim or "וזאת הברכה" not in sim["study_unit"]:
        raise ValueError("בדיקה נכשלה: שמחת תורה לא שובץ ל'פרשת וזאת הברכה'.")

    # Esther window count
    esther_days = [get(d) for d in anchors["esther_window"]]
    if any(day is None for day in esther_days):
        raise ValueError("בדיקה נכשלה: חלון אסתר לא קיים במלואו.")
    if any("אסתר" not in day["study_unit"] for day in esther_days):
        raise ValueError("בדיקה נכשלה: אסתר לא שובצה לכל 5 הימים לפני פורים.")

    # Single-day anchors
    checks = [
        (anchors["shir_hashirim_day"], "שיר השירים", "שיר השירים לפני פסח"),
        (anchors["rut_day"], "רות", "רות לפני שבועות"),
        (anchors["eicha_day"], "איכה", "איכה לפני תשעה באב"),
    ]
    for hdate, token, label in checks:
        entry = get(hdate)
        if not entry or token not in entry["study_unit"]:
            raise ValueError(f"בדיקה נכשלה: {label} לא שובץ נכון.")

    # Daniel starts immediately after Tisha B'Av
    daniel_start_entry = get(anchors["daniel_start"])
    if not daniel_start_entry or "דניאל" not in daniel_start_entry["study_unit"]:
        raise ValueError("בדיקה נכשלה: דניאל לא התחיל מיד אחרי תשעה באב.")


def strip_internal_fields(calendar_data):
    clean = []
    for entry in calendar_data:
        item = dict(entry)
        item.pop("_hdate", None)
        item.pop("_slot_type", None)
        item.pop("_locked", None)
        clean.append(item)
    return clean


def main():
    hebrew_year = 5786
    output_file = "לוח_תשפו.json"
    study_workbook = "study_data.xlsx"
    start_index = 0

    try:
        build_study_workbook(source_file="study_data_0.xlsx", output_file=study_workbook)
        study_units = load_study_units(study_workbook, start_index=start_index)
    except FileNotFoundError:
        print("שגיאה: לא נמצא קובץ המקור study_data_0.xlsx")
        return
    except Exception as exc:
        print(f"שגיאה בהכנת/קריאת קובץ ה-Excel: {exc}")
        return

    start_date = dates.HebrewDate(hebrew_year, 7, 1)
    end_date = dates.HebrewDate(hebrew_year, 6, 29)

    calendar_data = []
    for hdate in daterange(start_date, end_date):
        entry = create_base_entry(hdate)
        entry["_hdate"] = hdate
        calendar_data.append(entry)

    anchors = build_anchor_dates(hebrew_year)
    day_map = index_calendar_days(calendar_data)
    by_book, by_category = build_unit_pools(study_units)

    try:
        mark_no_study_days(calendar_data, anchors)
        assign_anchor_rules(calendar_data, day_map, by_book, by_category, anchors)
        assign_shabbat_parasha(calendar_data, anchors)
        routine_fill(calendar_data, by_book, by_category, anchors)
        validate_schedule(calendar_data, anchors)
    except ValueError as exc:
        print(f"שגיאת שיבוץ: {exc}")
        return

    export_data = strip_internal_fields(calendar_data)

    with open(output_file, "w", encoding="utf-8") as file:
        json.dump(export_data, file, ensure_ascii=False, indent=2)

    remaining = sum(len(queue) for queue in by_book.values())
    print(f"הלוח נוצר בהצלחה בקובץ '{output_file}'")
    print(f"יחידות שלא שובצו: {remaining}")


if __name__ == "__main__":
    main()
