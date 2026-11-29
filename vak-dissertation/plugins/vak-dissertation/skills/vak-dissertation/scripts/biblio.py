"""Список литературы и затекстовые ссылки: эвристические проверки записей
по ГОСТ Р 7.0.100-2018 / ГОСТ Р 7.0.5-2008, разбор ссылок вида [12, с. 45],
сортировка и перенумерация.
"""
import re

URL_RE = re.compile(r"(https?://\S+|www\.\S+)", re.I)
YEAR_RE = re.compile(r"(?<!\d)(1[6-9]\d\d|20\d\d)(?!\d)")
LEADING_NUM_RE = re.compile(r"^\s*(\d{1,4})[.)]\s*")
CITE_RE = re.compile(r"\[([^\[\]]{1,120})\]")
ACCESS_DATE_RE = re.compile(r"дата\s+обращения\s*:?\s*\d{1,2}\.\d{1,2}\.\d{2,4}", re.I)

CITY_ABBR = {
    "М.": "Москва",
    "СПб.": "Санкт-Петербург",
    "Л.": "Ленинград",
    "Н. Новгород": "Нижний Новгород",
    "Ростов н/Д": "Ростов-на-Дону",
    "Екатеринбург": "Екатеринбург",
}

LOCATOR_RE = re.compile(r"^\s*(с|c|s|p|pp|т|ч|кн|вып|гл|разд|л|стб|ст|art|para|п)\.?\s", re.I)


def strip_number(text):
    return LEADING_NUM_RE.sub("", text, count=1)


def is_cyrillic_start(text):
    t = re.sub(r"^[\W\d_]+", "", strip_number(text))
    return bool(re.match(r"[А-Яа-яЁё]", t))


def sort_key(text):
    t = strip_number(text).strip()
    t = re.sub(r"^[\W\d_]+", "", t)
    group = 0 if re.match(r"[А-Яа-яЁё]", t) else (1 if re.match(r"[A-Za-z]", t) else 2)
    t = t.lower().replace("ё", "е")
    t = re.sub(r"[^\wа-яa-z ]", "", t)
    return (group, t)


def is_sorted_alpha(entries):
    keys = [sort_key(e) for e in entries]
    bad = []
    for i in range(1, len(keys)):
        if keys[i] < keys[i - 1]:
            bad.append(i)
    return bad


def entry_kind(text):
    t = text
    if URL_RE.search(t) and "//" not in t.split("URL")[0] and not re.search(r"\d+\s*с\.", t):
        return "electronic"
    if "//" in URL_RE.sub("", t):
        return "article"
    if re.search(r"дис\.|диссертаци", t, re.I):
        return "dissertation"
    return "book"


def _split_url(text):
    """Делит текст на части вне URL и URL, чтобы не портить адреса."""
    parts = []
    pos = 0
    for m in URL_RE.finditer(text):
        parts.append((False, text[pos:m.start()]))
        parts.append((True, m.group(0)))
        pos = m.end()
    parts.append((False, text[pos:]))
    return parts


def check_entry(text, profile):
    """Возвращает список (код, описание, автоисправимо) по одной записи."""
    issues = []
    t = strip_number(text).strip()
    no_url = URL_RE.sub("", t)
    kind = entry_kind(t)
    if not YEAR_RE.search(no_url) and not re.search(r"дата\s+обращения", t, re.I):
        issues.append(("no_year", "не указан год издания", False))
    if URL_RE.search(t):
        if not re.search(r"URL\s*:", t):
            issues.append(("url_prefix", "перед электронным адресом нет «URL:»", True))
        if not ACCESS_DATE_RE.search(t):
            issues.append(("access_date", "нет даты обращения «(дата обращения: ДД.ММ.ГГГГ)»", False))
    marker = profile.get("bibliography.electronic_marker")
    if marker == "Текст : электронный" and re.search(r"\[\s*Электронный\s+ресурс\s*\]", t, re.I):
        issues.append(("old_marker", "устаревшее обозначение «[Электронный ресурс]» (ГОСТ 7.1-2003); по ГОСТ Р 7.0.100-2018 — «Текст : электронный»", "llm"))
    if kind == "article" and not re.search(r"(\b[СсC]\.|\bP\.|\bPp\.|\bS\.)\s*\d", no_url) and not re.search(r"\bArt\.|\bArticle|e\d{3,}|DOI", t, re.I):
        issues.append(("no_pages", "у статьи не указаны страницы («С. 12–18»)", False))
    if kind == "book" and not re.search(r"\d+\s*(с|p|pp|s|л)\.", no_url) and not URL_RE.search(t):
        issues.append(("no_extent", "у книги не указан объём («– 256 с.»)", False))
    # пунктуация
    if re.search(r"\.\s-\s|\s-\s", no_url):
        issues.append(("hyphen_dash", "дефис вместо тире между областями описания", True))
    if re.search(r"(?<![\w/])[СсCPpS]\.\s*\d+\s*-\s*\d+", no_url):
        issues.append(("page_range", "диапазон страниц через дефис (нужно тире: «С. 12–18»)", True))
    m = re.match(r"^([А-ЯЁA-Z][а-яёa-z'’\-]+)\s+([А-ЯЁA-Z]\.)\s?([А-ЯЁA-Z]\.)?", t)
    if m:
        issues.append(("no_comma", "в заголовке записи нет запятой после фамилии («Иванов, И. И.»)", True))
    if re.search(r"(?<![А-ЯЁA-Za-zа-яё])([А-ЯЁA-Z])\.([А-ЯЁA-Z])\.", no_url):
        issues.append(("initials_space", "инициалы без пробела («И.И.» → «И. И.»)", True))
    city_style = profile.get("bibliography.city_style")
    if city_style == "full" and re.search(r"(^|[\s–\-])(М\.|СПб\.|Л\.)\s*:", no_url):
        issues.append(("city_abbr", "сокращённое название города издания (по профилю — полностью: «Москва :»)", True))
    if city_style == "abbrev" and re.search(r"(Москва|Санкт-Петербург)\s*:", no_url):
        issues.append(("city_full", "полное название города (по профилю — сокращённо: «М. :»)", True))
    head = no_url.split("//")[0]
    if re.match(r"^[А-ЯЁA-Z][а-яёa-z'’\-]+,?\s+[А-ЯЁA-Z]\.", t) and " / " not in head and not re.search(r"\s/\s?[А-ЯЁA-Z]\.", head):
        issues.append(("no_resp", "нет сведений об ответственности после заглавия («/ И. И. Иванов»)", "llm"))
    if re.search(r"[^\s/]//|//[^\s/]", no_url):
        issues.append(("slash_spacing", "знак «//» без пробелов", True))
    return issues


def separator_style(entries):
    dd = sum(1 for e in entries if re.search(r"\.\s[–—]\s", e))
    d = len(entries) - dd
    return "dot_dash" if dd >= d else "dot", dd, d


# ------------------------------------------------------------ исправления
def normalize_entry(text, profile):
    """Безопасная детерминированная нормализация пунктуации записи."""
    lead = ""
    m = LEADING_NUM_RE.match(text)
    if m:
        lead = text[:m.end()]
        text = text[m.end():]
    out = []
    for is_url, part in _split_url(text):
        if is_url:
            out.append(part)
            continue
        s = part
        s = re.sub(r"\s+-\s+", " – ", s)
        s = re.sub(r"\s+—\s+", " – ", s)
        s = re.sub(r"((?:С|C|P|Pp|S|с)\.\s*\d+)\s*[-—]\s*(\d+)", r"\1–\2", s)
        s = re.sub(r"(?<![А-ЯЁA-Za-zа-яё])([А-ЯЁA-Z])\.([А-ЯЁA-Z])\.", r"\1. \2.", s)
        s = re.sub(r"\s*//\s*", " // ", s)
        city_style = profile.get("bibliography.city_style")
        if city_style == "full":
            s = re.sub(r"(^|[\s–])М\.\s*:", r"\1Москва :", s)
            s = re.sub(r"(^|[\s–])СПб\.\s*:", r"\1Санкт-Петербург :", s)
            s = re.sub(r"(^|[\s–])Л\.\s*:", r"\1Ленинград :", s)
        elif city_style == "abbrev":
            s = re.sub(r"Москва\s*:", "М. :", s)
            s = re.sub(r"Санкт-Петербург\s*:", "СПб. :", s)
        s = re.sub(r"(Москва|Санкт-Петербург|Ленинград|М\.|СПб\.|Л\.)\s*:\s*", r"\1 : ", s)
        out.append(s)
    text = "".join(out)
    # URL: перед адресом
    if not re.search(r"URL\s*:", text):
        text = re.sub(r"(https?://)", r"URL: \1", text, count=1)
    # запятая после фамилии в заголовке записи
    text = re.sub(r"^([А-ЯЁA-Z][а-яёa-z'’\-]+)\s+([А-ЯЁA-Z]\.\s?(?:[А-ЯЁA-Z]\.)?)", r"\1, \2", text, count=1)
    return lead + text


# ------------------------------------------------------------ ссылки в тексте
def parse_citation(inner):
    """'12, с. 45; 14–16' -> [(список номеров, исходный фрагмент, локатор)]
    Возвращает None, если содержимое скобок не похоже на ссылку."""
    inner = inner.strip()
    if not re.match(r"^\d", inner):
        return None
    segs = re.split(r"\s*;\s*", inner)
    parsed = []
    for seg in segs:
        parts = [x.strip() for x in seg.split(",")]
        nums = []
        locator = []
        for i, part in enumerate(parts):
            if locator:
                locator.append(part)
                continue
            m = re.match(r"^(\d{1,4})(?:\s*[–—\-]\s*(\d{1,4}))?$", part)
            if m:
                a = int(m.group(1))
                b = int(m.group(2)) if m.group(2) else a
                if b < a or b - a > 50:
                    return None
                nums.extend(range(a, b + 1))
            elif LOCATOR_RE.match(part + " ") or re.match(r"^[A-Za-zА-Яа-яЁё]", part):
                locator.append(part)
            else:
                return None
        if not nums:
            return None
        parsed.append((nums, seg, ", ".join(locator)))
    return parsed


def find_citations(text):
    """Все числовые ссылки в тексте: [(start, end, parsed)]."""
    res = []
    for m in CITE_RE.finditer(text):
        p = parse_citation(m.group(1))
        if p:
            res.append((m.start(), m.end(), p))
    return res


def compress(nums):
    nums = sorted(set(nums))
    out = []
    i = 0
    while i < len(nums):
        j = i
        while j + 1 < len(nums) and nums[j + 1] == nums[j] + 1:
            j += 1
        if j - i >= 2:
            out.append(f"{nums[i]}–{nums[j]}")
        else:
            out.extend(str(n) for n in nums[i:j + 1])
        i = j + 1
    return out


def remap_citation_text(inner, mapping):
    """Перенумеровывает содержимое квадратных скобок по словарю старый->новый."""
    parsed = parse_citation(inner)
    if not parsed:
        return None
    out = []
    for nums, seg, locator in parsed:
        s = ", ".join(compress([mapping.get(n, n) for n in nums]))
        if locator:
            s += ", " + locator
        out.append(s)
    return "; ".join(out)
