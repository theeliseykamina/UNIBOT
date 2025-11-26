import re
from dataclasses import dataclass


@dataclass
class ParsedAddress:
    city: str | None
    street: str | None
    house: str | None
    building: str | None
    flat: str | None


CITY_ALIASES = {
    "спб": "Санкт-Петербург",
    "санкт-петербург": "Санкт-Петербург",
    "питер": "Санкт-Петербург",
    "москва": "Москва",
    "мск": "Москва",
    "екатеринбург": "Екатеринбург",
    "екб": "Екатеринбург",
    "новосибирск": "Новосибирск",
    "нск": "Новосибирск",
    "казань": "Казань",
    "нижний новгород": "Нижний Новгород",
    "челябинск": "Челябинск",
    "самара": "Самара",
    "омск": "Омск",
    "ростов-на-дону": "Ростов-на-Дону",
    "ростов на дону": "Ростов-на-Дону",
    "уфа": "Уфа",
    "красноярск": "Красноярск",
    "воронеж": "Воронеж",
    "пермь": "Пермь",
    "волгоград": "Волгоград",
}

STREET_MARKERS = {
    "ул", "ул.", "улица",
    "пр", "пр.", "просп", "просп.", "проспект",
    "пер", "пер.", "переулок",
    "ш", "ш.", "шоссе",
    "бул", "бул.", "бульвар",
    "наб", "наб.", "набережная",
    "пр-д", "проезд", "пр-к", "пр-к.", "тракт",
    "аллея", "линия", "площадь", "пл", "пл."
}

HOUSE_KEYS = {"д", "д.", "дом"}
BUILDING_KEYS = {"к", "к.", "корп", "корп.", "корпус", "стр", "стр.", "строение", "лит", "лит.", "литера"}
FLAT_KEYS = {"кв", "кв.", "квартира", "пом", "пом.", "офис"}


def _normalize_text(text: str) -> str:
    """Предобработка текста"""
    text = text.lower().strip()
    text = text.replace("ё", "е")
    text = re.sub(r"[,;]", " ", text)
    text = re.sub(r"\s+", " ", text)
    return text


def _expand_tokens(tokens: list[str]) -> list[str]:
    """
    Разбивает слитные токены на отдельные части.
    д.10к2 -> д. 10 к 2
    кв.5 -> кв. 5
    д10 -> д 10
    """
    result = []

    for token in tokens:
        # Паттерн: д.10к2 или д10к2 -> д. 10 к 2
        m = re.match(r'^(д\.?)(\d+[а-яa-z]?)(к\.?)(\d+)$', token, re.IGNORECASE)
        if m:
            result.extend(['д.', m.group(2), 'к', m.group(4)])
            continue

        # Паттерн: д.10 или д10 -> д. 10
        m = re.match(r'^(д\.?)(\d+[а-яa-z]?)$', token, re.IGNORECASE)
        if m:
            result.extend(['д.', m.group(2)])
            continue

        # Паттерн: к.2 или к2 -> к. 2
        m = re.match(r'^(к\.?|корп\.?)(\d+[а-яa-z]?)$', token, re.IGNORECASE)
        if m:
            result.extend(['к.', m.group(2)])
            continue

        # Паттерн: кв.5 или кв5 -> кв. 5
        m = re.match(r'^(кв\.?|квартира)(\d+)$', token, re.IGNORECASE)
        if m:
            result.extend(['кв.', m.group(2)])
            continue

        # Паттерн: стр.1 или стр1 -> стр. 1
        m = re.match(r'^(стр\.?|строение)(\d+[а-яa-z]?)$', token, re.IGNORECASE)
        if m:
            result.extend(['стр.', m.group(2)])
            continue

        # Паттерн: пом.5 или офис5 -> пом. 5
        m = re.match(r'^(пом\.?|офис)(\d+)$', token, re.IGNORECASE)
        if m:
            result.extend(['пом.', m.group(2)])
            continue

        # Паттерн: 10к2 (без префикса д) -> 10 к 2
        m = re.match(r'^(\d+)(к)(\d+)$', token, re.IGNORECASE)
        if m:
            result.extend([m.group(1), 'к', m.group(3)])
            continue

        # Обычный токен
        result.append(token)

    return result


def _capitalize_street(name: str) -> str:
    """Правильная капитализация улицы"""
    if not name:
        return name
    words = name.split()
    result = []
    for i, w in enumerate(words):
        if i > 0 and w.lower() in ("и", "или", "на", "за", "под", "над", "при", "к", "у", "о", "в", "с"):
            result.append(w.lower())
        else:
            result.append(w.capitalize())
    return " ".join(result)


def _extract_house_parts(token: str) -> tuple[str | None, str | None, str | None]:
    """
    Разбирает составной номер типа 15-2-45 или 10к2
    Возвращает (house, building, flat)
    """
    # Формат: 15-2-45
    m = re.match(r"^(\d+[а-яa-z]?)-(\d+)-(\d+)$", token, re.IGNORECASE)
    if m:
        return m.group(1), m.group(2), m.group(3)

    # Формат: 10к2 или 10/2
    m = re.match(r"^(\d+)([кk/])(\d+)$", token, re.IGNORECASE)
    if m:
        return m.group(1), m.group(3), None

    # Просто число с возможной буквой
    m = re.match(r"^(\d+[а-яa-z]?)$", token, re.IGNORECASE)
    if m:
        return m.group(1), None, None

    return None, None, None


def parse_address_ru(raw: str) -> ParsedAddress:
    """Парсит адрес из произвольной строки"""
    if not raw or not raw.strip():
        return ParsedAddress(None, None, None, None, None)

    text = _normalize_text(raw)
    tokens = text.split()

    # Разбиваем слитные токены (д.10к2 -> д. 10 к 2)
    tokens = _expand_tokens(tokens)

    city = None
    street = None
    house = None
    building = None
    flat = None

    i = 0

    # 1. Ищем город
    while i < len(tokens):
        token = tokens[i]
        token_clean = token.rstrip(".,")

        # Проверяем многословные города
        if i + 2 < len(tokens):
            three_word = f"{tokens[i]} {tokens[i + 1]} {tokens[i + 2]}".replace("-", " ")
            if three_word in ("ростов на дону",):
                city = "Ростов-на-Дону"
                i += 3
                break

        if i + 1 < len(tokens):
            two_word = f"{token} {tokens[i + 1]}".replace("-", " ")
            if two_word in ("санкт петербург", "нижний новгород"):
                city = CITY_ALIASES.get(two_word, two_word.title())
                i += 2
                break

        # Однословные
        if token_clean in CITY_ALIASES:
            city = CITY_ALIASES[token_clean]
            i += 1
            break

        # Если первый токен не город, выходим
        break

    # 2. Ищем маркер улицы
    street_marker_idx = None

    for j in range(i, len(tokens)):
        token_clean = tokens[j].rstrip(".,")
        if token_clean in STREET_MARKERS:
            street_marker_idx = j
            i = j + 1
            break

    # 3. Собираем название улицы до ключевого слова дома
    street_words = []

    start_idx = i if street_marker_idx is not None else i

    for j in range(start_idx, len(tokens)):
        token = tokens[j]
        token_clean = token.rstrip(".,")

        # Останавливаемся на ключевых словах дома/корпуса/квартиры
        if token_clean in HOUSE_KEYS or token_clean in BUILDING_KEYS or token_clean in FLAT_KEYS:
            i = j
            break

        # Останавливаемся если это число (потенциальный номер дома)
        if token_clean.isdigit() or re.match(r'^\d+[а-яa-z]?$', token_clean, re.IGNORECASE):
            # Но только если уже есть слова улицы
            if street_words:
                i = j
                break

        street_words.append(token_clean)
        i = j + 1

    if street_words:
        street = _capitalize_street(" ".join(street_words))

    # 4. Ищем дом, корпус, квартиру по ключевым словам
    while i < len(tokens):
        token = tokens[i]
        token_clean = token.rstrip(".,")

        if token_clean in HOUSE_KEYS:
            if i + 1 < len(tokens):
                next_token = tokens[i + 1].rstrip(".,")
                h, b, f = _extract_house_parts(next_token)
                if h:
                    house = h
                    if b and not building:
                        building = b
                    if f and not flat:
                        flat = f
                    i += 2
                    continue
            i += 1
            continue

        if token_clean in BUILDING_KEYS:
            if i + 1 < len(tokens):
                next_token = tokens[i + 1].rstrip(".,")
                if next_token.isdigit() or re.match(r"^\d+[а-яa-z]?$", next_token, re.IGNORECASE):
                    building = next_token
                    i += 2
                    continue
            i += 1
            continue

        if token_clean in FLAT_KEYS:
            if i + 1 < len(tokens):
                next_token = tokens[i + 1].rstrip(".,")
                if next_token.isdigit():
                    flat = next_token
                    i += 2
                    continue
            i += 1
            continue

        # Голое число без ключевого слова - если дом ещё не найден
        h, b, f = _extract_house_parts(token_clean)
        if h is not None and house is None:
            house = h
            if b and not building:
                building = b
            if f and not flat:
                flat = f

        i += 1

    return ParsedAddress(
        city=city,
        street=street,
        house=house.upper() if house else None,
        building=building,
        flat=flat
    )


def format_address_ru(addr: ParsedAddress, with_city: bool = True) -> str:
    """Форматирует адрес в стандартный вид"""
    parts = []

    if with_city and addr.city:
        parts.append(f"г. {addr.city}")

    if addr.street:
        street_lower = addr.street.lower()
        has_type = any(
            part in street_lower
            for part in
            ["проспект", "набережная", "шоссе", "бульвар", "переулок", "проезд", "площадь", "аллея", "линия", "тракт"]
        )
        if has_type:
            parts.append(addr.street)
        else:
            parts.append(f"ул. {addr.street}")

    if addr.house:
        parts.append(f"д. {addr.house}")

    if addr.building:
        parts.append(f"к. {addr.building}")

    if addr.flat:
        parts.append(f"кв. {addr.flat}")

    result = ", ".join(parts)
    if result:
        result += ","

    return result


def get_address_error_message() -> str:
    """Возвращает сообщение об ошибке с примерами"""
    return (
        "❌ Не удалось распознать адрес\n\n"
        "Примеры правильного ввода:\n"
        "• Москва ул Ленина д 10 кв 5\n"
        "• СПб ул Барочная д.12к2 кв.45\n"
        "• Москва ул Нагатинская набережная д.6 к.2 кв.5\n"
        "• Казань проспект Мира д 15 кв 8\n\n"
        "Попробуйте ещё раз:"
    )