"""
Bangla Number and Currency Words Conversion Module.

Provides robust, dynamic conversion of numbers and currency amounts into
standard Bengali words (e.g. 99,944 -> 'নিরানব্বই হাজার নয়শত চুয়াল্লিশ টাকা মাত্র।')
and bidirectional conversion between English and Bengali numerals.
"""

from decimal import Decimal
from typing import Union

# Bengali numeral mapping
ENG_TO_BANGLA_DIGITS = {
    '0': '০', '1': '১', '2': '২', '3': '৩', '4': '৪',
    '5': '৫', '6': '৬', '7': '৭', '8': '৮', '9': '৯'
}

BANGLA_TO_ENG_DIGITS = {v: k for k, v in ENG_TO_BANGLA_DIGITS.items()}

# Numbers 1 to 99 in standard Bengali words
BENGALI_WORDS_1_TO_99 = [
    "", "এক", "দুই", "তিন", "চার", "পাঁচ", "ছয়", "সাত", "আট", "নয়", "দশ",
    "এগারো", "বারো", "তেরো", "চৌদ্দ", "পনেরো", "ষোলো", "সতেরো", "আঠারো", "উনিশ", "বিশ",
    "একুশ", "বাইশ", "তেইশ", "চব্বিশ", "পঁচিশ", "ছাব্বিশ", "সাতাশ", "আটাশ", "উনত্রিশ", "ত্রিশ",
    "একত্রিশ", "বত্রিশ", "তেত্রিশ", "চৌত্রিশ", "পঁয়ত্রিশ", "ছত্রিশ", "সাঁইত্রিশ", "আটত্রিশ", "উনচল্লিশ", "চল্লিশ",
    "একচল্লিশ", "বিয়াল্লিশ", "তেতাল্লিশ", "চুয়াল্লিশ", "পঁয়তাল্লিশ", "ছেচল্লিশ", "সাতচল্লিশ", "আটচল্লিশ", "উনপঞ্চাশ", "পঞ্চাশ",
    "একান্ন", "বায়ান্ন", "তিপ্পান্ন", "চুয়ান্ন", "পঞ্চান্ন", "ছাপ্পান্ন", "সাতান্ন", "আটান্ন", "উনষাট", "ষাট",
    "একষট্টি", "বাষট্টি", "তেষট্টি", "চৌষট্টি", "পঁয়ষট্টি", "ছেষট্টি", "সাতষট্টি", "আটষট্টি", "উনসত্তর", "সত্তর",
    "একাত্তর", "বাহাত্তর", "তিয়াত্তর", "চৌহাত্তর", "পঁচাত্তর", "ছিয়াত্তর", "সাতাত্তর", "আটাত্তর", "উনআশি", "আশি",
    "একাশি", "বিরাশি", "তিরাশি", "চুরাশি", "পঁচাশি", "ছিয়াশি", "সাতাশি", "অষ্টআশি", "ঊননব্বই", "নব্বই",
    "একানব্বই", "বিরানব্বই", "তিরানব্বই", "চুরানব্বই", "পঁচানব্বই", "ছিয়ানব্বই", "সাতানব্বই", "আটানব্বই", "নিরানব্বই"
]


def english_to_bangla_digits(val: Union[str, int, float, Decimal]) -> str:
    """Convert an ASCII digit string or number to Bengali numeral string."""
    s = str(val)
    return "".join(ENG_TO_BANGLA_DIGITS.get(c, c) for c in s)


def bangla_to_english_digits(val: str) -> str:
    """Convert a Bengali numeral string to ASCII digit string."""
    return "".join(BANGLA_TO_ENG_DIGITS.get(c, c) for c in str(val))


def _two_digits_to_words(n: int) -> str:
    """Convert a number from 1 to 99 to Bengali words."""
    if 1 <= n <= 99:
        return BENGALI_WORDS_1_TO_99[n]
    return ""


def number_to_bangla_words(n: Union[int, float, Decimal]) -> str:
    """
    Convert an integer up to 99,99,99,999 to standard Bengali words.
    Uses standard South Asian numbering chunks:
    Crore (কোটি), Lakh (লক্ষ), Thousand (হাজার), Hundred (শত).
    """
    n = int(round(float(n)))
    if n == 0:
        return "শূন্য"

    if n < 0:
        return "মাইনাস " + number_to_bangla_words(abs(n))

    parts = []

    # Crore (1,00,00,000)
    crore = n // 10000000
    n %= 10000000
    if crore > 0:
        parts.append(f"{number_to_bangla_words(crore)} কোটি")

    # Lakh (1,00,000)
    lakh = n // 100000
    n %= 100000
    if lakh > 0:
        parts.append(f"{_two_digits_to_words(lakh)} লক্ষ")

    # Thousand (1,000)
    thousand = n // 1000
    n %= 1000
    if thousand > 0:
        parts.append(f"{_two_digits_to_words(thousand)} হাজার")

    # Hundred (100)
    hundred = n // 100
    n %= 100
    if hundred > 0:
        # e.g. "নয়শত", "একশত", "আটশত"
        parts.append(f"{_two_digits_to_words(hundred)}শত")

    # Remainder (1-99)
    if n > 0:
        parts.append(_two_digits_to_words(n))

    return " ".join(parts).strip()


def amount_to_bangla_words(amount: Union[int, float, Decimal], include_paisa: bool = False) -> str:
    """
    Convert a monetary amount to standard procurement phrase:
    e.g. 99944 -> 'নিরানব্বই হাজার নয়শত চুয়াল্লিশ টাকা মাত্র।'
    """
    dec_amount = Decimal(str(amount))
    taka = int(dec_amount)
    paisa = int(round((dec_amount - taka) * 100))

    taka_words = number_to_bangla_words(taka)
    result = f"{taka_words} টাকা"

    if include_paisa and paisa > 0:
        paisa_words = number_to_bangla_words(paisa)
        result += f" {paisa_words} পয়সা"

    result += " মাত্র।"
    return result
