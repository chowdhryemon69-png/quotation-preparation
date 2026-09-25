"""
English Amount in Words Converter (South Asian / Indian Numbering System).

Converts monetary numerical values into formal English words formatted
according to the procurement standards of Bangladesh:
Uses: Crore (1,00,00,000), Lakh (1,00,000), Thousand (1,000), Hundred (100).

Example:
    298093 -> "Two Lakh Ninety-Eight Thousand Ninety-Three Taka Only."
"""

from decimal import Decimal
from typing import Union


ONES = [
    "", "One", "Two", "Three", "Four", "Five", "Six", "Seven", "Eight", "Nine",
    "Ten", "Eleven", "Twelve", "Thirteen", "Fourteen", "Fifteen", "Sixteen",
    "Seventeen", "Eighteen", "Nineteen"
]

TENS = [
    "", "", "Twenty", "Thirty", "Forty", "Fifty", "Sixty", "Seventy", "Eighty", "Ninety"
]


def _two_digits_to_words(n: int) -> str:
    """Convert an integer between 0 and 99 to words."""
    if n == 0:
        return ""
    if n < 20:
        return ONES[n]
    tens_digit = n // 10
    ones_digit = n % 10
    if ones_digit == 0:
        return TENS[tens_digit]
    return f"{TENS[tens_digit]}-{ONES[ones_digit]}"


def _three_digits_to_words(n: int) -> str:
    """Convert an integer between 0 and 999 to words."""
    hundreds = n // 100
    rem = n % 100
    parts = []
    if hundreds > 0:
        parts.append(f"{ONES[hundreds]} Hundred")
    if rem > 0:
        parts.append(_two_digits_to_words(rem))
    return " ".join(parts)


def integer_to_english_words(n: int) -> str:
    """
    Convert a positive integer to English words using the South Asian system:
    Crore (10,000,000), Lakh (100,000), Thousand (1,000), Hundred (100).
    """
    if n == 0:
        return "Zero"

    parts = []

    # Crores (>= 1,00,00,000)
    crores = n // 10000000
    n %= 10000000
    if crores > 0:
        parts.append(f"{integer_to_english_words(crores)} Crore")

    # Lakhs (>= 1,00,000)
    lakhs = n // 100000
    n %= 100000
    if lakhs > 0:
        parts.append(f"{_two_digits_to_words(lakhs)} Lakh")

    # Thousands (>= 1,000)
    thousands = n // 1000
    n %= 1000
    if thousands > 0:
        parts.append(f"{_two_digits_to_words(thousands)} Thousand")

    # Hundreds, Tens, and Ones (< 1,000)
    if n > 0:
        parts.append(_three_digits_to_words(n))

    return " ".join(p for p in parts if p)


def amount_to_english_words(
    amount: Union[Decimal, int, float, str],
    currency_name: str = "Taka",
    fraction_name: str = "Paisa",
) -> str:
    """
    Convert a monetary amount into formal English text with South Asian numbering.

    Examples:
        298093 -> "Two Lakh Ninety-Eight Thousand Ninety-Three Taka Only."
        148800 -> "One Lakh Forty-Eight Thousand Eight Hundred Taka Only."
        5000.50 -> "Five Thousand Taka and Fifty Paisa Only."
    """
    dec_val = Decimal(str(amount))
    int_part = int(dec_val)
    frac_part = int(round((dec_val - Decimal(int_part)) * 100))

    words_int = integer_to_english_words(int_part)

    if frac_part > 0:
        words_frac = _two_digits_to_words(frac_part)
        return f"{words_int} {currency_name} and {words_frac} {fraction_name} Only."
    else:
        return f"{words_int} {currency_name} Only."
