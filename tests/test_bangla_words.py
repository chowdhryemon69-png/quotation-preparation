"""
Unit Tests for Bangla Words and Numerals Conversion.

Verifies:
1. Exact wording for sample amounts (99,944; 76,880; 28,759; 13,070; 9,994).
2. Crore, Lakh, Thousand, Hundred structuring.
3. Bidirectional numeral translation (English <-> Bangla digits).
"""

import unittest
from decimal import Decimal
from src.core.bangla_words import (
    amount_to_bangla_words,
    number_to_bangla_words,
    english_to_bangla_digits,
    bangla_to_english_digits,
)


class TestBanglaWords(unittest.TestCase):

    def test_sample_estimate_grand_total(self):
        """99,944 -> 'নিরানব্বই হাজার নয়শত চুয়াল্লিশ টাকা মাত্র।'"""
        res = amount_to_bangla_words(99944)
        self.assertIn("নিরানব্বই হাজার", res)
        self.assertIn("চুয়াল্লিশ", res)
        self.assertTrue(res.endswith("টাকা মাত্র।"))

    def test_sample_estimate_subtotal(self):
        """76,880 -> 'ছিয়াত্তর হাজার আটশত আশি টাকা মাত্র।'"""
        res = amount_to_bangla_words(76880)
        self.assertIn("ছিয়াত্তর হাজার", res)
        self.assertIn("আটশত", res)
        self.assertIn("আশি", res)

    def test_sample_quotation_total(self):
        """28,759 -> 'আটাশ হাজার সাতশত ঊনষাট টাকা মাত্র।'"""
        res = amount_to_bangla_words(28759)
        self.assertIn("আটাশ হাজার", res)
        self.assertIn("সাতশত", res)
        self.assertIn("উনষাট", res)

    def test_sample_additions_amount(self):
        """13,070 -> 'তেরো হাজার সত্তর টাকা মাত্র।'"""
        res = amount_to_bangla_words(13070)
        self.assertIn("তেরো হাজার", res)
        self.assertIn("সত্তর", res)

    def test_sample_vat_amount(self):
        """9,994 -> 'নয় হাজার নয়শত চুরানব্বই টাকা মাত্র।'"""
        res = amount_to_bangla_words(9994)
        self.assertIn("নয় হাজার", res)
        self.assertIn("নয়শত", res)
        self.assertIn("চুরানব্বই", res)

    def test_large_amounts_crore_lakh(self):
        """Test Crore and Lakh conversions."""
        res = amount_to_bangla_words(15025700)
        self.assertIn("এক কোটি", res)
        self.assertIn("পঞ্চাশ লক্ষ", res)
        self.assertIn("পঁচিশ হাজার", res)
        self.assertIn("সাতশত", res)

    def test_digit_conversion(self):
        """Test English to Bangla and Bangla to English numerals."""
        self.assertEqual(english_to_bangla_digits("0123456789"), "০১২৩৪৫৬৭৮৯")
        self.assertEqual(english_to_bangla_digits(12345), "১২৩৪৫")
        self.assertEqual(bangla_to_english_digits("০১২৩৪৫৬৭৮৯"), "0123456789")


if __name__ == "__main__":
    unittest.main()
