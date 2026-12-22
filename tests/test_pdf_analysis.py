import math
import unittest
from types import SimpleNamespace

from pdf_analysis import (
    analyze_page,
    analyze_page_dimensions_mm,
    classify_area_ratio,
    detect_size,
    page_dimensions_mm,
    set_page_size,
)


class PDFAnalysisTests(unittest.TestCase):
    def test_area_thresholds_and_a0_cap(self):
        cases = (
            (1.299, "A4"),
            (1.3, "A3"),
            (2.6, "A2"),
            (5.2, "A1"),
            (10.4, "A0"),
            (20, "A0"),
        )
        for area_ratio, expected in cases:
            with self.subTest(area_ratio=area_ratio):
                self.assertEqual(classify_area_ratio(area_ratio, 30), expected)

    def test_classification_uses_media_box_and_user_unit(self):
        page = SimpleNamespace(
            mediabox=SimpleNamespace(width=420.9449, height=595.2756),
            cropbox=SimpleNamespace(width=100, height=100),
            user_unit=2,
        )
        self.assertEqual(detect_size(page, 30), "A3")

    def test_unusual_dimensions_are_classified_and_keep_actual_measurements(self):
        page = SimpleNamespace(
            mediabox=SimpleNamespace(width=500 * 72 / 25.4, height=300 * 72 / 25.4),
            user_unit=1,
        )
        result = analyze_page(page, 2, 30)
        self.assertEqual(result["page_number"], 2)
        self.assertEqual(result["size"], "A3")
        self.assertTrue(math.isclose(result["width_mm"], 500, abs_tol=0.01))

        set_page_size(result, "A2")
        self.assertEqual(result["size"], "A2")
        self.assertEqual(result["detected_size"], "A3")
        set_page_size(result, "A3")
        self.assertEqual(result["size"], "A3")

    def test_invalid_transition_percentage_is_rejected(self):
        with self.assertRaises(ValueError):
            classify_area_ratio(1, -1)

    def test_missing_media_box_falls_back_to_other_pdf_boxes(self):
        page = SimpleNamespace(
            cropbox=SimpleNamespace(width=595.2756, height=841.8898),
            user_unit=1,
        )
        width, height = page_dimensions_mm(page)
        self.assertTrue(math.isclose(width, 210, abs_tol=0.01))
        self.assertTrue(math.isclose(height, 297, abs_tol=0.01))

    def test_analysis_from_millimeter_dimensions(self):
        result = analyze_page_dimensions_mm(297, 420, 1, 30)
        self.assertEqual(result["detected_size"], "A3")
        self.assertEqual(result["page_number"], 1)

    def test_analysis_from_millimeter_dimensions_rejects_invalid_size(self):
        with self.assertRaises(ValueError):
            analyze_page_dimensions_mm(0, 420, 1, 30)


if __name__ == "__main__":
    unittest.main()
