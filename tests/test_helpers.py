import unittest

from bot import excel_safe, validate_ai_result


class ValidationTests(unittest.TestCase):
    def test_valid_ai_result_is_normalized(self):
        result = validate_ai_result(
            {
                "student_name": "Ali Valiyev",
                "relevance_percent": "87",
                "score": "87 ball",
                "grade": "4",
                "comment": "Yaxshi bajarilgan.",
            },
            "submission.pdf",
        )
        self.assertEqual(result["relevance_percent"], 87)
        self.assertEqual(result["student_name"], "Ali Valiyev")

    def test_invalid_relevance_is_rejected(self):
        with self.assertRaises(ValueError):
            validate_ai_result({"relevance_percent": 120}, "submission.pdf")

    def test_missing_name_uses_filename(self):
        result = validate_ai_result({"relevance_percent": 50}, "student.pdf")
        self.assertEqual(result["student_name"], "student.pdf")

    def test_excel_formula_prefix_is_escaped(self):
        self.assertEqual(excel_safe("=1+1"), "'=1+1")
        self.assertEqual(excel_safe("Normal text"), "Normal text")


if __name__ == "__main__":
    unittest.main()
