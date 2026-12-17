import unittest

from hazard_zh import HAZARD_STATEMENTS_ZH, hazard_statement_zh


class HazardStatementZhTests(unittest.TestCase):
    def test_plain_code(self) -> None:
        self.assertEqual(hazard_statement_zh("H225"), "高度易燃液體和蒸氣")

    def test_suffix_and_annex_vi_marks_fall_back_to_base_code(self) -> None:
        self.assertEqual(hazard_statement_zh("H350i"), "可能致癌")
        self.assertEqual(hazard_statement_zh("H360FD"), HAZARD_STATEMENTS_ZH["H360"])
        self.assertEqual(hazard_statement_zh("H372**"), "長期或重複暴露會對器官造成傷害")

    def test_combined_codes_join_each_part(self) -> None:
        self.assertEqual(hazard_statement_zh("H300+H310"), "吞食致命；皮膚接觸致命")

    def test_environmental_and_category_5_codes(self) -> None:
        self.assertEqual(
            hazard_statement_zh("H410"), "對水生生物毒性非常大並具有長期持續影響"
        )
        self.assertEqual(hazard_statement_zh("H303"), "吞食可能有害")
        self.assertEqual(
            hazard_statement_zh("H300+H400"), "吞食致命；對水生生物毒性非常大"
        )

    def test_codes_without_chinese_return_none(self) -> None:
        for code in ("EUH066", "EUH208", "H999", "H300+EUH070"):
            self.assertIsNone(hazard_statement_zh(code), code)


if __name__ == "__main__":
    unittest.main()
