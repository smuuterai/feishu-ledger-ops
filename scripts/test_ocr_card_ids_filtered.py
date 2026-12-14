import importlib.util
import unittest
from pathlib import Path


PATH = Path(__file__).with_name('ocr_card_ids_filtered.py')
SPEC = importlib.util.spec_from_file_location('ocr_card_ids_filtered_under_test', PATH)
MODULE = importlib.util.module_from_spec(SPEC)
SPEC.loader.exec_module(MODULE)


class IdentifierCandidateTest(unittest.TestCase):
    def test_modern_card_id(self):
        self.assertEqual(MODULE.identifier_candidate('ID42045'), ('ID', '42045'))

    def test_legacy_zero_padded_card_id(self):
        self.assertEqual(MODULE.identifier_candidate('卡片ID:00267845'), ('卡片ID', '00267845'))

    def test_voucher_identifier_keeps_letters_and_separators(self):
        self.assertEqual(MODULE.identifier_candidate('券号 V-2024-001'), ('券号', 'V-2024-001'))

    def test_unlabelled_long_number_is_not_identifier(self):
        self.assertIsNone(MODULE.identifier_candidate('00267845'))

    def test_credentials_are_never_identifiers(self):
        for text in ('提货编码:00267845', '提货密码:123456', '二维码编号:V-2024-001'):
            with self.subTest(text=text):
                self.assertIsNone(MODULE.identifier_candidate(text))

    def test_verified_legacy_profile_accepts_only_lower_right_serial(self):
        lower_right = [[480, 560], [580, 560], [580, 590], [480, 590]]
        middle_left = [[130, 500], [250, 500], [250, 530], [130, 530]]
        profile = 'legacy-plastic-card-lower-right'
        self.assertEqual(MODULE.legacy_candidate('00267845', lower_right, 664, 758, profile), '00267845')
        self.assertIsNone(MODULE.legacy_candidate('12345678', middle_left, 664, 758, profile))
        self.assertIsNone(MODULE.legacy_candidate('提货编码12345678', lower_right, 664, 758, profile))

    def test_no_profile_never_accepts_unlabelled_long_number(self):
        box = [[480, 560], [580, 560], [580, 590], [480, 590]]
        self.assertIsNone(MODULE.legacy_candidate('00267845', box, 664, 758, ''))

    def test_adjacent_id_label_and_value_are_paired(self):
        blocks = [
            ([[242, 173], [253, 173], [253, 182], [242, 182]], 'ID', 0.99),
            ([[260, 173], [289, 173], [289, 184], [260, 184]], '42045', 0.99),
            ([[87, 142], [134, 142], [134, 155], [87, 155]], '12345678', 0.99),
        ]
        self.assertEqual(MODULE.adjacent_label_candidates(blocks, 334), [('ID', '42045', 274.5, 178.5)])

    def test_distant_value_is_not_paired_to_label(self):
        blocks = [
            ([[10, 10], [20, 10], [20, 20], [10, 20]], 'ID', 0.99),
            ([[200, 10], [240, 10], [240, 20], [200, 20]], '12345678', 0.99),
        ]
        self.assertEqual(MODULE.adjacent_label_candidates(blocks, 300), [])


if __name__ == '__main__':
    unittest.main()