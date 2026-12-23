import unittest

from check_guides import check, read_guides


class GuideTests(unittest.TestCase):
    def rejects(self, addition, expected):
        guides = read_guides()
        guides["README_EN.md"] += "\n\n" + addition + "\n"
        self.assertIn(expected, "\n".join(check(guides)))

    def test_broken_link(self):
        self.rejects("[missing](docs/missing-file.md)", "missing local target")

    def test_missing_translation(self):
        self.rejects("## English only", "ES/EN sections differ")

    def test_missing_anchor(self):
        self.rejects("[jump](#does-not-exist)", "missing anchor")

    def test_missing_asset(self):
        self.rejects('<img src="missing.png" alt="test">', "missing local target")

    def test_unpaired_link(self):
        self.rejects("[extra](src/)", "lacks matching destinations")

    def test_markdown(self):
        self.rejects("```asm\nHLT", "unclosed fence")
