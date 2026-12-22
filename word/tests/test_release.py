"""Run: python -m unittest discover tests"""
import sys
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent.parent))
import build
import release


class ReleaseChecks(unittest.TestCase):
    def setUp(self):
        self.sources = build.read_sources(with_tests=False)
        self.project = build.vba_project(with_tests=False)

    def problems(self, names=()):
        return release.problems(self.project, self.sources, names)

    def test_a_file_that_word_did_not_save_has_no_compiled_code(self):
        self.assertEqual(self.problems(), ['no compiled code'])

    def test_different_source(self):
        kind, word, source = self.sources['Reader']
        self.sources['Reader'] = (kind, word, source + b"' one more line\r\n")
        self.assertIn('source is different: Reader', self.problems())

    def test_a_module_that_is_not_in_src(self):
        del self.sources['Fixes']
        self.assertIn('modules are different', self.problems())

    def test_a_personal_name_in_either_text_encoding(self):
        # "Hebrew" is in the project as plain text, and its UTF-16 form is in the list of names.
        self.assertIn('personal detail: Hebrew', self.problems(['Hebrew']))
        utf16 = self.project + 'דנה'.encode('utf-16-le')
        self.assertIn('personal detail: דנה', release.problems(utf16, self.sources, ['דנה']))

    def test_empty_names_are_not_searched(self):
        self.assertEqual(self.problems(['', None]), ['no compiled code'])


if __name__ == '__main__':
    unittest.main()
