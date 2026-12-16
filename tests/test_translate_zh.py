import tempfile
import unittest
from pathlib import Path
import pandas as pd
from pipeline.repository import LocalRepository
from pipeline import translate_zh as tz


def fake(titles):
    return [f'中:{t}' for t in titles]


class TranslateZhTests(unittest.TestCase):
    def frame(self):
        return pd.DataFrame([
            {'Title': 'Boeing recalls jets', 'Title_ZH': '', 'Event_Code': 'PRODUCT_RECALL'},
            {'Title': 'Boeing recalls jets', 'Title_ZH': '', 'Event_Code': 'PRODUCT_RECALL'},
            {'Title': 'Golf news', 'Title_ZH': '', 'Event_Code': 'NOT_RELEVANT'},
            {'Title': 'Pending item', 'Title_ZH': '', 'Event_Code': ''},
            {'Title': 'Already done', 'Title_ZH': '已有', 'Event_Code': 'CYBER_ATTACK'},
        ])

    def test_only_risk_rows_without_translation_are_filled(self):
        out, n = tz.fill_title_zh(self.frame(), fake)
        self.assertEqual(n, 2)
        self.assertEqual(list(out['Title_ZH']), ['中:Boeing recalls jets', '中:Boeing recalls jets', '', '', '已有'])

    def test_failed_translation_leaves_blank_and_never_raises(self):
        out, n = tz.fill_title_zh(self.frame(), lambda titles: [''] * len(titles))
        self.assertEqual(n, 0)
        self.assertEqual(out['Title_ZH'].iloc[0], '')

    def test_split_retry_when_batch_misaligned(self):
        calls = []

        def flaky(text):
            calls.append(text)
            return '' if tz.SEPARATOR in text and len(calls) == 1 else f'中:{text}'
        original = tz._translate
        tz._translate = flaky
        try:
            self.assertEqual(tz.translate_titles(['a', 'b']), ['中:a', '中:b'])
        finally:
            tz._translate = original

    def test_backfill_writes_csv_and_xlsx_and_leaves_other_days(self):
        with tempfile.TemporaryDirectory() as tmp:
            repo = LocalRepository(tmp)
            for day in ('2026-11-01', '2026-10-01'):
                path = Path(tmp) / 'news_daily' / f'{day}.csv'
                path.parent.mkdir(exist_ok=True)
                self.frame().to_csv(path, index=False)
            n = tz.backfill(repo, '2026-11-01', translator=fake)
            self.assertEqual(n, 2)
            self.assertTrue((Path(tmp) / 'news_daily' / '2026-11-01.xlsx').exists())
            old = pd.read_csv(Path(tmp) / 'news_daily' / '2026-10-01.csv', dtype=str, keep_default_na=False)
            self.assertEqual(old['Title_ZH'].iloc[0], '')


if __name__ == '__main__':
    unittest.main()
