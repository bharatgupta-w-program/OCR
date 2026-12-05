import sys
from pathlib import Path
import tempfile
import unittest
from types import SimpleNamespace

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import voter_pdf_to_excel as v
import pymupdf


class ParserTests(unittest.TestCase):
    def test_user_example(self):
        fields = v.parse_fields(['22', 'ZDD2797785', 'नाम : महिमा चौधरी',
            'पिता का नाम: राम केश चौधरी', 'मकान संख्या : 27', 'आयु : 26 लिंग : महिला'])
        self.assertEqual(fields, {'SerialNo':22, 'Epic':'ZDD2797785',
            'NirvachakName':'महिमा चौधरी', 'RelativeType':'पिता',
            'RelativeName':'राम केश चौधरी', 'House':'27', 'Age':26, 'Gender':'महिला'})

    def test_old_id_and_devanagari_house_are_preserved(self):
        fields = v.parse_fields(['5 UP/34/168/0000248', 'नाम : दीवानचन्द',
            'अन्य: राजाराम', 'मकान संख्या : ०२७/क', 'आयु : ५७ लिंंग : पुरुष'])
        self.assertEqual(fields['Epic'], 'UP/34/168/0000248')
        self.assertEqual(v.parse_fields(['UP/34/168/000248'])['Epic'], 'UP/34/168/000248')
        self.assertEqual(fields['House'], '०२७/क')
        self.assertEqual(fields['Age'], 57)
        self.assertEqual(fields['RelativeType'], 'अन्य')

    def test_husband_and_mother(self):
        self.assertEqual(v.parse_fields(['पति का नाम : राम'])['RelativeType'], 'पति')
        self.assertEqual(v.parse_fields(['माता का नाम : आशा'])['RelativeName'], 'आशा')

    def test_uncertain_ocr_not_silently_verified(self):
        value, audit = v.choose_reading('NirvachakName', 'महिमा',
            [{'text':'नाम : महिमा', 'confidence':.99},
             {'text':'नाम : महोमा', 'confidence':.95}], .92)
        self.assertEqual(value, 'महिमा')
        self.assertIn('ocr_passes_disagree', audit['review_reasons'])
        value, audit = v.choose_reading('NirvachakName', 'महिमा',
            [{'text':'नाम : महोमा', 'confidence':.6}], .92)
        self.assertEqual(value, 'महिमा')
        self.assertIn('low_ocr_confidence', audit['review_reasons'])

    def test_replaced_pdf_text_remains_reviewable(self):
        value, audit = v.choose_reading('NirvachakName', 'अन्‍जजनी',
            [{'text':'नाम : अन्जनी', 'confidence':.99},
             {'text':'नाम : अन्जनी', 'confidence':.98}], .92)
        self.assertEqual(value, 'अन्जनी')
        self.assertIn('ocr_replaced_pdf_text', audit['review_reasons'])

    def test_missing_recognition_does_not_destroy_pdf(self):
        value, audit = v.choose_reading('RelativeName', 'राम केश चौधरी',
            [{'text':'फोटो उपलब्ध है', 'confidence':.99}], .92)
        self.assertEqual(value, 'राम केश चौधरी')
        self.assertIn('ocr_field_not_recognized', audit['review_reasons'])

    def test_unicode_and_romanization(self):
        self.assertEqual(v.clean('महिमा\x00  चौधरी'), 'महिमा चौधरी')
        self.assertEqual(v.romanize('महिमा चौधरी'), 'MAHIMA CHAUDHARI')
        self.assertEqual(v.romanize('राम केश चौधरी'), 'RAM KESH CHAUDHARI')
        self.assertEqual(v.romanize('फ़ैज़'), 'FAIZ')

    def test_validation_detects_losses_duplicates(self):
        row = {'SerialNo':1, 'Epic':'ABC1234567', 'Gender':'पुरुष'}
        entries = [{'values':row, 'audit':{'review_reasons':[]}}] * 2
        report = v.validate(entries, dict(first=1,last=3,male=2,female=1,third=0,total=3), True)
        self.assertIn('duplicate_serials', report['structural_errors'])
        self.assertIn('record_count_mismatch', report['structural_errors'])
        self.assertEqual(report['missing_serials'], [2,3])

    def test_pages(self):
        self.assertEqual(v.parse_pages('3-5,33',34), [2,3,4,32])
        with self.assertRaises(ValueError): v.parse_pages('0',34)
        with self.assertRaises(ValueError): v.parse_pages('5-3',34)


PDF = Path(r'C:\Users\darsh\Downloads\S24_310_001.pdf')


@unittest.skipUnless(PDF.exists(), 'Real supplied PDF is not available on this computer')
class ActualPDFTests(unittest.TestCase):
    def test_all_source_records_and_target_example(self):
        with pymupdf.open(PDF) as document, tempfile.TemporaryDirectory(dir=v.ROOT / 'tmp') as temporary:
            metadata, expected = v.extract_metadata(document)
            self.assertEqual(expected['total'], 921)
            self.assertEqual(metadata['AssemblyName'], '310 - बस्ती सदर (सामान्य)')
            args = SimpleNamespace(pdf_pages=len(document), no_review_images=True,
                english='transliterate', review_dir=Path(temporary))
            all_records = []
            for page in document:
                lines = v.page_lines(page)
                for box in v.card_rectangles(page):
                    own = [line.text for line in lines if v.inside(line, box)]
                    if v.parse_fields(own)['Epic']:
                        unparsed = [text for text in own if 'फोटो' not in text
                                    and not any(value is not None for value in v.parse_fields([text]).values())]
                        self.assertEqual(unparsed, [], f'Unparsed text on page {page.number + 1}')
                result = v.process_page(page, metadata, None, args)
                self.assertEqual(result['issues'], [], f'Page {page.number + 1}')
                all_records.extend(result['records'])
            report = v.validate(all_records, expected, True)
            self.assertEqual(report['structural_errors'], [])
            self.assertEqual(report['rows'], 921)
            self.assertEqual(report['gender_counts'], {'पुरुष':503, 'महिला':418})
            example = all_records[21]['values']
            self.assertEqual(example['Page'], '0003')
            self.assertEqual(example['Data'], '0022')
            self.assertEqual(example['NirvachakName'], 'महिमा चौधरी')
            self.assertEqual(example['RelativeName'], 'राम केश चौधरी')
            self.assertEqual(example['Section'], '1-रसूलपुर आंशिक')
            self.assertEqual(example['Age'], 26)
            self.assertIsNone(example['MobileNo'])
            for record in all_records:
                missing = [issue for issue in record['audit']['review_reasons'] if issue.endswith(':missing')]
                self.assertEqual(missing, [], f'Serial {record["values"]["SerialNo"]}')


if __name__ == '__main__':
    unittest.main(verbosity=2)
