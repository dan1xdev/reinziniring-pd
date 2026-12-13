import unittest
from ou_processor.manual_review import apply_choice, confirmed_for, review_rows
from ou_processor.school_identity import school_id


class EvidenceTests(unittest.TestCase):
    def test_choice_and_reuse_without_inn(self):
        record = dict(record_id='r1', name='Школа № 15', region='Москва', city='Москва', flags=[])
        candidate = dict(group_id='g1', candidate_name='Школа № 15', region='Москва', city='Москва',
                         address='Москва, ул. Садовая, 1', source='Реестр лицензий',
                         source_record_id='source-42', legal_status='ACTIVE', reasons=[], score=90)
        candidate['school_id'] = school_id(candidate)
        result = dict(identity='school', records=[record], resolution=dict(
            groups=[dict(group_id='g1', record_ids=['r1'], status='ВРУЧНАЯ', selected=None)],
            candidates=[candidate]))
        options = review_rows(result)[0]['options']
        self.assertEqual(options[0]['institution_number'], '15')
        updated, entries = apply_choice(result, {}, 'g1', candidate['school_id'], 'Сверено с лицензией')
        group = updated['resolution']['groups'][0]
        self.assertEqual(group['status'], 'ПРОВЕРЕНО')
        self.assertEqual(group['manual_evidence']['source_record_id'], 'source-42')
        self.assertEqual(group['manual_evidence']['basis'], 'Сверено с лицензией')
        self.assertEqual(confirmed_for([dict(record, inn_raw='123')], entries, by_name=True)['school_id'], candidate['school_id'])
