import json
from copy import deepcopy
from io import BytesIO
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest
from openpyxl import load_workbook
from ou_processor.manual_review import (apply_choice, apply_card_relation, apply_import,
    CardIndex, ManualReviewError, confirmed_for, manual_key, migrate_legacy,
    remember_cards, load_store, save_store, template_bytes)
from ou_processor.school_identity import school_id
from ou_processor.full_run import aggregate, save


def candidate(name, address, city='Москва', **extra):
    c = dict(candidate_name=name, address=address, region='Москва', city=city,
             postal_code='119019', legal_status='ACTIVE', source='Реестр лицензий',
             reasons=[], score=90, eligible=True, branch_type='MAIN', **extra)
    c['school_id'] = school_id(c)
    return c


def fixture(*cards, selected=()):
    records, groups, candidates = [], [], []
    for i,c in enumerate(cards):
        rid, gid = f'r{i}', f'g{i}'
        records.append(dict(record_id=rid, name=c['candidate_name'], region=c['region'], city=c['city'],
                            year='2026', flags=[], education_kind='Среднее общее', school_address_raw=c['address'],
                            student_name=f'Тестов Ученик {i}', personal_file_number=f'00{i}'))
        c=dict(c,group_id=gid); candidates.append(c)
        groups.append(dict(group_id=gid, record_ids=[rid], source_name=c['candidate_name'],
                           selected=c if i in selected else None, status='АВТО' if i in selected else 'ВРУЧНАЯ',
                           registry_used=False, registry_truncated=False, candidate_count=1))
    return dict(identity='school',created_at_utc='2026-12-13T00:00:00Z',sources=[],records=records,summary=dict(selected_rows=len(records),selection_review_rows=0),
                resolution=dict(groups=groups,candidates=candidates,requests=[],actual_requests=0,registry={},license={}))


class CardsTests(unittest.TestCase):
    def setUp(self):
        self.main=candidate('Муниципальное бюджетное общеобразовательное учреждение «Лицей № 15»','119019, г. Москва, ул. Садовая, д. 1')
        self.site=candidate('Муниципальное бюджетное общеобразовательное учреждение «Школа № 12»','119019, г. Москва, ул. Садовая, д. 2')

    def test_explicit_recipient_combines_letters_not_site_ids(self):
        result=fixture(self.main,self.site,selected=(0,1)); aggregate(result)
        self.assertEqual(len(result['schools']),2)
        linked,entries=apply_card_relation(result,{},self.site['school_id'],self.main['school_id'],None,'Общий адресат подтверждён')
        aggregate(linked)
        self.assertEqual(len(linked['schools']),1)
        self.assertEqual(len(linked['students']),2)
        self.assertEqual(linked['records'][1]['site_school_id'],self.site['school_id'])
        self.assertEqual(linked['records'][1]['school_id'],self.main['school_id'])
        with TemporaryDirectory() as d:
            save(linked,Path(d)); letters=linked['letters_ready']+linked['letters_review']
            self.assertEqual(len(letters),1)
            self.assertEqual(letters[0]['student_count'],2)
            self.assertEqual(letters[0]['school_id'],self.main['school_id'])
            save_store(Path(d)/'store.json',remember_cards(linked,entries))
            stored=load_store(Path(d)/'store.json')
            self.assertEqual(confirmed_for([linked['records'][1]],stored,True)['candidate']['postal_recipient']['school_id'],self.main['school_id'])
        separate,_=apply_card_relation(linked,entries,self.site['school_id'],'САМОСТОЯТЕЛЬНО',None,'Отдельное письмо подтверждено')
        aggregate(separate); self.assertEqual(len(separate['schools']),2)

    def test_address_change_requires_confirmation_then_old_code_survives(self):
        result=fixture(self.main,selected=(0,)); store=remember_cards(result,{})
        new=candidate(self.main['candidate_name'],'119019, г. Москва, ул. Новая, д. 3')
        checked=CardIndex(store).resolve(new)
        self.assertFalse(checked['eligible'])
        self.assertIn(self.main['school_id'],checked['previous_card_codes'])
        changed,store=apply_choice(fixture(checked),store,'g0',new['school_id'],'Адрес исправлен',alias_code=self.main['school_id'])
        self.assertEqual(changed['resolution']['groups'][0]['selected']['school_id'],self.main['school_id'])
        self.assertEqual(CardIndex(store).resolve(new)['school_id'],self.main['school_id'])
        self.assertEqual(CardIndex(store).resolve(self.main)['address'],new['address'])
        self.assertTrue(store['card:'+self.main['school_id']]['site_aliases'])

    def test_other_city_cannot_be_alias(self):
        other=candidate(self.main['candidate_name'],'119019, г. Тула, ул. Садовая, д. 1',city='Тула')
        result=fixture(self.main,other,selected=(0,))
        with self.assertRaises(ManualReviewError):
            apply_choice(result,{},'g1',other['school_id'],'Неверная связь',alias_code=self.main['school_id'])

    def test_branch_requires_recipient_and_excel_link_works(self):
        branch=dict(self.site,branch_type='BRANCH'); branch['school_id']=school_id(branch)
        result=fixture(self.main,branch,selected=(0,))
        with self.assertRaises(ManualReviewError): apply_choice(result,{},'g1',branch['school_id'],'')
        book=load_workbook(BytesIO(template_bytes(result))); sheet=book['Решения']
        sheet['E2']=branch['school_id']; sheet['F2']='Подтверждена связь'; sheet['J2']=self.main['school_id']
        stream=BytesIO(); book.save(stream); book.close()
        updated,_=apply_import(result,stream.getvalue(),{})
        self.assertEqual(updated['resolution']['groups'][1]['selected']['postal_recipient']['school_id'],self.main['school_id'])

    def test_legacy_migration_without_input_inn(self):
        result=fixture(self.main); r=result['records'][0]; old=dict(self.main,candidate_inn='7707083893'); old.pop('school_id')
        store={manual_key(dict(r,inn_raw='7707083893')):dict(inn='7707083893',candidate=old,comment='Сверено',reviewed_at='2026-01-01')}
        for value in ('','1234567890'):
            migrated=migrate_legacy([dict(r,inn_raw=value)],[self.main],store)
            self.assertEqual(migrated['school_id'],self.main['school_id'])
            self.assertNotIn('candidate_inn',migrated['candidate'])
        self.assertIsNone(migrate_legacy([r],[self.site],store))
        self.assertIsNone(migrate_legacy([r],[self.main,dict(self.main,school_id='OU-other')],store))

    def test_recipient_chain_rejected(self):
        third=candidate('Школа № 18','119019, г. Москва, ул. Садовая, д. 3')
        result=fixture(self.main,self.site,third,selected=(0,1,2))
        updated,store=apply_card_relation(result,{},self.site['school_id'],self.main['school_id'],None,'Подтверждено')
        with self.assertRaises(ManualReviewError):
            apply_card_relation(updated,store,self.main['school_id'],third['school_id'],None,'Недопустимая цепочка')

    def test_historical_name_without_search_candidate(self):
        from ou_processor.manual_review import apply_historical_choice
        result=fixture(self.main,self.site,selected=(0,))
        result['resolution']['candidates']=[result['resolution']['candidates'][0]]
        result['records'][1]['year']='2015'
        updated,store=apply_historical_choice(result,{},'g1',self.main['school_id'],'Приказ о переименовании','2010-2016')
        aggregate(updated)
        self.assertEqual(len(updated['schools']),1)
        variant=next(a for a in store['card:'+self.main['school_id']]['source_aliases'] if 'Школа' in a['candidate_name'])
        self.assertEqual(variant['valid_from_year'],'2010')
        self.assertEqual(variant['valid_to_year'],'2016')
        with self.assertRaises(ManualReviewError):
            apply_historical_choice(result,{},'g1',self.main['school_id'],'Приказ','2020')
        replay=dict(result['records'][1], year='2014', flags=['СТАРЫЙ_ВЫПУСК'])
        self.assertEqual(confirmed_for([replay],store,True)['school_id'],self.main['school_id'])
        self.assertIsNone(confirmed_for([dict(replay,year='2018')],store,True))
        self.assertIsNone(confirmed_for([dict(replay,city='Тула')],store,True))
