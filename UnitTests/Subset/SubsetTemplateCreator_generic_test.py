import csv
import gc
from pathlib import Path

import openpyxl
import pytest

from otlmow_template.AanlevertemplateGenerator import AanlevertemplateGenerator
from otlmow_template.SubsetTemplateCreator import SubsetTemplateCreator

current_dir = Path(__file__).parent
model_directory_path = Path(__file__).parent.parent / 'TestModel'
union_columns = [
    'testUnionType.unionKwantWrd',
    'testUnionType.unionString',
    'testUnionTypeMetKard[].unionKwantWrd',
    'testUnionTypeMetKard[].unionString',
]


@pytest.mark.parametrize('dummy_rows,waarde_shortcut', [(0, True), (1, True), (10, True), (1, False)])
@pytest.mark.parametrize('extension', ['xlsx', 'csv'])
def test_union_columns_do_not_depend_on_example_values(tmp_path, dummy_rows, waarde_shortcut, extension, monkeypatch):
    generated = {}
    generate = AanlevertemplateGenerator.generate_objects_for_template

    def capture_examples(self, **kwargs):
        objects = generate(self, **kwargs)
        for obj in objects:
            if obj.typeURI.endswith('#AllCasesTestClass'):
                generated[obj.assetId.identificator] = obj
        return objects

    monkeypatch.setattr(AanlevertemplateGenerator, 'generate_objects_for_template', capture_examples)
    path = tmp_path / f'template.{extension}'
    SubsetTemplateCreator.generate_template_from_subset(
        subset_path=current_dir / 'OTL_AllCasesTestClass.db',
        template_file_path=path,
        model_directory=model_directory_path,
        dummy_data_rows=dummy_rows,
        waarde_shortcut=waarde_shortcut,
    )
    if extension == 'xlsx':
        book = openpyxl.load_workbook(path, read_only=True)
        try:
            rows = [row for row in book['onderdeel#AllCasesTestClass'].values if any(row)]
        finally:
            book.close()
    else:
        with (tmp_path / 'template_onderdeel_AllCasesTestClass.csv').open(encoding='utf-8', newline='') as file:
            rows = list(csv.reader(file, delimiter=';'))

    headers, *examples = rows
    expected = union_columns if waarde_shortcut else [
        name + '.waarde' if name.endswith('unionKwantWrd') else name for name in union_columns
    ]
    assert [name for name in headers if name.startswith('testUnionType')] == expected
    assert len(examples) == dummy_rows
    for row in examples:
        assert len(row) == len(headers)
        obj = generated.pop(row[headers.index('assetId.identificator')])
        for union, pair in ((obj.testUnionType, expected[:2]), (obj.testUnionTypeMetKard[0], expected[2:])):
            number, text = (row[headers.index(name)] for name in pair)
            if union.unionString is not None:
                assert text == union.unionString
                assert number in (None, '')
            else:
                assert float(number) == pytest.approx(union.unionKwantWrd.waarde)
                assert text in (None, '')


def test_subset_with_AllCasesTestClass_excel_generic():
    subset_tool = SubsetTemplateCreator()
    excel_path = current_dir / 'OTL_AllCasesTestClass.xlsx'
    subset_tool.generate_template_from_subset(subset_path=current_dir / 'OTL_AllCasesTestClass.db',
                                              template_file_path=excel_path, model_directory=model_directory_path)
    assert excel_path.exists()

    book = openpyxl.load_workbook(excel_path, read_only=True)
    header_row_list = []
    for sheet in book.worksheets:
        sheet_name = sheet.title
        if sheet_name != 'onderdeel#AllCasesTestClass':
            continue
        for row in sheet.rows:
            header_row_list = [cell.value for cell in row]
            break
    book.close()
    
    union_headers = [header for header in header_row_list if header.startswith('testUnionType')]
    header_row_list = [header for header in header_row_list if not header.startswith('testUnionType')]

    assert header_row_list == ['typeURI', 'assetId.identificator', 'assetId.toegekendDoor', 'bestekPostNummer[]',
        'datumOprichtingObject',  'geometry', 'isActief', 'notitie', 'standaardBestekPostNummer[]',
        'testBooleanField', 'testComplexType.testBooleanField',
        'testComplexType.testComplexType2.testKwantWrd',
        'testComplexType.testComplexType2.testStringField',
        'testComplexType.testComplexType2MetKard[].testKwantWrd',
        'testComplexType.testComplexType2MetKard[].testStringField',
        'testComplexType.testKeuzelijst',
        'testComplexType.testKwantWrd',
        'testComplexType.testKwantWrdMetKard[]',
        'testComplexType.testStringField',
        'testComplexType.testStringFieldMetKard[]',
        'testComplexTypeMetKard[].testBooleanField', 'testComplexTypeMetKard[].testComplexType2.testKwantWrd',
        'testComplexTypeMetKard[].testComplexType2.testStringField',
        'testComplexTypeMetKard[].testKeuzelijst',
        'testComplexTypeMetKard[].testKwantWrd',
        'testComplexTypeMetKard[].testStringField',
        'testDateField', 'testDateTimeField', 'testDecimalField',
        'testDecimalFieldMetKard[]', 'testEenvoudigType', 'testEenvoudigTypeMetKard[]',
        'testIntegerField', 'testIntegerFieldMetKard[]', 'testKeuzelijst',
        'testKeuzelijstMetKard[]', 'testKwantWrd', 'testKwantWrdMetKard[]',
        'testStringField', 'testStringFieldMetKard[]', 'testTimeField', 'theoretischeLevensduur', 'toestand']

    assert union_headers == union_columns

    gc.collect()

    excel_path.unlink()


@pytest.mark.asyncio
async def test_subset_with_AllCasesTestClass_excel_generic_async():
    subset_tool = SubsetTemplateCreator()
    excel_path = current_dir / 'async_OTL_AllCasesTestClass_async.xlsx'
    await subset_tool.generate_template_from_subset_async(subset_path=current_dir / 'OTL_AllCasesTestClass.db',
                                                          template_file_path=excel_path,
                                                          model_directory=model_directory_path)
    assert excel_path.exists()

    book = openpyxl.load_workbook(excel_path, read_only=True)
    header_row_list = []
    for sheet in book.worksheets:
        sheet_name = sheet.title
        if sheet_name != 'onderdeel#AllCasesTestClass':
            continue
        for row in sheet.rows:
            header_row_list = [cell.value for cell in row]
            break
    book.close()

    union_headers = [header for header in header_row_list if header.startswith('testUnionType')]
    header_row_list = [header for header in header_row_list if not header.startswith('testUnionType')]

    assert header_row_list == ['typeURI', 'assetId.identificator', 'assetId.toegekendDoor', 'bestekPostNummer[]',
                               'datumOprichtingObject', 'geometry', 'isActief', 'notitie',
                               'standaardBestekPostNummer[]',
                               'testBooleanField', 'testComplexType.testBooleanField',
                               'testComplexType.testComplexType2.testKwantWrd',
                               'testComplexType.testComplexType2.testStringField',
                               'testComplexType.testComplexType2MetKard[].testKwantWrd',
                               'testComplexType.testComplexType2MetKard[].testStringField',
                               'testComplexType.testKeuzelijst',
                               'testComplexType.testKwantWrd',
                               'testComplexType.testKwantWrdMetKard[]',
                               'testComplexType.testStringField',
                               'testComplexType.testStringFieldMetKard[]',
                               'testComplexTypeMetKard[].testBooleanField',
                               'testComplexTypeMetKard[].testComplexType2.testKwantWrd',
                               'testComplexTypeMetKard[].testComplexType2.testStringField',
                               'testComplexTypeMetKard[].testKeuzelijst',
                               'testComplexTypeMetKard[].testKwantWrd',
                               'testComplexTypeMetKard[].testStringField',
                               'testDateField', 'testDateTimeField', 'testDecimalField',
                               'testDecimalFieldMetKard[]', 'testEenvoudigType', 'testEenvoudigTypeMetKard[]',
                               'testIntegerField', 'testIntegerFieldMetKard[]', 'testKeuzelijst',
                               'testKeuzelijstMetKard[]', 'testKwantWrd', 'testKwantWrdMetKard[]',
                               'testStringField', 'testStringFieldMetKard[]', 'testTimeField', 'theoretischeLevensduur',
                               'toestand']

    assert union_headers == union_columns

    gc.collect()

    excel_path.unlink()


def test_subset_with_AllCasesTestClass_generic_csv():
    subset_tool = SubsetTemplateCreator()
    csv_path = current_dir / 'OTL_AllCasesTestClass.csv'
    subset_tool.generate_template_from_subset(subset_path=current_dir / 'OTL_AllCasesTestClass.db',
                                              template_file_path=csv_path, model_directory=model_directory_path)

    csv_allcases_path = csv_path.parent / csv_path.name.replace('.csv', '_onderdeel_AllCasesTestClass.csv')
    csv_another_path = csv_path.parent / csv_path.name.replace('.csv', '_onderdeel_AnotherTestClass.csv')
    csv_deprecated_path = csv_path.parent / csv_path.name.replace('.csv', '_onderdeel_DeprecatedTestClass.csv')

    assert csv_allcases_path.exists()

    with open(csv_allcases_path, 'r') as f:
        header_row = f.readline()
    header_row_list = header_row.split(';')

    union_headers = [header for header in header_row_list if header.startswith('testUnionType')]
    header_row_list = [header for header in header_row_list if not header.startswith('testUnionType')]

    assert header_row_list == ['typeURI', 'assetId.identificator', 'assetId.toegekendDoor', 'bestekPostNummer[]',
                               'datumOprichtingObject', 'geometry', 'isActief', 'notitie',
                               'standaardBestekPostNummer[]',
                               'testBooleanField', 'testComplexType.testBooleanField',
                               'testComplexType.testComplexType2.testKwantWrd',
                               'testComplexType.testComplexType2.testStringField',
                               'testComplexType.testComplexType2MetKard[].testKwantWrd',
                               'testComplexType.testComplexType2MetKard[].testStringField',
                               'testComplexType.testKeuzelijst',
                               'testComplexType.testKwantWrd',
                               'testComplexType.testKwantWrdMetKard[]',
                               'testComplexType.testStringField',
                               'testComplexType.testStringFieldMetKard[]',
                               'testComplexTypeMetKard[].testBooleanField',
                               'testComplexTypeMetKard[].testComplexType2.testKwantWrd',
                               'testComplexTypeMetKard[].testComplexType2.testStringField',
                               'testComplexTypeMetKard[].testKeuzelijst',
                               'testComplexTypeMetKard[].testKwantWrd',
                               'testComplexTypeMetKard[].testStringField',
                               'testDateField', 'testDateTimeField', 'testDecimalField',
                               'testDecimalFieldMetKard[]', 'testEenvoudigType', 'testEenvoudigTypeMetKard[]',
                               'testIntegerField', 'testIntegerFieldMetKard[]', 'testKeuzelijst',
                               'testKeuzelijstMetKard[]', 'testKwantWrd', 'testKwantWrdMetKard[]',
                               'testStringField', 'testStringFieldMetKard[]', 'testTimeField', 'theoretischeLevensduur',
                               'toestand\n']

    assert union_headers == union_columns

    csv_allcases_path.unlink()
    csv_another_path.unlink()
    csv_deprecated_path.unlink()


@pytest.mark.asyncio
async def test_subset_with_AllCasesTestClass_generic_csv_async():
    subset_tool = SubsetTemplateCreator()
    csv_path = current_dir / 'generic_OTL_AllCasesTestClass_async.csv'
    await subset_tool.generate_template_from_subset_async(subset_path=current_dir / 'OTL_AllCasesTestClass.db',
                                                          template_file_path=csv_path,
                                                          model_directory=model_directory_path)

    csv_allcases_path = csv_path.parent / csv_path.name.replace('.csv', '_onderdeel_AllCasesTestClass.csv')
    csv_another_path = csv_path.parent / csv_path.name.replace('.csv', '_onderdeel_AnotherTestClass.csv')
    csv_deprecated_path = csv_path.parent / csv_path.name.replace('.csv', '_onderdeel_DeprecatedTestClass.csv')


    assert csv_allcases_path.exists()

    with open(csv_allcases_path, 'r') as f:
        header_row = f.readline()
    header_row_list = header_row.split(';')

    union_headers = [header for header in header_row_list if header.startswith('testUnionType')]
    header_row_list = [header for header in header_row_list if not header.startswith('testUnionType')]

    assert header_row_list == ['typeURI', 'assetId.identificator', 'assetId.toegekendDoor', 'bestekPostNummer[]',
                               'datumOprichtingObject', 'geometry', 'isActief', 'notitie',
                               'standaardBestekPostNummer[]',
                               'testBooleanField', 'testComplexType.testBooleanField',
                               'testComplexType.testComplexType2.testKwantWrd',
                               'testComplexType.testComplexType2.testStringField',
                               'testComplexType.testComplexType2MetKard[].testKwantWrd',
                               'testComplexType.testComplexType2MetKard[].testStringField',
                               'testComplexType.testKeuzelijst',
                               'testComplexType.testKwantWrd',
                               'testComplexType.testKwantWrdMetKard[]',
                               'testComplexType.testStringField',
                               'testComplexType.testStringFieldMetKard[]',
                               'testComplexTypeMetKard[].testBooleanField',
                               'testComplexTypeMetKard[].testComplexType2.testKwantWrd',
                               'testComplexTypeMetKard[].testComplexType2.testStringField',
                               'testComplexTypeMetKard[].testKeuzelijst',
                               'testComplexTypeMetKard[].testKwantWrd',
                               'testComplexTypeMetKard[].testStringField',
                               'testDateField', 'testDateTimeField', 'testDecimalField',
                               'testDecimalFieldMetKard[]', 'testEenvoudigType', 'testEenvoudigTypeMetKard[]',
                               'testIntegerField', 'testIntegerFieldMetKard[]', 'testKeuzelijst',
                               'testKeuzelijstMetKard[]', 'testKwantWrd', 'testKwantWrdMetKard[]',
                               'testStringField', 'testStringFieldMetKard[]', 'testTimeField', 'theoretischeLevensduur',
                               'toestand\n']

    assert union_headers == union_columns

    csv_allcases_path.unlink()
    csv_another_path.unlink()
    csv_deprecated_path.unlink()


def test_subset_with_long_class_name_excel_generic():
    subset_tool = SubsetTemplateCreator()
    excel_path = current_dir / 'OTL_Telecom_appurtenance.xlsx'
    subset_tool.generate_template_from_subset(subset_path=current_dir / 'telecom_app.db',
                                              abbreviate_excel_sheettitles=True,
                                              template_file_path=excel_path)
    assert excel_path.exists()

    book = openpyxl.load_workbook(excel_path, read_only=True)
    header_row_list = []
    for sheet in book.worksheets:
        sheet_name = sheet.title
        if sheet_name != 'imp#TelecommunicationsAppurtena':
            continue
        for row in sheet.rows:
            header_row_list = [cell.value for cell in row]
            break
    book.close()

    assert header_row_list == ['typeURI','assetId.identificator','assetId.toegekendDoor','appurtenanceType',
                               'bestekPostNummer[]','datumOprichtingObject','geometry','isActief','notitie',
                               'opstelhoogte','standaardBestekPostNummer[]','theoretischeLevensduur','toestand']

    gc.collect()

    excel_path.unlink()
