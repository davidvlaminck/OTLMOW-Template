from pathlib import Path
from types import SimpleNamespace
from unittest.mock import Mock, call, patch, sentinel

import pytest
from otlmow_template import AanlevertemplateGenerator as GeneratorModule

MODEL = Path(__file__).parents[1] / 'TestModel'
BETROKKENE = 'https://wegenenverkeer.data.vlaanderen.be/ns/onderdeel#HeeftBetrokkene'


def asset(uri, identifier):
    return SimpleNamespace(typeURI=uri, assetId=SimpleNamespace(identificator=identifier))


def relation(source, target, direction='Forward', uri='Voedt'):
    return SimpleNamespace(bron_uri=source, doel_uri=target, richting=direction, objectUri=uri)


def append(objects, relations_by_uri):
    collector = Mock(spec=['find_all_concrete_relations'])
    collector.find_all_concrete_relations.side_effect = lambda *, objectUri: relations_by_uri[objectUri]
    GeneratorModule.AanlevertemplateGenerator().append_relations_to_objects(
        objects, collector, list(relations_by_uri), MODEL
    )
    assert collector.find_all_concrete_relations.call_args_list == [call(objectUri=uri) for uri in relations_by_uri]


def test_pairs_by_position_within_each_class_and_keeps_original_objects():
    first, second = asset('A', '3'), asset('A', '4')
    left, right = asset('B', '1'), asset('B', '2')
    objects = [first, left, right, second]

    resolve_type = patch.object(GeneratorModule, 'dynamic_create_type_from_uri', return_value=sentinel.voedt)
    create_link = patch.object(GeneratorModule, 'create_relation', side_effect=[sentinel.one, sentinel.two])
    with resolve_type as resolve, create_link as create:
        append(objects, {'A': [relation('A', 'B')]})

    resolve.assert_called_with(class_uri='Voedt', model_directory=MODEL)
    assert create.call_args_list == [
        call(relation_type=sentinel.voedt, source=first, target=left, model_directory=MODEL),
        call(relation_type=sentinel.voedt, source=second, target=right, model_directory=MODEL),
    ]
    assert objects == [first, left, right, second, sentinel.one, sentinel.two]


@pytest.mark.parametrize('extra_uri', ['A', 'B'])
def test_only_pairs_objects_with_a_matching_position(extra_uri):
    source, target, extra = asset('A', '1'), asset('B', '2'), asset(extra_uri, '3')
    objects = [source, target, extra]

    resolve_type = patch.object(GeneratorModule, 'dynamic_create_type_from_uri', return_value=sentinel.voedt)
    with resolve_type, patch.object(GeneratorModule, 'create_relation', return_value=sentinel.link) as create:
        append(objects, {'A': [relation('A', 'B')]})

    create.assert_called_once_with(relation_type=sentinel.voedt, source=source, target=target, model_directory=MODEL)
    assert objects == [source, target, extra, sentinel.link]


def test_skips_incoming_relations_and_missing_targets():
    source, target = asset('A', '1'), asset('B', '2')
    objects = [source, target]

    with patch.object(GeneratorModule, 'dynamic_create_type_from_uri') as resolve:
        append(objects, {'A': [relation('B', 'A'), relation('A', 'C')]})

    resolve.assert_not_called()
    assert objects == [source, target]


def test_unspecified_relation_is_only_added_in_one_direction():
    high, low = asset('A', '2'), asset('B', '1')
    objects = [high, low]
    relations_by_uri = {
        'A': [relation('A', 'B', 'Unspecified')],
        'B': [relation('B', 'A', 'Unspecified')],
    }

    resolve_type = patch.object(GeneratorModule, 'dynamic_create_type_from_uri', return_value=sentinel.relation_type)
    with resolve_type, patch.object(GeneratorModule, 'create_relation', return_value=sentinel.link) as create:
        append(objects, relations_by_uri)

    create.assert_called_once_with(relation_type=sentinel.relation_type, source=low, target=high, model_directory=MODEL)
    assert objects == [high, low, sentinel.link]


def test_heeft_betrokkene_uses_toezichter_role():
    source, agent = asset('A', '1'), SimpleNamespace(typeURI='Agent')
    objects = [source, agent]

    with patch.object(GeneratorModule, 'create_betrokkenerelation', return_value=sentinel.link) as create:
        append(objects, {'A': [relation('A', 'Agent', uri=BETROKKENE)]})

    create.assert_called_once_with(rol='toezichter', source=source, target=agent, model_directory=MODEL)
    assert objects == [source, agent, sentinel.link]
