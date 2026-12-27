from pathlib import Path

from otlmow_model.OtlmowModel.Classes.Agent import Agent
from otlmow_model.OtlmowModel.Classes.Installatie.Slagboom import Slagboom
from otlmow_model.OtlmowModel.Classes.Onderdeel.Bevestiging import Bevestiging
from otlmow_model.OtlmowModel.Classes.Onderdeel.HeeftBetrokkene import HeeftBetrokkene
from otlmow_model.OtlmowModel.Classes.Onderdeel.HoortBij import HoortBij
from otlmow_model.OtlmowModel.Classes.Onderdeel.Slagboomarm import Slagboomarm
from otlmow_model.OtlmowModel.Classes.Onderdeel.SlagboomarmVerlichting import SlagboomarmVerlichting
from otlmow_model.OtlmowModel.Classes.Onderdeel.Wegkantkast import Wegkantkast
from otlmow_template.SubsetTemplateCreator import SubsetTemplateCreator


def _append(objects, subset, *classes):
    collector = SubsetTemplateCreator._load_collector_from_subset_path(Path(__file__).with_name(subset))
    SubsetTemplateCreator.append_relations_to_objects(
        otl_objects=objects, collector=collector, class_uris_filter=[cls.typeURI for cls in classes],
        model_directory=None,
    )


def test_directed_relations_pair_rows_and_skip_incoming_relations():
    arms = [Slagboomarm(), Slagboomarm()]
    barriers = [Slagboom(), Slagboom()]
    for i, arm in enumerate(arms):
        arm.assetId.identificator = f'arm-{i}'
        barriers[i].assetId.identificator = f'barrier-{i}'
    objects = [*arms, *barriers]

    _append(objects, 'voorbeeld-slagboom.db', Slagboomarm, Slagboom)

    assert objects[:4] == [*arms, *barriers]
    assert [r.typeURI for r in objects[4:]] == [HoortBij.typeURI, HoortBij.typeURI]
    assert [(r.bronAssetId.identificator, r.doelAssetId.identificator) for r in objects[4:]] == [
        ('arm-0', 'barrier-0'), ('arm-1', 'barrier-1'),
    ]


def test_unspecified_direction_appends_only_one_relation():
    arm = Slagboomarm()
    arm.assetId.identificator = 'b'
    light = SlagboomarmVerlichting()
    light.assetId.identificator = 'a'
    objects = [arm, light]

    _append(objects, 'voorbeeld-slagboom.db', Slagboomarm, SlagboomarmVerlichting)

    (relation,) = objects[2:]
    assert relation.typeURI == Bevestiging.typeURI
    assert relation.bronAssetId.identificator == 'a'
    assert relation.doelAssetId.identificator == 'b'


def test_missing_target_leaves_objects_unchanged():
    arm = Slagboomarm()
    objects = [arm]

    _append(objects, 'voorbeeld-slagboom.db', Slagboomarm)

    assert objects == [arm]


def test_shorter_target_list_keeps_only_complete_pairs():
    first, second = Slagboomarm(), Slagboomarm()
    first.assetId.identificator = 'first'
    second.assetId.identificator = 'second'
    barrier = Slagboom()
    barrier.assetId.identificator = 'barrier'
    objects = [first, second, barrier]

    _append(objects, 'voorbeeld-slagboom.db', Slagboomarm)

    (relation,) = objects[3:]
    assert relation.bronAssetId.identificator == 'first'
    assert relation.doelAssetId.identificator == 'barrier'


def test_heeft_betrokkene_sets_agent_and_role():
    cabinet = Wegkantkast()
    cabinet.assetId.identificator = 'cabinet'
    agent = Agent()
    agent.agentId.identificator = 'agent'
    objects = [cabinet, agent]

    _append(objects, 'Kast_Agent.db', Wegkantkast)

    (relation,) = objects[2:]
    assert relation.typeURI == HeeftBetrokkene.typeURI
    assert relation.bronAssetId.identificator == 'cabinet'
    assert relation.doelAssetId.identificator == 'agent'
    assert relation.rol == 'toezichter'
