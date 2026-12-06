from __future__ import annotations

from dataclasses import replace

import pytest

from excel_data_reader import (
    BodyPolicy,
    BodyPolicyMode,
    Confidence,
    Coordinate,
    DiscoveryCandidate,
    MatchSource,
    Rectangle,
    StopMarkerEvidence,
    TableMatch,
    TableQuery,
)


def test_coordinate_and_rectangle_a1_notation() -> None:
    assert Coordinate(7, 28).a1 == "AB7"
    assert Rectangle(2, 2, 4, 5).a1 == "B2:E4"
    assert Rectangle(2, 2, 2, 2).a1 == "B2"


@pytest.mark.parametrize(
    "bounds",
    [
        (0, 1, 1, 1),
        (2, 1, 1, 1),
        (1, 3, 1, 2),
    ],
)
def test_rectangle_rejects_invalid_bounds(bounds: tuple[int, int, int, int]) -> None:
    with pytest.raises(ValueError):
        Rectangle(*bounds)


def test_rectangle_containment() -> None:
    outer = Rectangle(1, 2, 10, 8)

    assert outer.contains_rectangle(Rectangle(2, 3, 9, 7))
    assert not outer.contains_rectangle(Rectangle(1, 1, 9, 7))


def test_body_policy_factories() -> None:
    assert BodyPolicy.until_blank_rows(3).blank_rows == 3
    assert BodyPolicy.last_populated().mode is BodyPolicyMode.LAST_POPULATED
    assert BodyPolicy.through_row(12).bottom_row == 12

    with pytest.raises(ValueError):
        BodyPolicy.until_blank_rows(0)


def test_stop_before_preserves_marker_text_and_freezes_columns() -> None:
    columns = ["a", "xFd"]
    policy = BodyPolicy.stop_before(" End_of_Table ", columns=columns)
    columns.append("B")

    assert policy.mode is BodyPolicyMode.STOP_BEFORE
    assert policy.marker == " End_of_Table "
    assert policy.marker_columns == ("A", "XFD")
    assert policy.marker_header is None


def test_stop_at_searches_all_columns_by_default() -> None:
    policy = BodyPolicy.stop_at("Section 2")

    assert policy.mode is BodyPolicyMode.STOP_AT
    assert policy.marker == "Section 2"
    assert policy.marker_columns is None
    assert policy.marker_header is None


@pytest.mark.parametrize(
    ("factory", "mode"),
    [
        (BodyPolicy.stop_before, BodyPolicyMode.STOP_BEFORE),
        (BodyPolicy.stop_at, BodyPolicyMode.STOP_AT),
    ],
)
def test_marker_policy_selects_a_logical_header(factory, mode: BodyPolicyMode) -> None:
    policy = factory("End", header="order id")

    assert policy.mode is mode
    assert policy.marker_header == "order id"
    assert policy.marker_columns is None


@pytest.mark.parametrize("header", [123, "", " _-\u00a0"])
def test_marker_header_requires_nonempty_normalized_text(header) -> None:
    with pytest.raises(ValueError, match="marker_header must be nonempty text after normalization"):
        BodyPolicy.stop_before("End", header=header)


def test_marker_policy_rejects_both_header_and_columns() -> None:
    with pytest.raises(ValueError, match="mutually exclusive"):
        BodyPolicy.stop_at("End", columns=("A",), header="order id")


@pytest.mark.parametrize(
    "policy",
    [BodyPolicy.until_blank_rows(), BodyPolicy.last_populated(), BodyPolicy.through_row(5)],
)
def test_marker_header_requires_a_marker_mode(policy: BodyPolicy) -> None:
    with pytest.raises(ValueError, match="require a marker body policy"):
        replace(policy, marker_header="order id")


@pytest.mark.parametrize("marker", [None, 123, "", " _-\u00a0"])
def test_marker_policy_requires_nonempty_normalized_text(marker) -> None:
    with pytest.raises((TypeError, ValueError)):
        BodyPolicy.stop_before(marker)


@pytest.mark.parametrize(
    "columns",
    [(), "AB", ("",), ("A1",), ("A", "a"), ("XFE",), ("AAAA",), ("ß",), (1,)],
)
def test_marker_policy_rejects_invalid_columns(columns) -> None:
    with pytest.raises((TypeError, ValueError)):
        BodyPolicy.stop_at("End", columns=columns)


def test_direct_marker_policy_validates_and_freezes_columns() -> None:
    policy = BodyPolicy(BodyPolicyMode.STOP_AT, 2, None, "End", ("aa",))

    assert policy.marker == "End"
    assert policy.marker_columns == ("AA",)


def test_marker_policy_mode_must_agree_with_boundary_arguments() -> None:
    with pytest.raises(ValueError):
        BodyPolicy(BodyPolicyMode.STOP_BEFORE)
    with pytest.raises(ValueError):
        BodyPolicy(BodyPolicyMode.STOP_AT, bottom_row=3, marker="End")
    with pytest.raises(ValueError):
        BodyPolicy(BodyPolicyMode.BLANK_ROWS, marker="End")
    with pytest.raises(ValueError):
        BodyPolicy(BodyPolicyMode.LAST_POPULATED, marker_columns=("A",))


def test_discovery_results_keep_optional_stop_marker_evidence() -> None:
    bounds = Rectangle(1, 1, 5, 2)
    match = TableMatch("Sales", bounds, (), 2, 5, MatchSource.HEADER, Confidence.HIGH)
    candidate = DiscoveryCandidate("Sales", MatchSource.HEADER, 1, bounds, (), 1, True)
    evidence = StopMarkerEvidence(Coordinate(6, 4), " End_of_Table ")

    assert match.stop_marker is None
    assert candidate.stop_marker is None
    assert replace(match, stop_marker=evidence).stop_marker is evidence
    assert replace(candidate, stop_marker=evidence).stop_marker is evidence
    assert (evidence.coordinate.a1, evidence.raw_text) == ("D6", " End_of_Table ")


def test_table_query_freezes_input_collections() -> None:
    aliases = {"id": ["client id"]}
    query = TableQuery(["id"], aliases=aliases)
    aliases["id"].append("account id")

    assert query.required_headers == ("id",)
    assert query.aliases["id"] == ("client id",)
