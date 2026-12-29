"""Alignment guides, equal gaps, equal sizes and connection points."""

import pytest

from hms_office.common.snapping import (
    Page,
    along_axis,
    nearest_line,
    nearest_point,
    resized,
    side_points,
    snap_move,
    snap_resize,
)

PAGE = Page((0.0, 0.0, 960.0, 540.0))


def test_edges_and_centres_of_other_objects_catch():
    other = (100.0, 100.0, 200.0, 50.0)
    rect, guides = snap_move((103.0, 300.0, 80.0, 40.0), [other], tol=6.0)
    assert rect[:2] == (100.0, 300.0)
    assert [(g.orient, g.pos, g.start, g.end) for g in guides] == [("v", 100.0, 100.0, 340.0)]
    rect, guides = snap_move((158.0, 300.0, 80.0, 40.0), [other], tol=6.0)
    assert rect[0] == 160.0 and guides[0].kind == "center"
    rect, guides = snap_move((120.0, 300.0, 80.0, 40.0), [other], tol=6.0)
    assert rect == (120.0, 300.0, 80.0, 40.0) and not guides


def test_page_centre_edges_and_lines():
    rect, guides = snap_move((432.0, 3.0, 100.0, 40.0), [], tol=6.0, page=PAGE)
    assert rect[:2] == (430.0, 0.0)
    assert {(g.orient, g.pos) for g in guides} == {("v", 480.0), ("h", 0.0)}
    rect, _ = snap_move((52.0, 200.0, 100.0, 40.0), [], tol=6.0, page=Page((0, 0, 960, 540), lines_x=[50.0]))
    assert rect[0] == 50.0


def test_equal_gaps():
    a, b = (0.0, 0.0, 50.0, 50.0), (80.0, 0.0, 50.0, 50.0)
    rect, guides = snap_move((157.0, 9.0, 40.0, 30.0), [a, b], tol=5.0)
    assert rect[0] == 160.0
    assert sorted((g.start, g.end) for g in guides if g.kind == "gap") == [(50.0, 80.0), (130.0, 160.0)]
    far = (200.0, 0.0, 50.0, 50.0)
    rect, guides = snap_move((103.0, 9.0, 40.0, 30.0), [a, far], tol=5.0)
    assert rect[0] == 105.0 and any(g.kind == "gap" for g in guides)


def test_resize_to_an_edge_and_to_an_equal_size():
    other = (300.0, 0.0, 120.0, 60.0)
    rect, guides = snap_resize((100.0, 200.0, 197.0, 40.0), "e", [other], tol=5.0)
    assert rect == (100.0, 200.0, 200.0, 40.0) and guides[0].orient == "v"
    rect, guides = snap_resize((0.0, 200.0, 118.0, 40.0), "e", [other], tol=5.0)
    assert rect[2] == 120.0 and {g.kind for g in guides} == {"size"}
    rect, _ = snap_resize((97.0, 200.0, 100.0, 50.0), "nw", [(95.0, 0.0, 10.0, 10.0)], tol=5.0, ratio=2.0)
    assert rect[0] == 95.0 and rect[2] / rect[3] == pytest.approx(2.0) and rect[1] + rect[3] == 250.0


def test_resizing_by_hand():
    start = (10.0, 10.0, 200.0, 100.0)
    assert resized(start, "e", 20.0, 99.0) == (10.0, 10.0, 220.0, 100.0)
    assert resized(start, "nw", 20.0, 10.0) == (30.0, 20.0, 180.0, 90.0)
    x, y, w, h = resized(start, "nw", 20.0, 0.0, keep_ratio=True)
    assert w / h == pytest.approx(2.0) and (x + w, y + h) == pytest.approx((210.0, 110.0))
    assert resized(start, "e", 20.0, 0.0, from_center=True) == (-10.0, 10.0, 240.0, 100.0)
    assert resized(start, "w", 500.0, 0.0, min_w=24.0) == (186.0, 10.0, 24.0, 100.0)


def test_small_helpers():
    assert along_axis(5.0, -9.0) == (0.0, -9.0)
    assert nearest_line(12.0, [0.0, 10.0, 20.0], 3.0) == 10.0 and nearest_line(15.0, [0.0], 3.0) is None
    points = side_points((0.0, 0.0, 100.0, 50.0))
    assert points == [(50.0, 0.0), (0.0, 25.0), (50.0, 50.0), (100.0, 25.0)]
    assert nearest_point((97.0, 26.0), [("a", points)], 8.0) == ("a", 3, (100.0, 25.0))
    turned = side_points((0.0, 0.0, 100.0, 50.0), 90.0)
    assert turned[0] == pytest.approx((75.0, 25.0))
