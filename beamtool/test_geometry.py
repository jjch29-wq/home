from dataclasses import asdict
from math import asin, cos, hypot, isclose, radians, sin, tan
import json
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import Mock, patch

from viewer import Beamset, Drawing, PlateOutline, SideMount, Viewer, WEDGE_FRONT, WedgeProfile, beamtool_workspace_project, face_signature, probe_rays, t_section
from viewer import A27_DNCR_WEDGE, A27_FD15_WEDGE, A27_FLAT_PRESETS, a27_transverse_axes, valid_element_origin


class PlateOutlineTests(unittest.TestCase):
    def test_accepts_a_beveled_end_that_meets_the_bottom(self):
        thickness = 14.9785407725
        shoulder = 300.3135483870968
        tip = 310.5418695652174
        points = ((0, -thickness), (shoulder, -thickness), (tip, 0), (0, 0))
        for direction in (1, -1):
            with self.subTest(direction=direction):
                outline = PlateOutline.from_polygon([(direction * x, y) for x, y in points])
                self.assertEqual(outline.height(outline.top, direction * tip), 0)
                self.assertEqual(outline.maximum_thickness, thickness)

    def test_rejects_intersecting_top_and_bottom(self):
        with self.assertRaisesRegex(ValueError, "교차"):
            PlateOutline.from_polygon(((0, 0), (8, 12), (10, 0), (0, 10)))


class ButtJointTests(unittest.TestCase):
    def test_filled_butt_uses_cap_boundaries_for_rays(self):
        joint = PlateOutline(((-70, 0), (-8, 0), (0, 8)),
                             ((-70, 20), (-8, 20), (0, 12)), butt_gap=2)
        filled = joint.filled_butt_joint(2, 3)
        self.assertEqual(PlateOutline.height(filled.top, 0), -2)
        self.assertEqual(PlateOutline.height(filled.bottom, 0), 23)
        flush = joint.filled_butt_joint(0, 0)
        self.assertEqual(PlateOutline.height(flush.top, 0), 0)
        self.assertEqual(PlateOutline.height(flush.bottom, 0), 20)

        beamsets = [Beamset(65, 65, use_refraction=False)]
        _, open_path = next(probe_rays(-24, 1, "PA", "blue", 20, 0, 71, beamsets=beamsets, outline=joint))
        _, filled_path = next(probe_rays(-24, 1, "PA", "blue", 20, 0, 71, beamsets=beamsets, outline=filled))
        self.assertLess(max(x for x, _ in open_path), 0)
        self.assertGreater(max(x for x, _ in filled_path), 0)

    def test_mirrors_bevel_with_root_gap_for_either_edge(self):
        top = ((-60, 0), (-48, -8), (40, -8), (50, 0))
        bottom = ((-60, 0), (-48, 5), (40, 5), (50, 0))
        for edge in ("left", "right"):
            with self.subTest(edge=edge):
                left, right = PlateOutline(top, bottom, butt_gap=3, butt_edge=edge).members()
                self.assertEqual(left.top[-1], (-1.5, 0))
                self.assertEqual(right.top[0], (1.5, 0))
                self.assertEqual(right.top, tuple((-x, y) for x, y in reversed(left.top)))
                self.assertEqual(right.bottom, tuple((-x, y) for x, y in reversed(left.bottom)))


class SideMountTests(unittest.TestCase):
    def test_follows_translated_and_rebeveled_member(self):
        corners = ((0, -140), (10, -140), (10, -2), (0, -2))
        face = Viewer.beveled_corners(corners, 2, 10, 17)[:-1]
        mount = SideMount.attach(face, 10, -45, 1, -1, -140, -19, "member")
        edited = Viewer.beveled_corners(corners, 2, 10, 25)[:-1]
        translated = tuple((x + 18, y + 12) for x, y in edited)

        followed = mount.follow(translated, 69)

        self.assertEqual((followed.x, followed.depth, followed.source_id), (28, -33, "member"))
        self.assertEqual(face_signature(followed.vertices()), face_signature(translated))
        self.assertEqual(followed.station, 95)
        self.assertIsNone(followed.follow(((0, 0), (10, 0), (10, 40), (0, 40)), 69))


class FlatPlateRayTests(unittest.TestCase):
    def test_direct_mode_stops_at_first_backwall_for_ut_and_pa(self):
        for kind in ("일반 UT", "PA"):
            with self.subTest(kind=kind):
                args = (-40, 1, kind, "blue", 15, 0, 155)
                beamsets = [Beamset(55, 55, use_refraction=False, ut_skip=1.25)]
                _, reflected = next(probe_rays(*args, beamsets=beamsets))
                _, direct = next(probe_rays(*args, beamsets=beamsets, direct_only=True))
                self.assertGreater(len(reflected), 3)
                self.assertEqual(direct, reflected[:3])
                self.assertEqual(direct[-1][1], 15)

    def test_beamtool_wedge_dimensions_and_reversed_aperture(self):
        wedge = WedgeProfile(length=68.6, height=43, angle=36, first_element_x=58.6, first_element_z=11)
        theta = 55.4838709677419
        thickness = 15.8555933318071
        _, (source, entry, bounce, _) = next(probe_rays(
            -29, 1, "PA", "magenta", thickness, .095, 162.48767, pitch=.6, element_count=64,
            beamsets=[Beamset(theta, theta, first_element=5)], wedge=wedge, reverse_elements=True,
        ))
        array_distance = (63 - (4 + 15.5)) * .6
        expected_x = -20 - 58.6 + array_distance * cos(radians(36))
        expected_height = 11 + array_distance * sin(radians(36))
        incidence = asin(2.4 / 3.24 * sin(radians(theta)))
        self.assertAlmostEqual(source[0], expected_x)
        self.assertAlmostEqual(source[1], -expected_height)
        self.assertAlmostEqual(entry[0], expected_x + expected_height * tan(incidence))
        self.assertAlmostEqual(bounce[0] - entry[0], thickness * tan(radians(theta)))

    def test_a2_model_entry_backwall_and_surface_return(self):
        thickness = 15.87
        wedge_speed, steel_shear_speed = 2.4, 3.24
        angle = radians(55)
        profile = WedgeProfile(length=69, height=43, angle=36)
        _, (source, entry, bounce, exit_point) = next(probe_rays(
            -45, 1, "PA", "magenta", thickness, 0, 155,
            beamsets=[Beamset(55, 55)], element_count=64, wedge=profile,
            wedge_speed=wedge_speed, part_speed=steel_shear_speed,
        ))
        incident = asin(wedge_speed / steel_shear_speed * sin(angle))
        leg_x = thickness * tan(angle)
        self.assertTrue(isclose(entry[0], source[0] - source[1] * tan(incident)))
        self.assertTrue(isclose(bounce[0] - entry[0], leg_x))
        self.assertTrue(isclose(exit_point[0] - bounce[0], leg_x))
        self.assertEqual((entry[1], bounce[1], exit_point[1]), (0, thickness, 0))


class BeamToolImportTests(unittest.TestCase):
    def test_imports_dual_probe_ebwk_and_cap_overlaps(self):
        xml = """<Workspace Version="8" SchemaVersion="103" BuildVersion="8.1.7.104" Project="A10 10T">
  <Piece PieceMode="0" Thickness="10.00388" Length="200" Width="100" IndexOffset="0" HAZWidth="5"
         MaterialName="Steel 1020" Velocity="5.89" VelocityShear="3.24" ReflectCap="0">
    <WeldGeometry>
      <UpperFill Angle="30" />
      <Root Height="2" GapWidth="2" />
      <TopCap Height="2" Overlap="5" />
      <BottomCap Height="2" Overlap="5" />
    </WeldGeometry>
  </Piece>
  <Probe Type="PA" Label="PA Probe" FrontPosition="15.51724" SidePosition="0" DisplayOnDrawing="1" Mirrored="1">
    <Wedge PartNumber="SA10-N55S 5L16" Width="23" Velocity="2.33" X="20.33" Xt="2.69" Z="6.95" Height="14.22" Angle="36.1" />
    <Transducer PartNumber="5L16-A10" Frequency="5" TotalElements="16" ElementPitch="0.6" ElementWidth="0.6" ElementPassiveWidth="10" />
    <Beamset StartElement="1" ApertureElements="16" NumBeams="31" AngleMin="40" AngleMax="70" FocusLength="5" GateStart="5" GateLength="5" />
  </Probe>
  <Probe Type="PA" Label="PA Probe" FrontPosition="-15.51724" SidePosition="0" DisplayOnDrawing="1" Mirrored="0">
    <Wedge PartNumber="SA10-N55S 5L16" Width="23" Velocity="2.33" X="20.33" Xt="2.69" Z="6.95" Height="14.22" Angle="36.1" />
    <Transducer PartNumber="5L16-A10" Frequency="5" TotalElements="16" ElementPitch="0.6" ElementWidth="0.6" ElementPassiveWidth="10" />
    <Beamset StartElement="1" ApertureElements="16" NumBeams="31" AngleMin="40" AngleMax="70" FocusLength="5" GateStart="5" GateLength="5" />
  </Probe>
</Workspace>"""
        with TemporaryDirectory() as tmp:
            path = Path(tmp) / "sample.ebwk"
            path.write_text(xml, encoding="utf-8")
            project = beamtool_workspace_project(path)

        self.assertEqual(project["cap_overlaps"], (5.0, 5.0))
        self.assertEqual(project["weld"], (5.0, 30.0, 2.0, 2.0, 2.0, 2.0))
        self.assertEqual(len(project["probes"]), 2)
        right, left = project["probes"]
        self.assertAlmostEqual(right["position"], 15.51724 + WEDGE_FRONT)
        self.assertAlmostEqual(left["position"], -15.51724 - WEDGE_FRONT)
        self.assertEqual(right["label"], "PA Probe (우측)")
        self.assertEqual(left["label"], "PA Probe (좌측)")
        self.assertTrue(left["hardware"]["use_element_origin"])
        self.assertEqual(left["beamsets"][0], Beamset(40.0, 70.0, 1.0, first_element=1, aperture=16,
                                                    beam_count=31, focus_length=5, gate_start=5, gate_length=5))

        specimen = ("평판", 100., 10., "Steel 1020", 5.89, 3.24, project["weld"])
        context = (specimen, -24., 22., 1, 0, 60., (-27., 0.), (-9.7, 10.),
                   repr(left["beamsets"][0]), "SA10-N55S 5L16", False)
        verification = dict(rescan="같은 위치에서 재현", related="M2", reference="시험편 비교",
                            opinion="반대측 재확인 필요")
        project["measured_echoes"] = [dict(probe=1, context=context, number=1, basis="표시 깊이 (mm)",
                                          value=8.37, amplitude=50, verification=verification)]
        decoded = Viewer.decode_project(json.loads(json.dumps(project, default=asdict)))
        saved_probe, saved_context, record = decoded["measured_echoes"][0]
        self.assertEqual((saved_probe, saved_context), (1, context))
        self.assertEqual(record["verification"], verification)
        self.assertEqual(record["depth"], 8.37)

    def test_decode_project_defaults_missing_cap_overlaps(self):
        xml = """<Workspace Version="8"><Piece Thickness="10" Length="200" Width="100" MaterialName="Steel 1020" Velocity="5.89" VelocityShear="3.24" /></Workspace>"""
        with TemporaryDirectory() as tmp:
            path = Path(tmp) / "minimal.ebwk"
            path.write_text(xml, encoding="utf-8")
            project = beamtool_workspace_project(path)
        project.pop("cap_overlaps")
        decoded = Viewer.decode_project(project)
        self.assertEqual(decoded["cap_overlaps"], (2.0, 2.0))

    def test_a27_transverse_projection_is_symmetric_and_angle_dependent(self):
        left, right, crossing = a27_transverse_axes(55, 10, 25, 2.33, 5.72, A27_DNCR_WEDGE)
        self.assertEqual(right, tuple((-x, y) for x, y in left))
        self.assertLess(left[0][0], left[1][0])
        self.assertAlmostEqual(left[1][0] + (left[2][0] - left[1][0]) * crossing / 25, 0)
        self.assertLess(a27_transverse_axes(79, 10, 25, 2.33, 5.72, A27_DNCR_WEDGE)[2], crossing)
        self.assertIsNone(a27_transverse_axes(0, 10, 25, 2.33, 5.72, A27_DNCR_WEDGE))
        self.assertLess(a27_transverse_axes(55, 10, 25, 2.33, 5.72, A27_FD15_WEDGE)[2], crossing)
        for preset in A27_FLAT_PRESETS.values():
            self.assertTrue(valid_element_origin(preset))

    def test_t_section_round_trips_asymmetric_geometry_and_mount(self):
        xml = """<Workspace Version="8"><Piece Thickness="20" Length="200" Width="100" /></Workspace>"""
        with TemporaryDirectory() as tmp:
            path = Path(tmp) / "minimal.ebwk"
            path.write_text(xml, encoding="utf-8")
            project = beamtool_workspace_project(path)
        dimensions = (20, 65, 8, 1, 8, 25, 2, 10, 30, 3)
        project["piece"].update(piece_shape="T형", t_dimensions=dimensions)
        decoded = Viewer.decode_project(json.loads(json.dumps(project)))
        self.assertEqual(decoded["piece"]["t_dimensions"], dimensions)
        self.assertFalse(decoded["piece"]["t_full_penetration"])
        project["piece"]["t_full_penetration"] = True
        self.assertTrue(Viewer.decode_project(json.loads(json.dumps(project)))["piece"]["t_full_penetration"])
        plate, upright, weld = t_section(200, 20, decoded["piece"]["t_dimensions"])
        self.assertEqual(plate[0], (-100, 0))
        self.assertEqual(upright[0], (-2, -66))
        self.assertEqual(weld[0], (-2, 0))
        self.assertEqual(weld[-1], (18, 0))
        mount = SideMount.attach(upright, -2, -15, 1, 1, -66, -9, "t-section-upright")
        self.assertEqual(mount.source_id, "t-section-upright")
        project["piece"]["t_dimensions"] = (*dimensions[:2], 99, *dimensions[3:])
        with self.assertRaises(ValueError):
            Viewer.decode_project(project)

    def test_t_section_full_penetration_extends_bevels_across_thickness(self):
        for left_height, left_angle, right_height, right_angle, root_x in (
            (10, 45, 0, 0, 10), (0, 0, 10, 45, -10), (8, 45, 12, 45, -2),
        ):
            with self.subTest(root_x=root_x):
                dimensions = (20, 50, 0, 0, left_height, left_angle, 0, right_height, right_angle, 0)
                _, upright, weld = t_section(200, 20, dimensions, full_penetration=True)
                roots = [(x, y) for x, y in upright if y == 0]
                self.assertEqual(len(roots), 1)
                self.assertAlmostEqual(roots[0][0], root_x)
                self.assertIn(roots[0], weld)

    def test_t_section_back_reinforcement_preserves_straight_upright_face(self):
        dimensions = (20, 50, 0, 0, 10, 45, 2, 0, 0, 4)
        _, upright, weld = t_section(200, 20, dimensions, full_penetration=True)
        self.assertEqual([p for p in upright if p[0] == 10], [(10, -50), (10, 0)])
        self.assertIn((10, -4), weld)
        self.assertEqual(weld[0][0], -10)
        self.assertEqual(weld[0][1], 0)
        self.assertAlmostEqual(min(x for x, _ in weld), -11)
        self.assertEqual(weld[16], upright[-1])
        self.assertEqual(weld[-1], (14, 0))
        _, _, bare = t_section(200, 20, (*dimensions[:-1], 0), full_penetration=True)
        self.assertEqual(bare[-1], (10, 0))

    def test_scene_defect_depth_shifts_both_endpoints(self):
        viewer = Viewer.__new__(Viewer)
        viewer.scene = Mock()
        viewer.scene_annotation_projection = (10, 20, 2, 0, 0, -1, 3)
        viewer.paint_annotation(viewer.scene, ("결함선", (0, 0), (5, 0), "4:8"), "#0f4c81", ())
        viewer.scene.create_line.assert_called_once_with(
            10, 44, 20, 44, fill="#dc2626", width=4, tags=(), dash=())
        viewer.scene.create_text.assert_not_called()

    def test_defect_endpoint_uses_measured_length_and_clicked_direction(self):
        viewer = Viewer.__new__(Viewer)
        viewer.root = None
        with patch("viewer.simpledialog.askfloat", return_value=27):
            x, z = viewer.ask_defect_endpoint((10, 20), (34, 52))
        self.assertAlmostEqual(x, 26.2)
        self.assertAlmostEqual(z, 41.6)

    def test_dimension_endpoint_uses_exact_entered_length(self):
        viewer = Viewer.__new__(Viewer)
        viewer.root = None
        with patch("viewer.simpledialog.askfloat", return_value=24):
            x, z = viewer.ask_dimension_endpoint((10, 20), (34, 52))
        self.assertAlmostEqual(hypot(x - 10, z - 20), 24)

    def test_nearby_dimension_resizes_defect_from_its_start(self):
        defect = Drawing(("결함선", (2, 3), (22, 3), "4:8"))
        notes = [defect]
        index = Viewer.nearby_defect(notes, (2, 6), (12, 6))
        self.assertEqual(index, 0)
        resized = Viewer.resized_defect(defect, 10)
        self.assertEqual(resized[1:3], ((2, 3), (12, 3)))
        self.assertEqual(resized.uid, defect.uid)

    def test_dimension_finds_parallel_defect_at_drawing_offset(self):
        defect = Drawing(("결함선", (2, 3), (42, 3), "4:8"))
        self.assertEqual(Viewer.nearby_defect([defect], (2, 28), (25, 28)), 0)

    def test_dimension_link_finds_defect_by_identity(self):
        defect = Drawing(("결함선", (0, 0), (10, 0), "3:5"))
        other = Drawing(("결함선", (0, 20), (10, 20), "3:5"))
        self.assertEqual(Viewer.linked_defect([other, defect], f"defect:{defect.uid}"), 1)

    def test_render_syncs_single_defect_to_unlinked_dimension(self):
        viewer = Viewer.__new__(Viewer)
        canvas = Mock()
        defect = Drawing(("결함선", (2, 3), (42, 3), "4:8"))
        dimension = Drawing(("거리 치수", (100, 80), (112, 80), ""))
        viewer.annotations = {canvas: [defect, dimension]}
        viewer.sync_dimensioned_defects(canvas)
        self.assertEqual(viewer.annotations[canvas][0][1:3], ((2, 3), (14, 3)))
        self.assertEqual(viewer.annotations[canvas][1][3], f"defect:{defect.uid}")

    def test_linked_scene_dimension_uses_defect_depth(self):
        viewer = Viewer.__new__(Viewer)
        viewer.scene = Mock()
        viewer.scene_annotation_projection = (10, 20, 2, 0, 0, -1, 3)
        defect = Drawing(("결함선", (0, 0), (5, 0), "4:8"))
        dimension = Drawing(("거리 치수", (0, 2), (5, 2), f"defect:{defect.uid}"))
        viewer.annotations = {viewer.scene: [defect, dimension]}
        viewer.paint_annotation(viewer.scene, dimension, "#0f4c81", ())
        viewer.scene.create_line.assert_called_once_with(
            10, 42, 20, 42, fill="#0f4c81", width=2, arrow="both", tags=())
        self.assertEqual(viewer.scene.create_text.call_args.args[:2], (15, 35))

    def test_project_preserves_scene_annotations(self):
        with TemporaryDirectory() as tmp:
            path = Path(tmp) / "minimal.ebwk"
            path.write_text('<Workspace Version="8"/>', encoding="utf-8")
            project = beamtool_workspace_project(path)

        self.assertEqual(project.pop("scene"), [])
        self.assertEqual(Viewer.decode_project(project)["scene"], [])
        annotations = [
            ("결함선", (0, 15), (0, 30), "5.5"),
            ("결함선", (0, 15), (0, 30), "5.5:8.0"),
            ("문자", (4, 15), (4, 15), "결함 1"),
            ("거리 치수", (8, 15), (8, 30), ""),
        ]
        project["scene"] = annotations
        decoded = Viewer.decode_project(json.loads(json.dumps(project)))
        self.assertEqual(decoded["scene"], annotations)

    def test_access_range_migration_preserves_legacy_exclusions(self):
        xml = """<Workspace Version="8"><Piece Thickness="10" Length="200" Width="100"
                  MaterialName="Steel 1020" Velocity="5.89" VelocityShear="3.24" /></Workspace>"""
        with TemporaryDirectory() as tmp:
            path = Path(tmp) / "minimal.ebwk"
            path.write_text(xml, encoding="utf-8")
            project = beamtool_workspace_project(path)

        self.assertEqual(project["version"], 2)
        self.assertEqual(Viewer.decode_project(project)["piece"]["direct_access"], (None, None))
        for version, access, expected in (
            (1, [None, [10, 20]], ("blocked", (10, 20))),
            (1, ["blocked", None], ("blocked", "blocked")),
            (2, [None, "blocked"], (None, "blocked")),
            (2, [[-40, -10], None], ((-40, -10), None)),
        ):
            with self.subTest(version=version, access=access):
                serialized = dict(project, version=version, piece=dict(project["piece"], direct_access=access))
                decoded = Viewer.decode_project(json.loads(json.dumps(serialized)))
                self.assertEqual(decoded["version"], 2)
                self.assertEqual(decoded["piece"]["direct_access"], expected)


if __name__ == "__main__":
    unittest.main()
