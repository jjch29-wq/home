from math import asin, cos, isclose, radians, sin, tan
import unittest

from viewer import Beamset, SideMount, Viewer, WedgeProfile, face_signature, probe_rays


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


if __name__ == "__main__":
    unittest.main()
