import unittest

from vector_search.ids import point_id


class VectorSearchTests(unittest.TestCase):
    def test_point_id_is_stable_and_unique(self):
        self.assertEqual(point_id("person_123"), point_id("person_123"))
        self.assertNotEqual(point_id("person_123"), point_id("person_456"))

    def test_point_id_is_uuid(self):
        value = point_id("event_123")
        self.assertEqual(len(value), 36)
        self.assertEqual(value.count("-"), 4)


if __name__ == "__main__":
    unittest.main()
