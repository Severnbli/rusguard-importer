import unittest

from sheets import Entry, MODE_ACCESS, MODE_ADD, MODE_NEW, transfer_entries


class WorkspaceTransferTests(unittest.TestCase):
    def setUp(self):
        self.original = Entry(fullname="Иванов Иван", employee_id="1", keys="123",
                              fullname_original="Иванов Иван", current_keys=[123])
        self.edited = Entry(fullname="Иванов Иван Иванович", employee_id="1", keys="456",
                            fullname_original="Иванов Иван", current_keys=[123], photo=b"photo")
        self.other = Entry(fullname="Петров Пётр", employee_id="2", keys="256")

    def test_append_skips_existing_id_even_after_rename(self):
        result = transfer_entries([self.original], [self.edited, self.other], MODE_ACCESS,
                                  "dec", "dec", "append")
        self.assertEqual(result, [self.original, self.other])
        self.assertIsNot(result[1], self.other)

    def test_replace_copies_selected_profiles_and_converts_keys(self):
        result = transfer_entries([self.original], [self.edited], MODE_ACCESS,
                                  "dec", "hex_rev", "replace")
        self.assertEqual(len(result), 1)
        copied = result[0]
        self.assertEqual(copied.keys, "C801")
        self.assertEqual(copied.employee_id, "1")
        self.assertEqual(copied.photo, b"photo")
        copied.current_keys.append(456)
        self.assertEqual(self.edited.current_keys, [123])
        self.assertEqual(self.edited.keys, "456")

    def test_update_preserves_unmatched_rows_and_original_database_fields(self):
        result = transfer_entries([self.original, self.other], [self.edited], MODE_ADD,
                                  "dec", "dec", "update")
        self.assertEqual(result, [self.edited, self.other])
        self.assertEqual(result[0].fullname_original, self.original.fullname)
        self.assertEqual(result[0].current_keys, [123])

    def test_new_mode_clears_database_identity_and_matches_normalized_name(self):
        draft = Entry(fullname="  ИВАНОВ  ИВАН  ")
        result = transfer_entries([draft], [self.original], MODE_NEW, "dec", "dec", "update")
        self.assertEqual(result, [Entry(fullname="Иванов Иван", keys="123")])

    def test_distinct_database_ids_with_same_name_are_preserved(self):
        same_name = Entry(fullname=self.original.fullname, employee_id="3")
        result = transfer_entries([self.original], [same_name], MODE_ACCESS, "dec", "dec", "append")
        self.assertEqual(len(result), 2)

    def test_invalid_key_prevents_replacing_destination(self):
        destination = [self.original]
        with self.assertRaises(ValueError):
            transfer_entries(destination, [self.other, Entry(fullname="Ошибка", keys="invalid")],
                             MODE_ACCESS, "dec", "hex", "replace")
        self.assertEqual(destination, [self.original])


if __name__ == "__main__":
    unittest.main()
