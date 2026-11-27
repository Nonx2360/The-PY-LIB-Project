# tests/test_desktop_select_all.py — desktop "เลือกทั้งหมด" (choose all
# matching) + bulk ops that scale to any catalog size.
#
# Two contracts:
#   * choose-all selects every book matching the current search — not just
#     rendered rows, not capped by the list window; selection accumulates
#     and existing confirm dialogs still guard the bulk actions.
#   * bulk retire/restore stay correct past SQLite's bound-variable limit
#     (chunked id lists inside ONE transaction).
import os
import sys
import unittest
from types import SimpleNamespace

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import _harness as harness  # noqa: E402

BOOKS = [
    (1, "A-001", "หนังสือเล่มหนึ่ง", "ว่าง"),
    (2, "B-002", "Another book", "หยุดให้บริการ"),
    (3, "A-003", "หนังสือเล่มสอง", "ว่าง"),
    (4, "C-004", "unrelated title", "ว่าง"),
]


def _view(books, query="", selected=()):
    from ui.views.book_view import BookView
    v = BookView.__new__(BookView)              # no Tk window needed
    v.repo = SimpleNamespace(fetchall=lambda sql: books)
    v.search_entry = SimpleNamespace(get=lambda: query)
    v._selected = set(selected)
    v._sync_bulk_bar = lambda: None             # bar UI is not under test
    v._alive = lambda: False                    # skip the rendered rebuild
    return v


class TestChooseAllMatching(unittest.TestCase):
    def test_no_query_selects_everything(self):
        v = _view(BOOKS)
        v._select_all_matching()
        self.assertEqual(v._selected, {1, 2, 3, 4})

    def test_respects_current_search_code(self):
        v = _view(BOOKS, query="a-00")          # code, case-insensitive
        v._select_all_matching()
        self.assertEqual(v._selected, {1, 3})

    def test_respects_current_search_title(self):
        v = _view(BOOKS, query="ANOTHER")       # title, case-insensitive
        v._select_all_matching()
        self.assertEqual(v._selected, {2})

    def test_query_is_stripped_and_lowercased(self):
        v = _view(BOOKS, query="  book  ")
        v._select_all_matching()
        self.assertEqual(v._selected, {2})

    def test_adds_to_existing_selection(self):
        v = _view(BOOKS, query="unrelated", selected={1, 99})
        v._select_all_matching()
        self.assertEqual(v._selected, {1, 4, 99})

    def test_no_matches_is_a_noop(self):
        v = _view(BOOKS, query="no-such-thing", selected={7})
        v._select_all_matching()
        self.assertEqual(v._selected, {7})

    def test_empty_catalog_is_a_noop(self):
        v = _view([])
        v._select_all_matching()
        self.assertEqual(v._selected, set())


class TestScalableBulk(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.env = harness.TempEnv()
        cls.env.apply()
        cls.env.patch()
        import db.schema
        db.schema.init_db()

    @classmethod
    def tearDownClass(cls):
        cls.env.restore()
        harness.cleanup(cls.env.dir)

    def _seed(self, n, prefix="S"):
        from db.repositories.book_repo import BookRepository
        BookRepository().add_many(
            [(f"{prefix}-{i:07d}", f"bulk book {i}") for i in range(n)])
        repo = BookRepository()
        ids = [r[0] for r in repo.fetchall(
            f"SELECT id FROM books WHERE code LIKE '{prefix}-%'")]
        self.assertEqual(len(ids), n)
        return repo, ids

    def test_retire_and_restore_across_chunk_boundary(self):
        from db.repositories.book_repo import _BULK_CHUNK
        n = _BULK_CHUNK + 137                   # crosses one chunk boundary
        repo, ids = self._seed(n, prefix="C")
        changed = repo.bulk_retire(ids)
        self.assertEqual(changed, n)
        retired = repo.fetchall(
            "SELECT COUNT(*) FROM books WHERE status = 'หยุดให้บริการ' "
            "AND code LIKE 'C-%'")[0][0]
        self.assertEqual(retired, n)
        restored = repo.bulk_restore(ids)
        self.assertEqual(restored, n)

    def test_retire_beyond_sqlite_variable_limit(self):
        # > 32766 ids would crash a single IN (...); chunking must save it
        n = 33000
        repo, ids = self._seed(n, prefix="L")
        self.assertEqual(repo.bulk_retire(ids), n)
        self.assertEqual(repo.bulk_restore(ids), n)

    def test_empty_and_falsy_ids_are_ignored(self):
        from db.repositories.book_repo import BookRepository
        repo = BookRepository()
        self.assertEqual(repo.bulk_retire([]), 0)
        self.assertEqual(repo.bulk_restore([0, None]), 0)

    def test_delete_skips_reserved_books(self):
        # regression: a copy with no loan history but a reservation row
        # (book_reservations.book_id -> books.id FK, no cascade) used to
        # crash DELETE with "FOREIGN KEY constraint failed"; it must be
        # counted as skipped, book intact, reservation untouched
        from db.repositories.member_repo import MemberRepository
        repo, ids = self._seed(1, prefix="R")
        bid = ids[0]
        mid = MemberRepository().add("M", "g", "1", "2026-01-01",
                                     "2027-01-01", "qr", None)
        conn = repo.get_connection()
        conn.execute(
            "INSERT INTO book_reservations (book_id, member_id, status, created_at) "
            "VALUES (?, ?, 'waiting', ?)", (bid, mid, "2026-01-01"))
        conn.commit()
        conn.close()

        self.assertEqual(repo.fetchall(
            "SELECT COUNT(*) FROM borrow_log WHERE book_id=?", (bid,))[0][0], 0)
        self.assertEqual(repo.delete_many([bid]), (0, 1))      # skipped, no crash
        self.assertEqual(repo.fetchall(
            "SELECT COUNT(*) FROM books WHERE id=?", (bid,))[0][0], 1)
        self.assertEqual(repo.fetchall(
            "SELECT COUNT(*) FROM book_reservations WHERE book_id=?", (bid,))[0][0], 1)

    def test_delete_retired_with_reservation_is_skipped_not_crash(self):
        from db.repositories.member_repo import MemberRepository
        repo, ids = self._seed(1, prefix="Q")
        bid = ids[0]
        repo.update_status(bid, "หยุดให้บริการ")
        mid = MemberRepository().add("M", "g", "1", "2026-01-01",
                                     "2027-01-01", "qr", None)
        conn = repo.get_connection()
        conn.execute(
            "INSERT INTO book_reservations (book_id, member_id, status, created_at) "
            "VALUES (?, ?, 'waiting', ?)", (bid, mid, "2026-01-01"))
        conn.commit()
        conn.close()
        self.assertEqual(repo.delete_many([bid]), (0, 1))      # purge blocked by FK -> skipped
        self.assertEqual(repo.fetchall(
            "SELECT COUNT(*) FROM books WHERE id=?", (bid,))[0][0], 1)


if __name__ == "__main__":
    unittest.main()
