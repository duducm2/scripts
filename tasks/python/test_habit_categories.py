"""Predefined Habit Categories (Habits / Shift+3 only): store, import, prompt, HTTP, data."""

from __future__ import annotations

import csv
import json
import re
import tempfile
import threading
import unittest
from http.server import ThreadingHTTPServer
from pathlib import Path
from urllib.error import HTTPError
from urllib.request import Request, urlopen

from task_pack_import import commit_pack, preview_labels, preview_pack, validate_pack
from task_server import build_convert_to_task_clipboard, make_handler
from task_store import DEFAULT_GENERAL_HABIT_EMOJI, HEADERS, TaskStore

SCRIPTS_ROOT = Path(__file__).resolve().parents[2]
REAL_DATA = SCRIPTS_ROOT / "tasks" / "data"


class HabitCategoriesStoreTest(unittest.TestCase):
    def setUp(self) -> None:
        self.tmp = tempfile.TemporaryDirectory()
        self.store = TaskStore(Path(self.tmp.name))

    def tearDown(self) -> None:
        self.tmp.cleanup()

    def test_general_auto_ensured_first(self) -> None:
        cats = self.store.list_habit_categories()
        self.assertEqual(len(cats), 1)
        self.assertEqual(cats[0]["title"], "General")
        self.assertEqual(cats[0]["emoji"], DEFAULT_GENERAL_HABIT_EMOJI)
        self.assertEqual(cats[0]["sort_order"], "0")

    def test_crud_and_cascade_habits_only(self) -> None:
        # Work, Personal, and Habits Notes projects must never be touched by category renames/deletes.
        work_p = self.store.upsert_project({"title": "Job", "filter": "work"})["project"]
        work_s = self.store.upsert_section({"project_id": work_p["id"], "title": "Pets"})["section"]
        work_t = self.store.upsert_task(
            {"project_id": work_p["id"], "section_id": work_s["id"], "title": "Work pet task", "filter": "work"}
        )["task"]

        notes_h = next(
            p for p in self.store.load("projects")
            if p["filter"] == "habits" and p["title"].lower() == "notes"
        )
        notes_s = self.store.upsert_section({"project_id": notes_h["id"], "title": "Pets"})["section"]
        notes_t = self.store.upsert_task(
            {"project_id": notes_h["id"], "section_id": notes_s["id"], "title": "Note pet", "filter": "habits"}
        )["task"]

        daily = self.store.upsert_project({"title": "Daily", "filter": "habits"})["project"]
        weekly = self.store.upsert_project({"title": "Weekly", "filter": "habits"})["project"]
        pets_d = self.store.upsert_section({"project_id": daily["id"], "title": "Pets"})["section"]
        pets_w = self.store.upsert_section({"project_id": weekly["id"], "title": "Pets"})["section"]
        t_d = self.store.upsert_task(
            {"project_id": daily["id"], "section_id": pets_d["id"], "title": "Brush dog", "filter": "habits", "kind": "habitual", "recurrence": "daily"}
        )["task"]
        t_w = self.store.upsert_task(
            {"project_id": weekly["id"], "section_id": pets_w["id"], "title": "Deep brush", "filter": "habits", "kind": "habitual", "recurrence": "weekly"}
        )["task"]

        # Create
        res = self.store.upsert_habit_category({"title": "Pets", "emoji": "🐾"})
        self.assertTrue(res["ok"])
        cat_id = res["habit_category"]["id"]

        # Duplicate rejected
        dup = self.store.upsert_habit_category({"title": "pets", "emoji": "🐶"})
        self.assertFalse(dup["ok"])

        # Add second category and test reorder (General stays pinned first)
        res2 = self.store.upsert_habit_category({"title": "Finance", "emoji": "💰"})
        self.assertTrue(res2["ok"])
        fin_id = res2["habit_category"]["id"]
        mv = self.store.move_habit_category(fin_id, -1)
        self.assertTrue(mv["ok"])
        self.assertTrue(mv["moved"])
        titles = [c["title"] for c in self.store.list_habit_categories()]
        self.assertEqual(titles, ["General", "Finance", "Pets"])

        # Cannot move/rename/delete General
        gen_id = self.store.list_habit_categories()[0]["id"]
        self.assertFalse(self.store.move_habit_category(gen_id, 1)["ok"])
        self.assertFalse(self.store.upsert_habit_category({"id": gen_id, "title": "All"})["ok"])
        self.assertFalse(self.store.delete_habit_category(gen_id)["ok"])
        # Can update General emoji
        g_upd = self.store.upsert_habit_category({"id": gen_id, "title": "General", "emoji": "⭐"})
        self.assertTrue(g_upd["ok"])
        self.assertEqual(self.store.list_habit_categories()[0]["emoji"], "⭐")

        # Rename cascades across Daily & Weekly habit cards only
        ren = self.store.upsert_habit_category({"id": cat_id, "title": "Animals", "emoji": "🐶"})
        self.assertTrue(ren["ok"])
        self.assertEqual(self.store.find("sections", pets_d["id"])["title"], "Animals")
        self.assertEqual(self.store.find("sections", pets_w["id"])["title"], "Animals")
        self.assertEqual(self.store.find("tasks", t_d["id"])["section_path"], "Animals")
        self.assertEqual(self.store.find("tasks", t_w["id"])["section_path"], "Animals")
        # Work & Notes untouched
        self.assertEqual(self.store.find("sections", work_s["id"])["title"], "Pets")
        self.assertEqual(self.store.find("tasks", work_t["id"])["section_path"], "Pets")
        self.assertEqual(self.store.find("sections", notes_s["id"])["title"], "Pets")
        self.assertEqual(self.store.find("tasks", notes_t["id"])["section_path"], "Pets")

        # Rename merge when target section already exists in one habit card
        existing_crit = self.store.upsert_section({"project_id": daily["id"], "title": "Critters"})["section"]
        ren_merge = self.store.upsert_habit_category({"id": cat_id, "title": "Critters", "emoji": "🐶"})
        self.assertTrue(ren_merge["ok"])
        self.assertIsNone(self.store.find("sections", pets_d["id"]))
        self.assertEqual(self.store.find("tasks", t_d["id"])["section_id"], existing_crit["id"])
        self.assertEqual(self.store.find("tasks", t_d["id"])["section_path"], "Critters")

        # Delete moves tasks to General and removes matching sections from non-Notes habit cards
        dele = self.store.delete_habit_category(cat_id)
        self.assertTrue(dele["ok"])
        self.assertEqual(dele["moved_tasks"], 2)
        self.assertEqual(self.store.find("tasks", t_d["id"])["section_path"], "")
        self.assertEqual(self.store.find("tasks", t_w["id"])["section_path"], "")
        self.assertEqual(
            self.store.find("sections", self.store.find("tasks", t_d["id"])["section_id"])["title"],
            "General",
        )
        # Work & Notes still untouched
        self.assertEqual(self.store.find("sections", work_s["id"])["title"], "Pets")
        self.assertEqual(self.store.find("sections", notes_s["id"])["title"], "Pets")


class HabitCategoriesPackImportTest(unittest.TestCase):
    def setUp(self) -> None:
        self.tmp = tempfile.TemporaryDirectory()
        self.store = TaskStore(Path(self.tmp.name))

    def tearDown(self) -> None:
        self.tmp.cleanup()

    def _write_pack(self, body: str) -> Path:
        p = Path(self.tmp.name) / "TASK_PACK.txt"
        p.write_text(body, encoding="utf-8")
        return p

    def test_category_only_pack_upsert_rename_delete(self) -> None:
        pack_path = self._write_pack(
            "===PREVIEW===\n1 habit cat\n===END_PREVIEW===\n\n"
            "===FILE: TASK_HABIT_CATEGORIES.csv===\n"
            "action,title,emoji,new_title\n"
            "upsert,Wellness,🧘,\n"
            "===END_FILE===\n"
        )
        prev = preview_pack(self.store, pack_path=pack_path, fix_dir=Path(self.tmp.name))
        self.assertTrue(prev["ok"])
        self.assertEqual(prev["counts"]["habit_categories"], 1)
        labels = "\n".join(preview_labels(prev))
        self.assertIn("[HCAT] 🧘 Wellness", labels)
        res = commit_pack(self.store, prev)
        self.assertTrue(res["ok"])
        self.assertEqual(res["added"]["habit_categories"], 1)
        self.assertEqual(res["hint"]["filter"], "habits")

        # Create a habit task in Wellness & rename via pack
        daily = self.store.upsert_project({"title": "Daily", "filter": "habits"})["project"]
        sec = self.store.find_or_create_section(daily["id"], "Wellness")
        task = self.store.upsert_task(
            {"project_id": daily["id"], "section_id": sec["id"], "title": "Stretch", "filter": "habits", "kind": "habitual", "recurrence": "daily"}
        )["task"]

        pack2 = self._write_pack(
            "===FILE: TASK_HABIT_CATEGORIES.csv===\n"
            "action,title,emoji,new_title\n"
            "upsert,Wellness,🌿,Recovery\n"
            "===END_FILE===\n"
        )
        prev2 = preview_pack(self.store, pack_path=pack2, fix_dir=Path(self.tmp.name))
        self.assertIn("[HCAT] 🌿 Wellness → Recovery", "\n".join(preview_labels(prev2)))
        res2 = commit_pack(self.store, prev2)
        self.assertTrue(res2["ok"])
        self.assertEqual(self.store.find("tasks", task["id"])["section_path"], "Recovery")

        # Delete via pack moves task to General
        pack3 = self._write_pack(
            "===FILE: TASK_HABIT_CATEGORIES.csv===\n"
            "action,title,emoji,new_title\n"
            "delete,Recovery,,\n"
            "===END_FILE===\n"
        )
        prev3 = preview_pack(self.store, pack_path=pack3, fix_dir=Path(self.tmp.name))
        self.assertIn("[HCAT] DEL Recovery", "\n".join(preview_labels(prev3)))
        res3 = commit_pack(self.store, prev3)
        self.assertTrue(res3["ok"])
        self.assertEqual(self.store.find("tasks", task["id"])["section_path"], "")

    def test_validate_rejects_general_delete_and_rename(self) -> None:
        errs = validate_pack(
            {
                "habit_categories": [
                    {"action": "delete", "title": "General"},
                    {"action": "upsert", "title": "General", "new_title": "Other"},
                    {"action": "upsert", "title": "Pets", "new_title": "General"},
                ]
            }
        )
        self.assertEqual(len(errs), 3)


class HabitCategoriesPromptAndHttpTest(unittest.TestCase):
    def test_prompt_includes_categories_only_for_habits(self) -> None:
        cats = [{"title": "General", "emoji": "📌"}, {"title": "Pets", "emoji": "🐾"}]
        habits_txt = build_convert_to_task_clipboard(
            SCRIPTS_ROOT, title="Daily", filt="habits", habit_categories=cats
        )
        self.assertIn("PREDEFINED HABIT CATEGORIES", habits_txt)
        self.assertIn("- 📌 General", habits_txt)
        self.assertIn("- 🐾 Pets", habits_txt)
        self.assertIn("TASK_HABIT_CATEGORIES.csv", habits_txt)

        work_txt = build_convert_to_task_clipboard(
            SCRIPTS_ROOT, title="X-Tower", filt="work"
        )
        self.assertNotIn("PREDEFINED HABIT CATEGORIES", work_txt)

    def test_http_crud_endpoints(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            handler = make_handler(Path(tmp), SCRIPTS_ROOT)
            server = ThreadingHTTPServer(("127.0.0.1", 0), handler)
            port = server.server_address[1]
            th = threading.Thread(target=server.serve_forever, daemon=True)
            th.start()
            base = f"http://127.0.0.1:{port}"
            try:
                def req(method: str, path: str, body: dict | None = None) -> dict:
                    data = json.dumps(body).encode("utf-8") if body is not None else None
                    headers = {"Content-Type": "application/json"} if data else {}
                    r = Request(base + path, data=data, headers=headers, method=method)
                    with urlopen(r, timeout=5) as resp:
                        return json.loads(resp.read().decode("utf-8"))

                health = req("GET", "/health")
                self.assertIn("habit-categories", health["features"])

                listed = req("GET", "/api/habit-categories")
                self.assertTrue(listed["ok"])
                self.assertEqual(listed["habit_categories"][0]["title"], "General")

                created = req("POST", "/api/habit-categories", {"title": "Pets", "emoji": "🐾"})
                self.assertTrue(created["ok"])
                cid = created["habit_category"]["id"]

                created2 = req("POST", "/api/habit-categories", {"title": "Finance", "emoji": "💰"})
                cid2 = created2["habit_category"]["id"]

                moved = req("POST", f"/api/habit-categories/{cid2}/move", {"dir": -1})
                self.assertTrue(moved["ok"])
                self.assertEqual([c["title"] for c in moved["habit_categories"]], ["General", "Finance", "Pets"])

                deleted = req("DELETE", f"/api/habit-categories/{cid}")
                self.assertTrue(deleted["ok"])
                self.assertEqual([c["title"] for c in deleted["habit_categories"]], ["General", "Finance"])
            finally:
                server.shutdown()
                server.server_close()


class RealHabitsDataIntegrityTest(unittest.TestCase):
    def test_real_habit_categories_and_cleaned_tasks(self) -> None:
        store = TaskStore(REAL_DATA)
        cats = store.list_habit_categories()
        self.assertGreaterEqual(len(cats), 1)
        self.assertLessEqual(len(cats), 10)
        self.assertEqual(cats[0]["title"], "General")
        self.assertEqual(cats[0]["emoji"], "📌")

        # Verify tasks.csv has clean row widths (TASK_0290 split line fixed)
        with (REAL_DATA / "tasks.csv").open("r", encoding="utf-8-sig", newline="") as f:
            rows = list(csv.reader(f))
        for i, r in enumerate(rows):
            self.assertEqual(len(r), len(HEADERS["tasks"]), f"Row {i} has {len(r)} cols: {r[:2]}")

        leading_emoji = re.compile(r"^(?:[\U0001F300-\U0001FAFF\u2600-\u27BF]\uFE0F?\s*)+")
        habit_pids = store._habit_project_ids()
        self.assertNotIn("PROJ_0042", habit_pids)
        for t in store.load("tasks"):
            if t.get("project_id") not in habit_pids:
                continue
            self.assertIsNone(
                leading_emoji.match(t.get("title") or ""),
                f"Habit task {t['id']} still starts with emoji: {t['title']!r}",
            )
            self.assertNotEqual(
                (t.get("emoji") or "").strip(),
                "🩺",
                f"Habit task {t['id']} still has 🩺 in emoji column",
            )


if __name__ == "__main__":
    unittest.main()
