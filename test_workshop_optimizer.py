from __future__ import annotations

import json
import tempfile
import unittest
from io import BytesIO
from pathlib import Path

import pandas as pd

from app import build_result_workbook_bytes
from generate_demo_data import build_demo_data, write_excel_workbook
from workshop_optimizer import InputError, load_data, render_text_report, solve_schedule


class WorkshopInputValidationTests(unittest.TestCase):
    def build_input(self) -> dict:
        workshop_ids = [f"ws{index:02d}" for index in range(1, 11)]
        participant_ids = [f"p{index:02d}" for index in range(1, 5)]
        leader_ids = ["p01"] * 3 + ["p02"] * 3 + ["p03"] * 2 + ["p04"] * 2

        return {
            "tracks": [f"Schiene {index}" for index in range(1, 5)],
            "rooms": [
                {"id": "r1", "name": "Raum 1", "capacity": 2},
                {"id": "r2", "name": "Raum 2", "capacity": 2},
                {"id": "r3", "name": "Raum 3", "capacity": 2},
            ],
            "workshops": [
                {
                    "id": workshop_id,
                    "title": f"Workshop {index}",
                    "leaders": [leader_ids[index - 1]],
                }
                for index, workshop_id in enumerate(workshop_ids, start=1)
            ],
            "participants": [
                {
                    "id": participant_id,
                    "name": f"Person {index}",
                    "choices": workshop_ids[:index - 1] + workshop_ids[index:],
                }
                for index, participant_id in enumerate(participant_ids, start=1)
            ],
            "preference_weights": [100, 70, 45, 25, 10, 5, 4, 3, 2],
        }

    def load_json(self, data: dict) -> dict:
        with tempfile.NamedTemporaryFile(mode="w", suffix=".json") as tmp:
            json.dump(data, tmp)
            tmp.flush()
            return load_data(Path(tmp.name))

    def test_accepts_nine_choices_and_three_led_workshops(self) -> None:
        loaded = self.load_json(self.build_input())
        loaded["solver"]["time_limit_seconds"] = 5
        result = solve_schedule(loaded)

        self.assertEqual(len(loaded["participants"][0]["choices"]), 9)
        self.assertEqual(
            sum("p01" in workshop["leaders"] for workshop in loaded["workshops"]),
            3,
        )
        self.assertNotIn("error", result)
        person_schedule = next(
            participant
            for participant in result["participants"]
            if participant["id"] == "p01"
        )
        self.assertEqual(
            sum(item["mode"] == "leader" for item in person_schedule["schedule"]),
            3,
        )

    def test_rejects_fewer_than_nine_choices(self) -> None:
        data = self.build_input()
        data["participants"][0]["choices"].pop()

        with self.assertRaisesRegex(InputError, "exactly 9"):
            self.load_json(data)

    def test_rejects_more_than_three_led_workshops(self) -> None:
        data = self.build_input()
        data["workshops"][3]["leaders"] = ["p01"]

        with self.assertRaisesRegex(InputError, "at most 3"):
            self.load_json(data)

    def test_cancelled_workshop_is_removed_and_later_priorities_shift(self) -> None:
        data = self.build_input()
        data["workshops"].pop(8)
        for participant in data["participants"]:
            participant["choices"] = [
                "#09" if choice == "ws09" else choice
                for choice in participant["choices"]
            ]
        data["solver"] = {
            "time_limit_seconds": 5,
            "num_workers": 1,
            "optimization_mode": "preference",
        }

        with tempfile.NamedTemporaryFile(suffix=".xlsx") as tmp:
            path = Path(tmp.name)
            write_excel_workbook(data, path)
            loaded = load_data(path)
        participant = loaded["participants"][0]
        loaded["solver"]["time_limit_seconds"] = 5
        result = solve_schedule(loaded)

        self.assertEqual(loaded["cancelled_workshops"][0]["id"], "#09")
        self.assertIn("Kein Host fuer #09", loaded["warnings"][0])
        self.assertEqual(participant["submitted_choices"][-2:], ["#09", "ws10"])
        self.assertEqual(participant["choices"][-1], "ws10")
        self.assertEqual(len(participant["choices"]), 8)
        self.assertNotIn("error", result)

    def test_room_capacity_counts_attendees_but_not_hosts(self) -> None:
        data = {
            "tracks": ["Schiene 1"],
            "rooms": [
                {"id": "r1", "name": "Raum 1", "capacity": 1},
                {"id": "r2", "name": "Raum 2", "capacity": 1},
            ],
            "workshops": [
                {"id": "w1", "title": "Workshop 1", "leaders": ["p1"]},
                {"id": "w2", "title": "Workshop 2", "leaders": ["p2"]},
            ],
            "participants": [
                {"id": "p1", "name": "Person 1", "choices": ["w2"]},
                {"id": "p2", "name": "Person 2", "choices": ["w1"]},
                {"id": "p3", "name": "Person 3", "choices": ["w1"]},
                {"id": "p4", "name": "Person 4", "choices": ["w2"]},
            ],
            "preference_weights": [100],
            "solver": {"time_limit_seconds": 5, "num_workers": 1},
        }

        result = solve_schedule(self.load_json(data))

        self.assertNotIn("error", result)
        workshops = [
            room["workshop"]
            for track in result["tracks"]
            for room in track["rooms"]
        ]
        self.assertTrue(all(workshop["attendee_count"] == 1 for workshop in workshops))
        self.assertTrue(all(workshop["people_in_room"] == 2 for workshop in workshops))

    def test_excel_reports_multiple_errors_at_once(self) -> None:
        rooms = pd.DataFrame(
            [
                {"id": "r1", "name": "", "capacity": 5},
                {"id": "r2", "name": "Raum 2", "capacity": "ungueltig"},
            ]
        )
        workshops = pd.DataFrame(
            [{"workshop_id": "#01", "title": "Workshop 1"}]
        )
        participants = pd.DataFrame(
            [
                {
                    "Name": "Person 1",
                    "Email": "person1@example.org",
                    "Hosted/Co-hosted 1": "#99",
                    "Priority 1": "#99",
                }
            ]
        )
        with tempfile.NamedTemporaryFile(suffix=".xlsx") as tmp:
            path = Path(tmp.name)
            with pd.ExcelWriter(path, engine="openpyxl") as writer:
                rooms.to_excel(writer, sheet_name="Rooms", index=False)
                workshops.to_excel(writer, sheet_name="Workshops", index=False)
                participants.to_excel(writer, sheet_name="Participants", index=False)
            with self.assertRaises(InputError) as context:
                load_data(path)

        error_text = "\n".join(context.exception.errors)
        self.assertGreaterEqual(len(context.exception.errors), 5)
        self.assertIn("Rooms row 2 is missing", error_text)
        self.assertIn("invalid capacity", error_text)
        self.assertIn("hosts unknown workshop '#99'", error_text)
        self.assertIn("exactly 9", error_text)

    def test_missing_sheet_does_not_hide_other_excel_errors(self) -> None:
        rooms = pd.DataFrame(
            [{"id": "r1", "name": "", "capacity": "ungueltig"}]
        )
        participants = pd.DataFrame(
            [{"Name": "Person 1", "Email": "person1@example.org", "Priority 1": "#99"}]
        )
        with tempfile.NamedTemporaryFile(suffix=".xlsx") as tmp:
            path = Path(tmp.name)
            with pd.ExcelWriter(path, engine="openpyxl") as writer:
                rooms.to_excel(writer, sheet_name="Rooms", index=False)
                participants.to_excel(writer, sheet_name="Participants", index=False)
            with self.assertRaises(InputError) as context:
                load_data(path)

        error_text = "\n".join(context.exception.errors)
        self.assertIn("Required Excel sheet is missing: Workshops", error_text)
        self.assertIn("Rooms row 2 is missing", error_text)

    def test_invalid_json_metadata_and_solver_values_are_aggregated(self) -> None:
        data = self.build_input()
        data["_input_errors"] = "ungueltig"
        data["warnings"] = "ungueltig"
        data["solver"] = {
            "time_limit_seconds": "schnell",
            "num_workers": 0,
        }

        with self.assertRaises(InputError) as context:
            self.load_json(data)

        error_text = "\n".join(context.exception.errors)
        self.assertIn("'_input_errors' must be a list", error_text)
        self.assertIn("'warnings' must be a list", error_text)
        self.assertIn("'time_limit_seconds' must be a positive number", error_text)
        self.assertIn("'num_workers' must be a positive integer", error_text)

    def test_default_demo_round_trips_through_excel_with_nine_choices(self) -> None:
        data = build_demo_data()
        with tempfile.NamedTemporaryFile(suffix=".xlsx") as tmp:
            path = Path(tmp.name)
            write_excel_workbook(data, path)
            workbook = pd.read_excel(path, sheet_name=None)
            loaded = load_data(path)

        self.assertEqual(
            list(workbook["Participants"].columns),
            [
                "Name",
                "Email",
                "Hosted/Co-hosted 1",
                "Hosted/Co-hosted 2",
                "Hosted/Co-hosted 3",
                *[f"Priority {rank}" for rank in range(1, 10)],
            ],
        )
        self.assertTrue(
            all(len(participant["choices"]) == 9 for participant in loaded["participants"])
        )
        self.assertTrue(all(workshop["leaders"] for workshop in loaded["workshops"]))
        self.assertTrue(
            all(
                leader_id.endswith("@example.invalid")
                for workshop in loaded["workshops"]
                for leader_id in workshop["leaders"]
            )
        )

    def test_result_workbook_contains_track_room_plan_matrix(self) -> None:
        loaded = self.load_json(build_demo_data())
        loaded["solver"]["time_limit_seconds"] = 5
        result = solve_schedule(loaded)
        workbook = pd.read_excel(
            BytesIO(
                build_result_workbook_bytes(
                    loaded,
                    result,
                    render_text_report(result),
                )
            ),
            sheet_name=None,
        )

        matrix = workbook["Planmatrix"]
        self.assertEqual(
            list(matrix.columns),
            ["Track", *[room["name"] for room in loaded["rooms"]]],
        )
        self.assertEqual(matrix["Track"].tolist(), loaded["tracks"])
        for track in result["tracks"]:
            matrix_row = matrix[matrix["Track"] == track["track"]].iloc[0]
            for room in track["rooms"]:
                workshop = room["workshop"]
                expected = (
                    f"{workshop['workshop_id']} - {workshop['title']}"
                    if workshop
                    else ""
                )
                actual = matrix_row[room["room"]]
                self.assertEqual("" if pd.isna(actual) else actual, expected)

    def test_duplicate_email_uses_last_spreadsheet_row(self) -> None:
        data = build_demo_data()
        with tempfile.NamedTemporaryFile(suffix=".xlsx") as tmp:
            path = Path(tmp.name)
            write_excel_workbook(data, path)
            workbook = pd.read_excel(path, sheet_name=None).copy()
            duplicate = workbook["Participants"].iloc[0].copy()
            duplicate["Priority 1"], duplicate["Priority 2"] = (
                duplicate["Priority 2"],
                duplicate["Priority 1"],
            )
            workbook["Participants"] = pd.concat(
                [workbook["Participants"], duplicate.to_frame().T],
                ignore_index=True,
            )
            with pd.ExcelWriter(path, engine="openpyxl") as writer:
                for sheet_name, frame in workbook.items():
                    frame.to_excel(writer, sheet_name=sheet_name, index=False)
            loaded = load_data(path)

        participant = next(
            item for item in loaded["participants"] if item["id"] == "p01@example.invalid"
        )
        self.assertEqual(participant["choices"][0], duplicate["Priority 1"])
        self.assertEqual(len(loaded["warnings"]), 1)
        self.assertIn("last spreadsheet row", loaded["warnings"][0])

    def test_combined_workshop_id_is_kept_as_one_reference(self) -> None:
        data = build_demo_data()
        old_workshop_id = data["workshops"][0]["id"]
        combined_workshop_id = "#24 / #28"
        data["workshops"][0]["id"] = combined_workshop_id
        for participant in data["participants"]:
            participant["choices"] = [
                combined_workshop_id if choice == old_workshop_id else choice
                for choice in participant["choices"]
            ]

        with tempfile.NamedTemporaryFile(suffix=".xlsx") as tmp:
            path = Path(tmp.name)
            write_excel_workbook(data, path)
            loaded = load_data(path)

        self.assertIn(
            combined_workshop_id,
            {workshop["id"] for workshop in loaded["workshops"]},
        )


if __name__ == "__main__":
    unittest.main()
