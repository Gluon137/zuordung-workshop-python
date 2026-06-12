from __future__ import annotations

import argparse
import json
from collections import defaultdict
from pathlib import Path
from typing import Any

import pandas as pd
from ortools.sat.python import cp_model


DEFAULT_PREFERENCE_WEIGHTS = [100, 70, 45, 25, 10, 5]


class InputError(ValueError):
    pass


def normalize_cell(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, float) and pd.isna(value):
        return ""
    if pd.isna(value):
        return ""
    return str(value).strip()


def split_csv_cell(value: Any) -> list[str]:
    raw = normalize_cell(value)
    if not raw:
        return []
    return [part.strip() for part in raw.split(",") if part.strip()]


def read_excel_data(path: Path) -> dict[str, Any]:
    workbook = pd.read_excel(path, sheet_name=None, engine="openpyxl")
    sheet_lookup = {sheet.lower(): sheet for sheet in workbook}

    def require_sheet(name: str) -> pd.DataFrame:
        key = name.lower()
        if key not in sheet_lookup:
            raise InputError(f"Excel sheet {name!r} is required.")
        return workbook[sheet_lookup[key]].fillna("")

    tracks_df = workbook[sheet_lookup["tracks"]].fillna("") if "tracks" in sheet_lookup else None
    rooms_df = require_sheet("Rooms")
    workshops_df = require_sheet("Workshops")
    participants_df = require_sheet("Participants")
    settings_df = workbook[sheet_lookup["settings"]].fillna("") if "settings" in sheet_lookup else None

    tracks: list[str] = []
    if tracks_df is not None:
        if "track_name" not in tracks_df.columns:
            raise InputError("Sheet 'Tracks' must contain a 'track_name' column.")
        tracks = [normalize_cell(value) for value in tracks_df["track_name"] if normalize_cell(value)]
    if not tracks:
        tracks = [f"Schiene {index}" for index in range(1, 5)]

    settings: dict[str, str] = {}
    if settings_df is not None:
        if "key" not in settings_df.columns or "value" not in settings_df.columns:
            raise InputError("Sheet 'Settings' must contain 'key' and 'value' columns.")
        for _, row in settings_df.iterrows():
            key = normalize_cell(row["key"])
            if key:
                settings[key] = normalize_cell(row["value"])

    room_columns = {"id", "name", "capacity"}
    missing_room_columns = room_columns - set(rooms_df.columns)
    if missing_room_columns:
        raise InputError(
            f"Sheet 'Rooms' is missing required columns: {sorted(missing_room_columns)}"
        )
    rooms = []
    for _, row in rooms_df.iterrows():
        room_id = normalize_cell(row["id"])
        room_name = normalize_cell(row["name"])
        capacity_raw = normalize_cell(row["capacity"])
        if not room_id and not room_name and not capacity_raw:
            continue
        if not room_id or not room_name or not capacity_raw:
            raise InputError("Each room row needs id, name and capacity.")
        try:
            capacity = int(float(capacity_raw))
        except ValueError as exc:
            raise InputError(f"Invalid room capacity for room {room_id!r}: {capacity_raw!r}") from exc
        rooms.append({"id": room_id, "name": room_name, "capacity": capacity})

    workshop_columns = {"workshop_id", "title"}
    missing_workshop_columns = workshop_columns - set(workshops_df.columns)
    if missing_workshop_columns:
        raise InputError(
            "Sheet 'Workshops' is missing required columns: "
            f"{sorted(missing_workshop_columns)}"
        )
    workshops = []
    for _, row in workshops_df.iterrows():
        workshop_id = normalize_cell(row["workshop_id"])
        title = normalize_cell(row["title"])
        if not workshop_id and not title:
            continue
        if not workshop_id or not title:
            raise InputError("Each workshop row needs workshop_id and title.")

        leaders = split_csv_cell(row["leader_ids"]) if "leader_ids" in workshops_df.columns else []
        if not leaders:
            leader_columns = sorted(
                column for column in workshops_df.columns if column.lower().startswith("leader_")
            )
            for column in leader_columns:
                leaders.extend(split_csv_cell(row[column]))
        workshop = {
            "id": workshop_id,
            "title": title,
            "leaders": leaders,
        }
        fixed_track = normalize_cell(row["fixed_track"]) if "fixed_track" in workshops_df.columns else ""
        fixed_room = normalize_cell(row["fixed_room"]) if "fixed_room" in workshops_df.columns else ""
        if fixed_track:
            workshop["fixed_track"] = fixed_track
        if fixed_room:
            workshop["fixed_room"] = fixed_room
        workshops.append(workshop)

    participant_columns = {"participant_id", "name"}
    missing_participant_columns = participant_columns - set(participants_df.columns)
    if missing_participant_columns:
        raise InputError(
            "Sheet 'Participants' is missing required columns: "
            f"{sorted(missing_participant_columns)}"
        )
    choice_columns = sorted(
        (column for column in participants_df.columns if column.lower().startswith("choice_")),
        key=lambda value: int(value.split("_", 1)[1]) if value.split("_", 1)[1].isdigit() else 999,
    )
    participants = []
    for _, row in participants_df.iterrows():
        participant_id = normalize_cell(row["participant_id"])
        name = normalize_cell(row["name"])
        if not participant_id and not name:
            continue
        if not participant_id or not name:
            raise InputError("Each participant row needs participant_id and name.")
        choices = [normalize_cell(row[column]) for column in choice_columns]
        choices = [choice for choice in choices if choice]
        participants.append({"id": participant_id, "name": name, "choices": choices})

    preference_weights = DEFAULT_PREFERENCE_WEIGHTS
    if settings.get("preference_weights"):
        try:
            preference_weights = [
                int(part.strip()) for part in settings["preference_weights"].split(",") if part.strip()
            ]
        except ValueError as exc:
            raise InputError(
                "Setting 'preference_weights' must be a comma-separated list of integers."
            ) from exc
        if not preference_weights:
            raise InputError("Setting 'preference_weights' must not be empty.")

    solver = {}
    if settings.get("time_limit_seconds"):
        try:
            solver["time_limit_seconds"] = int(float(settings["time_limit_seconds"]))
        except ValueError as exc:
            raise InputError("Setting 'time_limit_seconds' must be numeric.") from exc
    if settings.get("num_workers"):
        try:
            solver["num_workers"] = int(float(settings["num_workers"]))
        except ValueError as exc:
            raise InputError("Setting 'num_workers' must be numeric.") from exc

    return {
        "tracks": tracks,
        "rooms": rooms,
        "workshops": workshops,
        "participants": participants,
        "preference_weights": preference_weights,
        "solver": solver,
    }


def load_data(path: Path) -> dict[str, Any]:
    if path.suffix.lower() in {".xlsx", ".xlsm"}:
        data = read_excel_data(path)
    else:
        data = json.loads(path.read_text())

    tracks = data.get("tracks")
    if tracks is None:
        track_count = data.get("track_count", 4)
        tracks = [f"Schiene {index}" for index in range(1, track_count + 1)]
    if not tracks:
        raise InputError("At least one track is required.")

    rooms = data.get("rooms", [])
    workshops = data.get("workshops", [])
    participants = data.get("participants", [])

    if not rooms:
        raise InputError("At least one room is required.")
    if not workshops:
        raise InputError("At least one workshop is required.")
    if not participants:
        raise InputError("At least one participant is required.")

    max_slots = len(tracks) * len(rooms)
    if len(workshops) > max_slots:
        raise InputError(
            f"There are {len(workshops)} workshops but only {max_slots} available slots."
        )

    room_ids = set()
    for room in rooms:
        room_id = room["id"]
        if room_id in room_ids:
            raise InputError(f"Duplicate room id: {room_id}")
        room_ids.add(room_id)
        if room["capacity"] <= 0:
            raise InputError(f"Room {room_id} must have a positive capacity.")

    workshop_ids = set()
    for workshop in workshops:
        workshop_id = workshop["id"]
        if workshop_id in workshop_ids:
            raise InputError(f"Duplicate workshop id: {workshop_id}")
        workshop_ids.add(workshop_id)
        if not workshop.get("leaders"):
            raise InputError(f"Workshop {workshop_id} needs at least one leader.")

    participant_ids = set()
    for participant in participants:
        participant_id = participant["id"]
        if participant_id in participant_ids:
            raise InputError(f"Duplicate participant id: {participant_id}")
        participant_ids.add(participant_id)
        choices = participant.get("choices", [])
        if len(set(choices)) != len(choices):
            raise InputError(f"Participant {participant_id} has duplicate workshop choices.")
        missing_choices = sorted(set(choices) - workshop_ids)
        if missing_choices:
            raise InputError(
                f"Participant {participant_id} references unknown workshops: {missing_choices}"
            )

    for workshop in workshops:
        unknown_leaders = sorted(set(workshop["leaders"]) - participant_ids)
        if unknown_leaders:
            raise InputError(
                f"Workshop {workshop['id']} has unknown leaders: {unknown_leaders}"
            )

    total_room_capacity = sum(room["capacity"] for room in rooms)
    if total_room_capacity < len(participants):
        raise InputError(
            "The sum of room capacities is smaller than the number of people. "
            "At least one track would be infeasible."
        )

    data["tracks"] = tracks
    data["preference_weights"] = data.get(
        "preference_weights", DEFAULT_PREFERENCE_WEIGHTS
    )
    return data


def solve_schedule(data: dict[str, Any]) -> dict[str, Any]:
    tracks = data["tracks"]
    rooms = data["rooms"]
    workshops = data["workshops"]
    participants = data["participants"]
    preference_weights = data["preference_weights"]
    solver_config = data.get("solver", {})

    model = cp_model.CpModel()

    num_tracks = len(tracks)
    num_rooms = len(rooms)
    num_workshops = len(workshops)
    num_participants = len(participants)

    room_index = {room["id"]: idx for idx, room in enumerate(rooms)}
    workshop_index = {workshop["id"]: idx for idx, workshop in enumerate(workshops)}
    participant_index = {
        participant["id"]: idx for idx, participant in enumerate(participants)
    }

    leader_sets: list[set[int]] = []
    led_by_person: dict[int, set[int]] = defaultdict(set)
    for workshop_idx, workshop in enumerate(workshops):
        leaders = {participant_index[leader_id] for leader_id in workshop["leaders"]}
        leader_sets.append(leaders)
        for leader in leaders:
            led_by_person[leader].add(workshop_idx)

    preference_score: dict[tuple[int, int], int] = {}
    preference_rank: dict[tuple[int, int], int] = {}
    for participant_idx, participant in enumerate(participants):
        choices = participant.get("choices", [])
        for rank, workshop_id in enumerate(choices):
            workshop_idx = workshop_index[workshop_id]
            preference_score[(participant_idx, workshop_idx)] = preference_weights[
                min(rank, len(preference_weights) - 1)
            ]
            preference_rank[(participant_idx, workshop_idx)] = rank + 1

    workshop_slot: dict[tuple[int, int, int], cp_model.IntVar] = {}
    for workshop_idx in range(num_workshops):
        for track_idx in range(num_tracks):
            for room_idx in range(num_rooms):
                workshop_slot[(workshop_idx, track_idx, room_idx)] = model.NewBoolVar(
                    f"slot_w{workshop_idx}_t{track_idx}_r{room_idx}"
                )

    workshop_in_track: dict[tuple[int, int], cp_model.LinearExpr] = {}
    for workshop_idx in range(num_workshops):
        for track_idx in range(num_tracks):
            workshop_in_track[(workshop_idx, track_idx)] = sum(
                workshop_slot[(workshop_idx, track_idx, room_idx)]
                for room_idx in range(num_rooms)
            )

    attendance: dict[tuple[int, int, int], cp_model.IntVar] = {}
    for participant_idx in range(num_participants):
        for workshop_idx in range(num_workshops):
            for track_idx in range(num_tracks):
                attendance[(participant_idx, workshop_idx, track_idx)] = model.NewBoolVar(
                    f"attend_p{participant_idx}_w{workshop_idx}_t{track_idx}"
                )

    for workshop_idx in range(num_workshops):
        model.AddExactlyOne(
            workshop_slot[(workshop_idx, track_idx, room_idx)]
            for track_idx in range(num_tracks)
            for room_idx in range(num_rooms)
        )

    for track_idx in range(num_tracks):
        for room_idx in range(num_rooms):
            model.Add(
                sum(
                    workshop_slot[(workshop_idx, track_idx, room_idx)]
                    for workshop_idx in range(num_workshops)
                )
                <= 1
            )

    for participant_idx in range(num_participants):
        led_workshops = led_by_person.get(participant_idx, set())
        for track_idx in range(num_tracks):
            led_in_track = sum(
                workshop_in_track[(workshop_idx, track_idx)]
                for workshop_idx in led_workshops
            )
            model.Add(led_in_track <= 1)
            model.Add(
                sum(
                    attendance[(participant_idx, workshop_idx, track_idx)]
                    for workshop_idx in range(num_workshops)
                )
                + led_in_track
                == 1
            )

        for workshop_idx in led_workshops:
            for track_idx in range(num_tracks):
                model.Add(attendance[(participant_idx, workshop_idx, track_idx)] == 0)

    for participant_idx in range(num_participants):
        for workshop_idx in range(num_workshops):
            for track_idx in range(num_tracks):
                model.Add(
                    attendance[(participant_idx, workshop_idx, track_idx)]
                    <= workshop_in_track[(workshop_idx, track_idx)]
                )

    big_m = num_participants
    for workshop_idx, workshop in enumerate(workshops):
        leader_count = len(workshop["leaders"])
        for track_idx in range(num_tracks):
            attendee_count = sum(
                attendance[(participant_idx, workshop_idx, track_idx)]
                for participant_idx in range(num_participants)
            )
            for room_idx, room in enumerate(rooms):
                model.Add(
                    attendee_count
                    + leader_count * workshop_slot[(workshop_idx, track_idx, room_idx)]
                    <= room["capacity"]
                    + big_m * (1 - workshop_slot[(workshop_idx, track_idx, room_idx)])
                )

    fixed_track_by_name = {track_name: idx for idx, track_name in enumerate(tracks)}
    for workshop_idx, workshop in enumerate(workshops):
        if "fixed_track" in workshop:
            track_name = workshop["fixed_track"]
            if track_name not in fixed_track_by_name:
                raise InputError(
                    f"Workshop {workshop['id']} references unknown track {track_name!r}."
                )
            fixed_track_idx = fixed_track_by_name[track_name]
            model.Add(workshop_in_track[(workshop_idx, fixed_track_idx)] == 1)
        if "fixed_room" in workshop:
            room_name = workshop["fixed_room"]
            matching_room_idx = None
            for idx, room in enumerate(rooms):
                if room["name"] == room_name or room["id"] == room_name:
                    matching_room_idx = idx
                    break
            if matching_room_idx is None:
                raise InputError(
                    f"Workshop {workshop['id']} references unknown room {room_name!r}."
                )
            model.Add(
                sum(
                    workshop_slot[(workshop_idx, track_idx, matching_room_idx)]
                    for track_idx in range(num_tracks)
                )
                == 1
            )

    objective_terms: list[cp_model.LinearExpr] = []
    for participant_idx in range(num_participants):
        for workshop_idx in range(num_workshops):
            score = preference_score.get((participant_idx, workshop_idx), 0)
            if score <= 0:
                continue
            for track_idx in range(num_tracks):
                objective_terms.append(
                    score * attendance[(participant_idx, workshop_idx, track_idx)]
                )

    model.Maximize(sum(objective_terms))

    solver = cp_model.CpSolver()
    solver.parameters.max_time_in_seconds = solver_config.get("time_limit_seconds", 30)
    solver.parameters.num_search_workers = solver_config.get("num_workers", 8)

    status = solver.Solve(model)
    status_name = solver.StatusName(status)
    if status not in (cp_model.OPTIMAL, cp_model.FEASIBLE):
        return {
            "status": status_name,
            "error": "No feasible schedule found.",
        }

    workshop_assignments: dict[int, dict[str, Any]] = {}
    for workshop_idx, workshop in enumerate(workshops):
        assigned_track_idx = -1
        assigned_room_idx = -1
        for track_idx in range(num_tracks):
            for room_idx in range(num_rooms):
                if solver.Value(workshop_slot[(workshop_idx, track_idx, room_idx)]):
                    assigned_track_idx = track_idx
                    assigned_room_idx = room_idx
                    break
            if assigned_track_idx >= 0:
                break
        attendees = []
        for participant_idx, participant in enumerate(participants):
            if solver.Value(attendance[(participant_idx, workshop_idx, assigned_track_idx)]):
                attendees.append(
                    {
                        "id": participant["id"],
                        "name": participant["name"],
                        "preference_rank": preference_rank.get(
                            (participant_idx, workshop_idx)
                        ),
                    }
                )
        attendees.sort(
            key=lambda item: (
                item["preference_rank"] is None,
                item["preference_rank"] or 999,
                item["name"],
            )
        )
        workshop_assignments[workshop_idx] = {
            "workshop_id": workshop["id"],
            "title": workshop["title"],
            "track": tracks[assigned_track_idx],
            "track_index": assigned_track_idx,
            "room": rooms[assigned_room_idx]["name"],
            "room_id": rooms[assigned_room_idx]["id"],
            "room_capacity": rooms[assigned_room_idx]["capacity"],
            "leaders": [
                {
                    "id": leader_id,
                    "name": participants[participant_index[leader_id]]["name"],
                }
                for leader_id in workshop["leaders"]
            ],
            "attendees": attendees,
            "attendee_count": len(attendees),
            "occupancy": len(attendees) + len(workshop["leaders"]),
        }

    tracks_output = []
    for track_idx, track_name in enumerate(tracks):
        room_entries = []
        for room_idx, room in enumerate(rooms):
            workshop_entry = None
            for workshop_idx in range(num_workshops):
                assignment = workshop_assignments[workshop_idx]
                if (
                    assignment["track_index"] == track_idx
                    and assignment["room_id"] == room["id"]
                ):
                    workshop_entry = assignment
                    break
            room_entries.append(
                {
                    "room": room["name"],
                    "room_id": room["id"],
                    "capacity": room["capacity"],
                    "workshop": workshop_entry,
                }
            )
        tracks_output.append({"track": track_name, "rooms": room_entries})

    rank_hits = {rank + 1: 0 for rank in range(len(preference_weights))}
    unchosen_assignments = 0
    participant_schedules = []
    for participant_idx, participant in enumerate(participants):
        schedule_items = []
        achieved_ranks = []
        for track_idx, track_name in enumerate(tracks):
            led_workshop_idx = None
            for workshop_idx in led_by_person.get(participant_idx, set()):
                if solver.Value(workshop_in_track[(workshop_idx, track_idx)]):
                    led_workshop_idx = workshop_idx
                    break
            if led_workshop_idx is not None:
                assignment = workshop_assignments[led_workshop_idx]
                schedule_items.append(
                    {
                        "track": track_name,
                        "mode": "leader",
                        "workshop_id": assignment["workshop_id"],
                        "workshop_title": assignment["title"],
                        "room": assignment["room"],
                    }
                )
                continue

            attended_workshop_idx = None
            for workshop_idx in range(num_workshops):
                if solver.Value(attendance[(participant_idx, workshop_idx, track_idx)]):
                    attended_workshop_idx = workshop_idx
                    break
            if attended_workshop_idx is None:
                raise RuntimeError(
                    f"Participant {participant['id']} has no assignment in {track_name}."
                )
            assignment = workshop_assignments[attended_workshop_idx]
            rank = preference_rank.get((participant_idx, attended_workshop_idx))
            if rank is None:
                unchosen_assignments += 1
            else:
                rank_hits[rank] += 1
                achieved_ranks.append(rank)
            schedule_items.append(
                {
                    "track": track_name,
                    "mode": "attendee",
                    "workshop_id": assignment["workshop_id"],
                    "workshop_title": assignment["title"],
                    "room": assignment["room"],
                    "preference_rank": rank,
                }
            )
        participant_schedules.append(
            {
                "id": participant["id"],
                "name": participant["name"],
                "schedule": schedule_items,
                "achieved_preference_ranks": achieved_ranks,
            }
        )

    return {
        "status": status_name,
        "objective_value": int(solver.ObjectiveValue()),
        "tracks": tracks_output,
        "participants": participant_schedules,
        "stats": {
            "rank_hits": rank_hits,
            "unchosen_assignments": unchosen_assignments,
            "total_attendee_assignments": sum(rank_hits.values()) + unchosen_assignments,
        },
    }


def render_text_report(result: dict[str, Any]) -> str:
    if "error" in result:
        return f"Status: {result['status']}\nError: {result['error']}\n"

    lines = [
        f"Status: {result['status']}",
        f"Objective value: {result['objective_value']}",
        "",
        "Preference summary:",
    ]
    for rank, hits in result["stats"]["rank_hits"].items():
        lines.append(f"  Rank {rank}: {hits}")
    lines.append(f"  Unchosen fallback assignments: {result['stats']['unchosen_assignments']}")
    lines.append("")
    lines.append("Schedule by track:")

    for track in result["tracks"]:
        lines.append(f"- {track['track']}")
        for room_entry in track["rooms"]:
            workshop = room_entry["workshop"]
            if workshop is None:
                lines.append(
                    f"  {room_entry['room']} ({room_entry['capacity']}): no workshop assigned"
                )
                continue
            leaders = ", ".join(leader["name"] for leader in workshop["leaders"])
            lines.append(
                "  "
                f"{room_entry['room']} ({room_entry['capacity']}): "
                f"{workshop['title']} [{workshop['workshop_id']}] | "
                f"Leitung: {leaders} | "
                f"Belegung: {workshop['occupancy']}/{room_entry['capacity']}"
            )

    lines.append("")
    lines.append("Participant schedules:")
    for participant in result["participants"]:
        pieces = []
        for item in participant["schedule"]:
            if item["mode"] == "leader":
                pieces.append(
                    f"{item['track']}: LEITET {item['workshop_title']} ({item['room']})"
                )
            else:
                rank = item.get("preference_rank")
                rank_text = f" Rang {rank}" if rank is not None else " ohne Wunsch"
                pieces.append(
                    f"{item['track']}: {item['workshop_title']} ({item['room']},{rank_text})"
                )
        lines.append(f"- {participant['name']}: " + " | ".join(pieces))

    lines.append("")
    return "\n".join(lines)


def write_optional_output(path: str | None, content: str) -> None:
    if path:
        Path(path).write_text(content)


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Optimize workshop, room and participant assignments."
    )
    parser.add_argument("input_path", help="Path to the JSON or Excel input file.")
    parser.add_argument("--output-json", help="Optional JSON output path.")
    parser.add_argument("--output-text", help="Optional text report output path.")
    return parser.parse_args()


def main() -> int:
    args = parse_args()
    try:
        data = load_data(Path(args.input_path))
        result = solve_schedule(data)
    except InputError as exc:
        print(f"Input error: {exc}")
        return 2

    json_output = json.dumps(result, indent=2, ensure_ascii=True) + "\n"
    text_output = render_text_report(result)

    print(text_output)
    write_optional_output(args.output_json, json_output)
    write_optional_output(args.output_text, text_output)
    return 0 if "error" not in result else 1


if __name__ == "__main__":
    raise SystemExit(main())
