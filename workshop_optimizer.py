from __future__ import annotations

import argparse
import json
import math
import re
from collections import defaultdict
from pathlib import Path
from typing import Any

import pandas as pd
from ortools.sat.python import cp_model


DEFAULT_PREFERENCE_WEIGHTS = [100, 70, 45, 25, 10, 5, 4, 3, 2]
DEFAULT_PENALTY_BY_RANK = [0, 1, 3, 6, 10, 15, 21, 28, 36]
UNCHOSEN_PENALTY = 45
MAX_WORKSHOPS_LED_PER_PERSON = 3
OPTIMIZATION_MODES = {"preference", "fairness"}


class InputError(ValueError):
    def __init__(self, errors: str | list[str]):
        if isinstance(errors, str):
            errors = [errors]
        self.errors = [error for error in errors if error]
        message = "\n".join(
            f"{index}. {error}" for index, error in enumerate(self.errors, start=1)
        )
        super().__init__(message)


def normalize_cell(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, float) and pd.isna(value):
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    if pd.isna(value):
        return ""
    return str(value).strip()


def split_csv_cell(value: Any) -> list[str]:
    raw = normalize_cell(value)
    if not raw:
        return []
    return [part.strip() for part in raw.split(",") if part.strip()]


def compact_header(value: Any) -> str:
    return re.sub(r"[^a-z0-9]+", "", normalize_cell(value).lower())


def find_column(dataframe: pd.DataFrame, *aliases: str) -> Any | None:
    columns_by_name = {compact_header(column): column for column in dataframe.columns}
    for alias in aliases:
        column = columns_by_name.get(compact_header(alias))
        if column is not None:
            return column
    return None


def find_numbered_columns(
    dataframe: pd.DataFrame,
    *prefixes: str,
) -> list[Any]:
    compact_prefixes = tuple(compact_header(prefix) for prefix in prefixes)
    numbered_columns: list[tuple[int, Any]] = []
    for column in dataframe.columns:
        header = compact_header(column)
        for prefix in compact_prefixes:
            match = re.fullmatch(rf"{re.escape(prefix)}(\d+)", header)
            if match:
                numbered_columns.append((int(match.group(1)), column))
                break
    numbered_columns.sort()
    ranks = [rank for rank, _ in numbered_columns]
    if ranks and ranks != list(range(1, max(ranks) + 1)):
        raise InputError(
            f"Numbered columns for {prefixes[0]!r} must start at 1, be unique, "
            "and have no gaps."
        )
    return [column for _, column in numbered_columns]


def read_excel_data(path: Path) -> dict[str, Any]:
    try:
        workbook = pd.read_excel(path, sheet_name=None, engine="openpyxl")
    except Exception as exc:
        raise InputError(f"Excel file could not be read: {exc}") from exc

    errors: list[str] = []
    warnings: list[str] = []
    sheet_lookup = {normalize_cell(sheet).casefold(): sheet for sheet in workbook}
    missing_sheets = [
        name for name in ("Rooms", "Workshops", "Participants")
        if name.casefold() not in sheet_lookup
    ]
    errors.extend(
        f"Required Excel sheet is missing: {name}" for name in missing_sheets
    )

    def optional_sheet(name: str) -> pd.DataFrame | None:
        actual_name = sheet_lookup.get(name.casefold())
        if actual_name is None:
            return None
        return workbook[actual_name].fillna("")

    tracks_df = optional_sheet("Tracks")
    rooms_df = optional_sheet("Rooms")
    workshops_df = optional_sheet("Workshops")
    participants_df = optional_sheet("Participants")
    settings_df = optional_sheet("Settings")
    rooms_sheet_missing = rooms_df is None
    workshops_sheet_missing = workshops_df is None
    participants_sheet_missing = participants_df is None
    if rooms_df is None:
        rooms_df = pd.DataFrame()
    if workshops_df is None:
        workshops_df = pd.DataFrame()
    if participants_df is None:
        participants_df = pd.DataFrame()

    tracks: list[str] = []
    if tracks_df is not None:
        track_column = find_column(tracks_df, "track_name", "track name")
        if track_column is None:
            errors.append("Sheet 'Tracks' must contain a 'track_name' column.")
        else:
            tracks = [
                normalize_cell(value)
                for value in tracks_df[track_column]
                if normalize_cell(value)
            ]
    if not tracks:
        tracks = [f"Schiene {index}" for index in range(1, 5)]

    settings: dict[str, str] = {}
    if settings_df is not None:
        key_column = find_column(settings_df, "key")
        value_column = find_column(settings_df, "value")
        if key_column is None:
            errors.append("Sheet 'Settings' must contain a 'key' column.")
        if value_column is None:
            errors.append("Sheet 'Settings' must contain a 'value' column.")
        if key_column is not None and value_column is not None:
            for _, row in settings_df.iterrows():
                key = normalize_cell(row[key_column])
                if key:
                    settings[key] = normalize_cell(row[value_column])

    preference_weights = DEFAULT_PREFERENCE_WEIGHTS
    if settings.get("preference_weights"):
        try:
            preference_weights = [
                int(part.strip())
                for part in settings["preference_weights"].split(",")
                if part.strip()
            ]
        except ValueError:
            errors.append(
                "Setting 'preference_weights' must be a comma-separated list "
                "of integers."
            )
            preference_weights = DEFAULT_PREFERENCE_WEIGHTS
        if not preference_weights:
            errors.append("Setting 'preference_weights' must not be empty.")
            preference_weights = DEFAULT_PREFERENCE_WEIGHTS

    solver: dict[str, Any] = {}
    for setting_name in ("time_limit_seconds", "num_workers"):
        if not settings.get(setting_name):
            continue
        try:
            solver[setting_name] = int(float(settings[setting_name]))
        except (ValueError, OverflowError):
            errors.append(f"Setting {setting_name!r} must be numeric.")
    if settings.get("optimization_mode"):
        solver["optimization_mode"] = settings["optimization_mode"].casefold()

    rooms: list[dict[str, Any]] = []
    room_columns = {
        name: find_column(rooms_df, name) for name in ("id", "name", "capacity")
    }
    for name, column in room_columns.items():
        if column is None and not rooms_sheet_missing:
            errors.append(f"Sheet 'Rooms' is missing required column {name!r}.")
    if all(column is not None for column in room_columns.values()):
        for row_index, (_, row) in enumerate(rooms_df.iterrows(), start=2):
            room_id = normalize_cell(row[room_columns["id"]])
            room_name = normalize_cell(row[room_columns["name"]])
            capacity_raw = normalize_cell(row[room_columns["capacity"]])
            if not room_id and not room_name and not capacity_raw:
                continue
            row_errors = []
            if not room_id:
                row_errors.append("id")
            if not room_name:
                row_errors.append("name")
            if not capacity_raw:
                row_errors.append("capacity")
            if row_errors:
                errors.append(
                    f"Rooms row {row_index} is missing: {', '.join(row_errors)}."
                )
                continue
            try:
                capacity = int(float(capacity_raw))
            except (ValueError, OverflowError):
                errors.append(
                    f"Rooms row {row_index} has invalid capacity {capacity_raw!r}."
                )
                continue
            rooms.append({"id": room_id, "name": room_name, "capacity": capacity})

    workshops: list[dict[str, Any]] = []
    workshop_id_column = find_column(workshops_df, "workshop_id", "workshop id")
    title_column = find_column(workshops_df, "title")
    if workshop_id_column is None and not workshops_sheet_missing:
        errors.append("Sheet 'Workshops' is missing required column 'workshop_id'.")
    if title_column is None and not workshops_sheet_missing:
        errors.append("Sheet 'Workshops' is missing required column 'title'.")
    try:
        leader_columns = find_numbered_columns(workshops_df, "leader")
    except InputError as exc:
        errors.extend(exc.errors)
        leader_columns = []
    leader_ids_column = find_column(workshops_df, "leader_ids", "leader ids")
    fixed_track_column = find_column(workshops_df, "fixed_track", "fixed track")
    fixed_room_column = find_column(workshops_df, "fixed_room", "fixed room")
    if workshop_id_column is not None and title_column is not None:
        for row_index, (_, row) in enumerate(workshops_df.iterrows(), start=2):
            workshop_id = normalize_cell(row[workshop_id_column])
            title = normalize_cell(row[title_column])
            if not workshop_id and not title:
                continue
            missing_values = []
            if not workshop_id:
                missing_values.append("workshop_id")
            if not title:
                missing_values.append("title")
            if missing_values:
                errors.append(
                    f"Workshops row {row_index} is missing: "
                    f"{', '.join(missing_values)}."
                )
                continue
            leaders = (
                split_csv_cell(row[leader_ids_column])
                if leader_ids_column is not None
                else []
            )
            if not leaders:
                for column in leader_columns:
                    leaders.extend(split_csv_cell(row[column]))
            workshop: dict[str, Any] = {
                "id": workshop_id,
                "title": title,
                "leaders": leaders,
            }
            fixed_track = (
                normalize_cell(row[fixed_track_column])
                if fixed_track_column is not None
                else ""
            )
            fixed_room = (
                normalize_cell(row[fixed_room_column])
                if fixed_room_column is not None
                else ""
            )
            if fixed_track:
                workshop["fixed_track"] = fixed_track
            if fixed_room:
                workshop["fixed_room"] = fixed_room
            workshops.append(workshop)

    participant_id_column = find_column(
        participants_df,
        "participant_id",
        "participant id",
    )
    name_column = find_column(participants_df, "name")
    email_column = find_column(participants_df, "email", "e-mail")
    if name_column is None and not participants_sheet_missing:
        errors.append("Sheet 'Participants' must contain a 'Name' column.")
    if (
        participant_id_column is None
        and email_column is None
        and not participants_sheet_missing
    ):
        errors.append(
            "Sheet 'Participants' must contain either 'participant_id' or 'Email'."
        )
    try:
        choice_columns = find_numbered_columns(participants_df, "choice", "priority")
    except InputError as exc:
        errors.extend(exc.errors)
        choice_columns = []
    try:
        hosted_columns = find_numbered_columns(
            participants_df,
            "Hosted/Co-hosted",
        )
    except InputError as exc:
        errors.extend(exc.errors)
        hosted_columns = []
    if not choice_columns and not participants_sheet_missing:
        errors.append("Sheet 'Participants' contains no Choice/Priority columns.")

    participant_records: dict[str, tuple[int, dict[str, Any], list[str]]] = {}
    duplicate_participant_ids: set[str] = set()
    if name_column is not None and (
        participant_id_column is not None or email_column is not None
    ):
        for row_index, (_, row) in enumerate(participants_df.iterrows(), start=2):
            if participant_id_column is not None:
                participant_id = normalize_cell(row[participant_id_column])
                identifier_name = "participant_id"
            else:
                participant_id = normalize_cell(row[email_column]).casefold()
                identifier_name = "Email"
            name = normalize_cell(row[name_column])
            if not participant_id and not name:
                continue
            missing_values = []
            if not participant_id:
                missing_values.append(identifier_name)
            if not name:
                missing_values.append("Name")
            if missing_values:
                errors.append(
                    f"Participants row {row_index} is missing: "
                    f"{', '.join(missing_values)}."
                )
                continue
            choices = [normalize_cell(row[column]) for column in choice_columns]
            choices = [choice for choice in choices if choice]
            hosted_workshops = [
                normalize_cell(row[column]) for column in hosted_columns
            ]
            hosted_workshops = [
                workshop_id for workshop_id in hosted_workshops if workshop_id
            ]
            if len(set(hosted_workshops)) != len(hosted_workshops):
                errors.append(
                    f"Participant {participant_id} has duplicate "
                    "Hosted/Co-hosted entries."
                )
                hosted_workshops = list(dict.fromkeys(hosted_workshops))
            participant = {
                "id": participant_id,
                "name": name,
                "choices": choices,
                "hosted_workshops": hosted_workshops,
            }
            if participant_id in participant_records:
                duplicate_participant_ids.add(participant_id)
            participant_records[participant_id] = (
                row_index,
                participant,
                hosted_workshops,
            )

    ordered_records = sorted(participant_records.values(), key=lambda item: item[0])
    participants = [record[1] for record in ordered_records]
    workshop_by_id = {workshop["id"]: workshop for workshop in workshops}
    for _, participant, hosted_workshops in ordered_records:
        for workshop_id in hosted_workshops:
            workshop = workshop_by_id.get(workshop_id)
            if workshop is None:
                errors.append(
                    f"Participant {participant['id']} hosts unknown workshop "
                    f"{workshop_id!r}."
                )
                continue
            if participant["id"] not in workshop["leaders"]:
                workshop["leaders"].append(participant["id"])

    if duplicate_participant_ids:
        duplicate_list = ", ".join(sorted(duplicate_participant_ids))
        warnings.append(
            "Duplicate participant emails/IDs found; the last spreadsheet row was used: "
            f"{duplicate_list}"
        )

    return {
        "tracks": tracks,
        "rooms": rooms,
        "workshops": workshops,
        "participants": participants,
        "preference_weights": preference_weights,
        "solver": solver,
        "warnings": warnings,
        "_input_errors": errors,
    }


def load_data(path: Path) -> dict[str, Any]:
    try:
        if path.suffix.lower() in {".xlsx", ".xlsm"}:
            data = read_excel_data(path)
        else:
            data = json.loads(path.read_text())
    except InputError:
        raise
    except (OSError, json.JSONDecodeError) as exc:
        raise InputError(f"Input file could not be read: {exc}") from exc

    if not isinstance(data, dict):
        raise InputError("The input root must be an object.")

    errors: list[str] = []
    raw_input_errors = data.get("_input_errors", [])
    if isinstance(raw_input_errors, list):
        errors.extend(str(error) for error in raw_input_errors if error)
    elif raw_input_errors is not None:
        errors.append("Field '_input_errors' must be a list when provided.")

    warnings: list[str] = []
    raw_warnings = data.get("warnings", [])
    if isinstance(raw_warnings, list):
        if any(not isinstance(warning, str) for warning in raw_warnings):
            errors.append("Field 'warnings' must contain only text values.")
        warnings.extend(
            warning for warning in raw_warnings if isinstance(warning, str) and warning
        )
    elif raw_warnings is not None:
        errors.append("Field 'warnings' must be a list when provided.")
    tracks = data.get("tracks")
    if tracks is None:
        track_count = data.get("track_count", 4)
        if isinstance(track_count, int) and track_count > 0:
            tracks = [f"Schiene {index}" for index in range(1, track_count + 1)]
        else:
            errors.append("Field 'track_count' must be a positive integer.")
            tracks = []
    if not isinstance(tracks, list) or not tracks:
        errors.append("At least one track is required.")
        tracks = []

    rooms = data.get("rooms", [])
    workshops = data.get("workshops", [])
    participants = data.get("participants", [])
    if not isinstance(rooms, list):
        errors.append("Field 'rooms' must be a list.")
        rooms = []
    if not isinstance(workshops, list):
        errors.append("Field 'workshops' must be a list.")
        workshops = []
    if not isinstance(participants, list):
        errors.append("Field 'participants' must be a list.")
        participants = []
    if not rooms:
        errors.append("At least one room is required.")
    if not workshops:
        errors.append("At least one workshop is required.")
    if not participants:
        errors.append("At least one participant is required.")

    preference_weights = data.get(
        "preference_weights", DEFAULT_PREFERENCE_WEIGHTS
    )
    if (
        not isinstance(preference_weights, list)
        or not preference_weights
        or any(
            not isinstance(weight, int) or isinstance(weight, bool) or weight <= 0
            for weight in preference_weights
        )
    ):
        errors.append(
            "Field 'preference_weights' must be a non-empty list of positive integers."
        )
        preference_weights = DEFAULT_PREFERENCE_WEIGHTS
    required_choice_count = len(preference_weights)

    room_ids: set[str] = set()
    room_names: set[str] = set()
    valid_rooms: list[dict[str, Any]] = []
    for index, room in enumerate(rooms, start=1):
        if not isinstance(room, dict):
            errors.append(f"Room entry {index} must be an object.")
            continue
        room_id = normalize_cell(room.get("id"))
        room_name = normalize_cell(room.get("name"))
        capacity = room.get("capacity")
        if not room_id:
            errors.append(f"Room entry {index} has no id.")
        elif room_id in room_ids:
            errors.append(f"Duplicate room id: {room_id}")
        else:
            room_ids.add(room_id)
        if not room_name:
            errors.append(f"Room {room_id or index} has no name.")
        else:
            room_names.add(room_name)
        if not isinstance(capacity, int) or isinstance(capacity, bool) or capacity <= 0:
            errors.append(f"Room {room_id or index} must have a positive integer capacity.")
        if (
            room_id
            and room_name
            and isinstance(capacity, int)
            and not isinstance(capacity, bool)
            and capacity > 0
        ):
            valid_rooms.append({**room, "id": room_id, "name": room_name})

    all_workshop_ids: set[str] = set()
    valid_workshops: list[dict[str, Any]] = []
    cancelled_workshops: list[dict[str, Any]] = []
    for index, workshop in enumerate(workshops, start=1):
        if not isinstance(workshop, dict):
            errors.append(f"Workshop entry {index} must be an object.")
            continue
        workshop_id = normalize_cell(workshop.get("id"))
        title = normalize_cell(workshop.get("title"))
        leaders = workshop.get("leaders", [])
        if not workshop_id:
            errors.append(f"Workshop entry {index} has no id.")
            continue
        if workshop_id in all_workshop_ids:
            errors.append(f"Duplicate workshop id: {workshop_id}")
        all_workshop_ids.add(workshop_id)
        if not title:
            errors.append(f"Workshop {workshop_id} has no title.")
        if not isinstance(leaders, list):
            errors.append(f"Workshop {workshop_id} field 'leaders' must be a list.")
            leaders = []
        leaders = [normalize_cell(leader_id) for leader_id in leaders if normalize_cell(leader_id)]
        if len(set(leaders)) != len(leaders):
            errors.append(f"Workshop {workshop_id} has duplicate leaders.")
            leaders = list(dict.fromkeys(leaders))
        normalized_workshop = {
            **workshop,
            "id": workshop_id,
            "title": title,
            "leaders": leaders,
        }
        if leaders:
            valid_workshops.append(normalized_workshop)
        else:
            cancelled_workshops.append(normalized_workshop)

    participant_ids: set[str] = set()
    valid_participants: list[dict[str, Any]] = []
    unhosted_choice_ids: set[str] = set()
    for index, participant in enumerate(participants, start=1):
        if not isinstance(participant, dict):
            errors.append(f"Participant entry {index} must be an object.")
            continue
        participant_id = normalize_cell(participant.get("id"))
        name = normalize_cell(participant.get("name"))
        choices = participant.get("choices", [])
        if not participant_id:
            errors.append(f"Participant entry {index} has no id/email.")
            continue
        if participant_id in participant_ids:
            errors.append(f"Duplicate participant id/email: {participant_id}")
        participant_ids.add(participant_id)
        if not name:
            errors.append(f"Participant {participant_id} has no name.")
        if not isinstance(choices, list):
            errors.append(f"Participant {participant_id} field 'choices' must be a list.")
            choices = []
        choices = [normalize_cell(choice) for choice in choices if normalize_cell(choice)]
        if len(choices) != required_choice_count:
            errors.append(
                f"Participant {participant_id} must have exactly "
                f"{required_choice_count} prioritized workshop choices; "
                f"found {len(choices)}."
            )
        if len(set(choices)) != len(choices):
            errors.append(
                f"Participant {participant_id} has duplicate workshop choices."
            )
        unhosted_choice_ids.update(set(choices) - all_workshop_ids)
        valid_participants.append(
            {
                **participant,
                "id": participant_id,
                "name": name,
                "submitted_choices": choices,
            }
        )

    cancelled_workshops.extend(
        {"id": workshop_id, "title": workshop_id, "leaders": []}
        for workshop_id in sorted(unhosted_choice_ids)
    )

    led_workshops_by_person: dict[str, list[str]] = defaultdict(list)
    for workshop in valid_workshops:
        unknown_leaders = sorted(set(workshop["leaders"]) - participant_ids)
        if unknown_leaders:
            errors.append(
                f"Workshop {workshop['id']} has unknown leaders: {unknown_leaders}"
            )
        for leader_id in workshop["leaders"]:
            led_workshops_by_person[leader_id].append(workshop["id"])
        fixed_track = workshop.get("fixed_track")
        if fixed_track and fixed_track not in tracks:
            errors.append(
                f"Workshop {workshop['id']} references unknown track {fixed_track!r}."
            )
        fixed_room = workshop.get("fixed_room")
        if fixed_room and fixed_room not in room_ids and fixed_room not in room_names:
            errors.append(
                f"Workshop {workshop['id']} references unknown room {fixed_room!r}."
            )

    for participant_id, led_workshops in led_workshops_by_person.items():
        if len(led_workshops) > MAX_WORKSHOPS_LED_PER_PERSON:
            errors.append(
                f"Participant {participant_id} leads {len(led_workshops)} workshops "
                f"({', '.join(led_workshops)}), but at most "
                f"{MAX_WORKSHOPS_LED_PER_PERSON} are allowed."
            )
        if tracks and len(led_workshops) > len(tracks):
            errors.append(
                f"Participant {participant_id} leads {len(led_workshops)} workshops, "
                f"but there are only {len(tracks)} tracks."
            )

    max_slots = len(tracks) * len(valid_rooms)
    if valid_workshops and len(valid_workshops) > max_slots:
        errors.append(
            f"There are {len(valid_workshops)} active workshops but only "
            f"{max_slots} available slots."
        )
    if workshops and not valid_workshops:
        errors.append("All workshops are without hosts; no schedule can be calculated.")

    solver_config = data.get("solver", {})
    if solver_config is None:
        solver_config = {}
    if not isinstance(solver_config, dict):
        errors.append("Field 'solver' must be an object when provided.")
        solver_config = {}
    else:
        solver_config = dict(solver_config)
    time_limit = solver_config.get("time_limit_seconds", 30)
    if (
        isinstance(time_limit, bool)
        or not isinstance(time_limit, (int, float))
        or not math.isfinite(time_limit)
        or time_limit <= 0
    ):
        errors.append("Solver setting 'time_limit_seconds' must be a positive number.")
    workers = solver_config.get("num_workers", 8)
    if isinstance(workers, bool) or not isinstance(workers, int) or workers <= 0:
        errors.append("Solver setting 'num_workers' must be a positive integer.")
    optimization_mode = solver_config.get("optimization_mode", "preference")
    if not isinstance(optimization_mode, str):
        errors.append("Solver setting 'optimization_mode' must be text.")
        optimization_mode = "preference"
    optimization_mode = optimization_mode.casefold()
    if optimization_mode not in OPTIMIZATION_MODES:
        errors.append(
            "Solver setting 'optimization_mode' must be one of: "
            f"{sorted(OPTIMIZATION_MODES)}"
        )
        optimization_mode = "preference"
    solver_config["optimization_mode"] = optimization_mode

    unique_errors = list(dict.fromkeys(errors))
    if unique_errors:
        raise InputError(unique_errors)

    cancelled_ids = {workshop["id"] for workshop in cancelled_workshops}
    for workshop in cancelled_workshops:
        warnings.append(
            f"Kein Host fuer {workshop['id']}: Workshop faellt aus; "
            "nachfolgende Prioritaeten ruecken auf."
        )
    for participant in valid_participants:
        submitted_choices = participant["submitted_choices"]
        participant["cancelled_choices"] = [
            choice for choice in submitted_choices if choice in cancelled_ids
        ]
        participant["choices"] = [
            choice for choice in submitted_choices if choice not in cancelled_ids
        ]

    data["tracks"] = tracks
    data["rooms"] = valid_rooms
    data["workshops"] = valid_workshops
    data["cancelled_workshops"] = [
        {"id": workshop["id"], "title": workshop["title"]}
        for workshop in cancelled_workshops
    ]
    data["participants"] = valid_participants
    data["preference_weights"] = preference_weights
    data["solver"] = solver_config
    data["warnings"] = warnings
    data.pop("_input_errors", None)
    return data


def solve_schedule(data: dict[str, Any]) -> dict[str, Any]:
    tracks = data["tracks"]
    rooms = data["rooms"]
    workshops = data["workshops"]
    participants = data["participants"]
    preference_weights = data["preference_weights"]
    solver_config = data.get("solver", {})
    optimization_mode = solver_config.get("optimization_mode", "preference")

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
        for track_idx in range(num_tracks):
            attendee_count = sum(
                attendance[(participant_idx, workshop_idx, track_idx)]
                for participant_idx in range(num_participants)
            )
            for room_idx, room in enumerate(rooms):
                model.Add(
                    attendee_count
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

    preference_terms: list[cp_model.LinearExpr] = []
    penalty_terms_by_person: dict[int, list[cp_model.LinearExpr]] = defaultdict(list)
    unchosen_terms_by_person: dict[int, list[cp_model.LinearExpr]] = defaultdict(list)
    for participant_idx in range(num_participants):
        for workshop_idx in range(num_workshops):
            score = preference_score.get((participant_idx, workshop_idx), 0)
            rank = preference_rank.get((participant_idx, workshop_idx))
            penalty = (
                DEFAULT_PENALTY_BY_RANK[
                    min(rank - 1, len(DEFAULT_PENALTY_BY_RANK) - 1)
                ]
                if rank is not None
                else UNCHOSEN_PENALTY
            )
            for track_idx in range(num_tracks):
                attendance_var = attendance[(participant_idx, workshop_idx, track_idx)]
                if score > 0:
                    preference_terms.append(score * attendance_var)
                penalty_terms_by_person[participant_idx].append(penalty * attendance_var)
                if rank is None:
                    unchosen_terms_by_person[participant_idx].append(attendance_var)

    preference_objective = sum(preference_terms)
    if optimization_mode == "preference":
        model.Maximize(preference_objective)
    else:
        max_person_penalty = model.NewIntVar(
            0,
            num_tracks * UNCHOSEN_PENALTY,
            "max_person_penalty",
        )
        for participant_idx in range(num_participants):
            person_penalty = sum(penalty_terms_by_person[participant_idx])
            model.Add(person_penalty <= max_person_penalty)

        total_unchosen = sum(
            sum(unchosen_terms_by_person[participant_idx])
            for participant_idx in range(num_participants)
        )
        max_preference_objective = (
            num_participants * num_tracks * max(preference_weights)
            if preference_weights
            else 0
        )
        max_unchosen_assignments = num_participants * num_tracks
        unchosen_weight = max_preference_objective + 1
        max_penalty_weight = (
            max_unchosen_assignments * unchosen_weight
            + max_preference_objective
            + 1
        )
        model.Maximize(
            preference_objective
            - max_penalty_weight * max_person_penalty
            - unchosen_weight * total_unchosen
        )

    solver = cp_model.CpSolver()
    solver.parameters.max_time_in_seconds = solver_config.get("time_limit_seconds", 30)
    solver.parameters.num_search_workers = solver_config.get("num_workers", 8)

    status = solver.Solve(model)
    status_name = solver.StatusName(status)
    if status not in (cp_model.OPTIMAL, cp_model.FEASIBLE):
        return {
            "status": status_name,
            "error": "No feasible schedule found.",
            "input_warnings": data.get("warnings", []),
            "cancelled_workshops": data.get("cancelled_workshops", []),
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
            "leader_count": len(workshop["leaders"]),
            "occupancy": len(attendees),
            "people_in_room": len(attendees) + len(workshop["leaders"]),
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
    participants_with_unchosen = 0
    max_person_penalty_result = 0
    participant_schedules = []
    for participant_idx, participant in enumerate(participants):
        schedule_items = []
        achieved_ranks = []
        person_penalty = 0
        person_unchosen = 0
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
                person_unchosen += 1
                person_penalty += UNCHOSEN_PENALTY
            else:
                rank_hits[rank] += 1
                achieved_ranks.append(rank)
                person_penalty += DEFAULT_PENALTY_BY_RANK[
                    min(rank - 1, len(DEFAULT_PENALTY_BY_RANK) - 1)
                ]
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
        if person_unchosen:
            participants_with_unchosen += 1
        max_person_penalty_result = max(max_person_penalty_result, person_penalty)
        participant_schedules.append(
            {
                "id": participant["id"],
                "name": participant["name"],
                "schedule": schedule_items,
                "achieved_preference_ranks": achieved_ranks,
                "penalty": person_penalty,
                "unchosen_assignments": person_unchosen,
            }
        )

    objective_value = sum(
        hits * preference_weights[rank - 1] for rank, hits in rank_hits.items()
    )
    return {
        "status": status_name,
        "optimization_mode": optimization_mode,
        "objective_value": objective_value,
        "solver_objective_value": int(solver.ObjectiveValue()),
        "input_warnings": data.get("warnings", []),
        "cancelled_workshops": data.get("cancelled_workshops", []),
        "tracks": tracks_output,
        "participants": participant_schedules,
        "stats": {
            "rank_hits": rank_hits,
            "unchosen_assignments": unchosen_assignments,
            "participants_with_unchosen": participants_with_unchosen,
            "max_person_penalty": max_person_penalty_result,
            "total_attendee_assignments": sum(rank_hits.values()) + unchosen_assignments,
        },
    }


def render_text_report(result: dict[str, Any]) -> str:
    if "error" in result:
        return f"Status: {result['status']}\nError: {result['error']}\n"

    lines = [
        f"Status: {result['status']}",
        f"Optimization mode: {result.get('optimization_mode', 'preference')}",
        f"Objective value: {result['objective_value']}",
        "Maximum preference deviation points: "
        f"{result['stats'].get('max_person_penalty', 0)}",
        "",
        "Preference summary:",
    ]
    for rank, hits in result["stats"]["rank_hits"].items():
        lines.append(f"  Rank {rank}: {hits}")
    lines.append(f"  Unchosen fallback assignments: {result['stats']['unchosen_assignments']}")
    lines.append(
        "  Participants with unchosen fallback: "
        f"{result['stats'].get('participants_with_unchosen', 0)}"
    )
    lines.append("")
    if result.get("input_warnings"):
        lines.append("Notes:")
        for warning in result["input_warnings"]:
            lines.append(f"  - {warning}")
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
                f"Teilnehmende: {workshop['attendee_count']}/"
                f"{room_entry['capacity']} | Leitungen: {workshop['leader_count']}"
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
