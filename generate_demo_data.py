from __future__ import annotations

import argparse
import json
import math
import random
from pathlib import Path

import pandas as pd


PREFERENCE_WEIGHT_SCALE = [100, 70, 45, 25, 10, 5, 4, 3, 2, 1]

ROOM_NAMES = [
    "Aula",
    "Atelier",
    "Werkraum",
    "Seminar 1",
    "Seminar 2",
    "Forum",
    "Studio",
    "Labor",
    "Bibliothek",
    "Raum Blau",
    "Raum Gruen",
    "Raum Gelb",
    "Raum Rot",
    "Raum Nord",
    "Raum Sued",
]

THEMES = {
    "Kreativ": [
        "Visual Storytelling",
        "Collage und Haltung",
        "Impro zum Aufwaermen",
        "Kreative Schreibimpulse",
        "Sketchnotes fuer Teams",
    ],
    "Digital": [
        "KI im Workshop",
        "Podcasting Basics",
        "Datenschutz praktisch",
        "Digitale Tools ohne Overload",
        "Prompting fuer Einsteiger",
    ],
    "Kooperation": [
        "Konflikte klaeren",
        "Moderation in schwierigen Gruppen",
        "Peer-Learning gut designen",
        "Feedback ohne Abwehr",
        "Entscheiden mit vielen Interessen",
    ],
    "Praxis": [
        "Projekte sichtbar machen",
        "Energizer mit wenig Material",
        "Barrierearm moderieren",
        "Outdoormethoden fuer Gruppen",
        "Zeitmanagement im Workshop",
    ],
}


def build_preference_weights(choice_count: int) -> list[int]:
    return PREFERENCE_WEIGHT_SCALE[:choice_count]


def validate_generation_settings(
    workshop_count: int,
    choice_count: int,
    track_count: int,
    participant_count: int,
) -> None:
    if workshop_count < 2:
        raise ValueError("workshop_count must be at least 2.")
    if not 1 <= choice_count <= 10:
        raise ValueError("choice_count must be between 1 and 10.")
    if track_count < 1:
        raise ValueError("track_count must be at least 1.")
    if track_count > workshop_count:
        raise ValueError("track_count must not be greater than workshop_count.")
    if participant_count < workshop_count:
        raise ValueError("participant_count must be at least workshop_count.")
    if choice_count > workshop_count - 1:
        raise ValueError("choice_count must not exceed workshop_count - 1.")


def build_tracks(track_count: int) -> list[str]:
    return [f"Schiene {index}" for index in range(1, track_count + 1)]


def build_rooms(
    workshop_count: int,
    track_count: int,
    participant_count: int,
) -> list[dict]:
    room_count = math.ceil(workshop_count / track_count)
    min_workshops_per_track = workshop_count // track_count
    target_total_capacity = math.ceil(participant_count * 1.15)
    capacity_per_room = max(
        math.ceil(participant_count / min_workshops_per_track),
        math.ceil(target_total_capacity / room_count),
    )

    rooms = []
    for index in range(1, room_count + 1):
        name = ROOM_NAMES[index - 1] if index <= len(ROOM_NAMES) else f"Raum {index}"
        rooms.append({"id": f"r{index}", "name": name, "capacity": capacity_per_room})
    return rooms


def build_workshop_titles(workshop_count: int) -> list[tuple[str, str]]:
    workshop_titles: list[tuple[str, str]] = []
    for theme, titles in THEMES.items():
        for title in titles:
            workshop_titles.append((theme, title))

    generated_title_number = 1
    generated_title_types = [
        "Praxislabor",
        "Methodenwerkstatt",
        "Transferwerkstatt",
        "Impulsrunde",
    ]
    theme_names = list(THEMES)
    while len(workshop_titles) < workshop_count:
        theme = theme_names[len(workshop_titles) % len(theme_names)]
        title_type = generated_title_types[
            (generated_title_number - 1) % len(generated_title_types)
        ]
        workshop_titles.append(
            (theme, f"{theme} {title_type} {generated_title_number:02d}")
        )
        generated_title_number += 1

    return workshop_titles[:workshop_count]


def weighted_sample_without_replacement(
    items: list[tuple[str, float]], k: int, rng: random.Random
) -> list[str]:
    pool = items[:]
    result: list[str] = []
    while pool and len(result) < k:
        total = sum(weight for _, weight in pool)
        pick = rng.uniform(0, total)
        upto = 0.0
        for idx, (item, weight) in enumerate(pool):
            upto += weight
            if upto >= pick:
                result.append(item)
                pool.pop(idx)
                break
    return result


def build_demo_data(
    workshop_count: int = 20,
    choice_count: int = 9,
    track_count: int = 4,
    participant_count: int = 60,
    seed: int = 7,
) -> dict:
    validate_generation_settings(
        workshop_count=workshop_count,
        choice_count=choice_count,
        track_count=track_count,
        participant_count=participant_count,
    )
    rng = random.Random(seed)

    participants = [
        {"id": f"p{i:02d}", "name": f"Person {i:02d}"}
        for i in range(1, participant_count + 1)
    ]
    participant_ids = [participant["id"] for participant in participants]

    workshop_specs: list[dict] = []
    workshop_titles = build_workshop_titles(workshop_count)

    primary_leaders = rng.sample(participant_ids, workshop_count)
    available_co_leaders = [
        pid for pid in participant_ids if pid not in set(primary_leaders)
    ]
    co_leader_count = min(len(available_co_leaders), round(workshop_count * 0.3))
    extra_co_leaders = rng.sample(
        available_co_leaders,
        co_leader_count,
    )
    co_lead_indices = set(rng.sample(range(workshop_count), len(extra_co_leaders)))

    extra_by_workshop: dict[int, str] = {}
    for workshop_index, leader_id in zip(sorted(co_lead_indices), extra_co_leaders):
        extra_by_workshop[workshop_index] = leader_id

    for index, (theme, title) in enumerate(workshop_titles, start=1):
        leaders = [primary_leaders[index - 1]]
        if index - 1 in extra_by_workshop:
            leaders.append(extra_by_workshop[index - 1])
        workshop_specs.append(
            {
                "id": f"ws{index:02d}",
                "title": title,
                "theme": theme,
                "leaders": leaders,
            }
        )

    led_by_person: dict[str, set[str]] = {pid: set() for pid in participant_ids}
    for workshop in workshop_specs:
        for leader in workshop["leaders"]:
            led_by_person[leader].add(workshop["id"])

    theme_names = list(THEMES)
    for participant in participants:
        liked_themes = rng.sample(theme_names, 2)
        weighted_pool: list[tuple[str, float]] = []
        for workshop in workshop_specs:
            if workshop["id"] in led_by_person[participant["id"]]:
                continue
            weight = 1.0
            if workshop["theme"] == liked_themes[0]:
                weight = 7.0
            elif workshop["theme"] == liked_themes[1]:
                weight = 4.0
            weighted_pool.append((workshop["id"], weight))
        participant["choices"] = weighted_sample_without_replacement(
            weighted_pool,
            choice_count,
            rng,
        )

    return {
        "tracks": build_tracks(track_count),
        "rooms": build_rooms(workshop_count, track_count, participant_count),
        "workshops": workshop_specs,
        "participants": participants,
        "preference_weights": build_preference_weights(choice_count),
        "solver": {
            "time_limit_seconds": 20,
            "num_workers": 8,
            "optimization_mode": "preference",
        },
    }


def write_excel_workbook(data: dict, output_path: Path) -> None:
    rooms_df = pd.DataFrame(data["rooms"])

    workshop_rows = []
    for workshop in data["workshops"]:
        workshop_rows.append(
            {
                "workshop_id": workshop["id"],
                "title": workshop["title"],
                "fixed_track": workshop.get("fixed_track", ""),
                "fixed_room": workshop.get("fixed_room", ""),
            }
        )
    workshops_df = pd.DataFrame(workshop_rows)

    hosted_by_person: dict[str, list[str]] = {
        participant["id"]: [] for participant in data["participants"]
    }
    for workshop in data["workshops"]:
        for leader_id in workshop["leaders"]:
            hosted_by_person.setdefault(leader_id, []).append(workshop["id"])

    participant_rows = []
    choice_column_count = len(data.get("preference_weights", []))
    for participant in data["participants"]:
        choice_column_count = max(
            choice_column_count,
            len(participant.get("choices", [])),
        )
    for participant in data["participants"]:
        hosted_workshops = hosted_by_person.get(participant["id"], [])
        if len(hosted_workshops) > 3:
            raise ValueError(
                f"Participant {participant['id']} leads more than three workshops."
            )
        row = {
            "Name": participant["name"],
            "Email": f"{participant['id']}@example.invalid",
        }
        for rank in range(1, 4):
            row[f"Hosted/Co-hosted {rank}"] = (
                hosted_workshops[rank - 1]
                if rank - 1 < len(hosted_workshops)
                else ""
            )
        for rank in range(1, choice_column_count + 1):
            row[f"Priority {rank}"] = (
                participant["choices"][rank - 1]
                if rank - 1 < len(participant.get("choices", []))
                else ""
            )
        participant_rows.append(row)
    participants_df = pd.DataFrame(participant_rows)

    tracks_df = pd.DataFrame({"track_name": data["tracks"]})
    settings_df = pd.DataFrame(
        [
            {"key": "time_limit_seconds", "value": data["solver"]["time_limit_seconds"]},
            {"key": "num_workers", "value": data["solver"]["num_workers"]},
            {"key": "optimization_mode", "value": data["solver"]["optimization_mode"]},
            {
                "key": "preference_weights",
                "value": ",".join(str(weight) for weight in data["preference_weights"]),
            },
        ]
    )

    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        settings_df.to_excel(writer, sheet_name="Settings", index=False)
        tracks_df.to_excel(writer, sheet_name="Tracks", index=False)
        rooms_df.to_excel(writer, sheet_name="Rooms", index=False)
        workshops_df.to_excel(writer, sheet_name="Workshops", index=False)
        participants_df.to_excel(writer, sheet_name="Participants", index=False)


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Generate synthetic workshop input data.")
    parser.add_argument(
        "output_path",
        nargs="?",
        default="demo_data.json",
        help="Output path for JSON or XLSX data.",
    )
    parser.add_argument(
        "--workshops",
        type=int,
        default=20,
        dest="workshop_count",
        help="Number of workshops to generate.",
    )
    parser.add_argument(
        "--choices",
        type=int,
        default=9,
        dest="choice_count",
        help="Number of weighted choices per person, between 1 and 10.",
    )
    parser.add_argument(
        "--tracks",
        type=int,
        default=4,
        dest="track_count",
        help="Number of tracks / maximum workshops a person can attend.",
    )
    parser.add_argument(
        "--participants",
        type=int,
        default=60,
        dest="participant_count",
        help="Number of participants to generate.",
    )
    parser.add_argument(
        "--seed",
        type=int,
        default=7,
        help="Random seed for reproducible data.",
    )
    return parser.parse_args()


def main() -> int:
    args = parse_args()
    output_path = Path(args.output_path)
    try:
        data = build_demo_data(
            workshop_count=args.workshop_count,
            choice_count=args.choice_count,
            track_count=args.track_count,
            participant_count=args.participant_count,
            seed=args.seed,
        )
    except ValueError as exc:
        print(f"Input error: {exc}")
        return 2

    if output_path.suffix.lower() == ".xlsx":
        write_excel_workbook(data, output_path)
    else:
        output_path.write_text(json.dumps(data, indent=2, ensure_ascii=True) + "\n")
    print(f"Synthetic data written to {output_path}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
