from __future__ import annotations

import json
import random
import sys
from pathlib import Path

import pandas as pd


ROOMS = [
    {"id": "r1", "name": "Aula", "capacity": 20},
    {"id": "r2", "name": "Atelier", "capacity": 14},
    {"id": "r3", "name": "Werkraum", "capacity": 12},
    {"id": "r4", "name": "Seminar 1", "capacity": 10},
    {"id": "r5", "name": "Seminar 2", "capacity": 8},
]

TRACKS = ["Schiene 1", "Schiene 2", "Schiene 3", "Schiene 4"]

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


def build_demo_data(seed: int = 7) -> dict:
    rng = random.Random(seed)

    participants = [
        {"id": f"p{i:02d}", "name": f"Person {i:02d}"}
        for i in range(1, 61)
    ]
    participant_ids = [participant["id"] for participant in participants]

    workshop_specs: list[dict] = []
    workshop_titles: list[tuple[str, str]] = []
    for theme, titles in THEMES.items():
        for title in titles:
            workshop_titles.append((theme, title))

    primary_leaders = rng.sample(participant_ids, len(workshop_titles))
    extra_co_leaders = rng.sample(
        [pid for pid in participant_ids if pid not in primary_leaders], 6
    )
    co_lead_indices = set(rng.sample(range(len(workshop_titles)), len(extra_co_leaders)))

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

    workshops_by_theme: dict[str, list[str]] = {}
    for workshop in workshop_specs:
        workshops_by_theme.setdefault(workshop["theme"], []).append(workshop["id"])

    for participant in participants:
        liked_themes = rng.sample(list(THEMES), 2)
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
        participant["choices"] = weighted_sample_without_replacement(weighted_pool, 6, rng)

    return {
        "tracks": TRACKS,
        "rooms": ROOMS,
        "workshops": workshop_specs,
        "participants": participants,
        "preference_weights": [100, 70, 45, 25, 10, 5],
        "solver": {
            "time_limit_seconds": 20,
            "num_workers": 8,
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
                "leader_ids": ",".join(workshop["leaders"]),
                "fixed_track": workshop.get("fixed_track", ""),
                "fixed_room": workshop.get("fixed_room", ""),
            }
        )
    workshops_df = pd.DataFrame(workshop_rows)

    participant_rows = []
    for participant in data["participants"]:
        row = {
            "participant_id": participant["id"],
            "name": participant["name"],
        }
        for rank in range(1, 7):
            row[f"choice_{rank}"] = (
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


def main() -> int:
    output_path = Path(sys.argv[1]) if len(sys.argv) > 1 else Path("demo_data.json")
    data = build_demo_data()
    if output_path.suffix.lower() == ".xlsx":
        write_excel_workbook(data, output_path)
    else:
        output_path.write_text(json.dumps(data, indent=2, ensure_ascii=True) + "\n")
    print(f"Demo data written to {output_path}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
