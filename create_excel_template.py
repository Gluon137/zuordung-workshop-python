from __future__ import annotations

import sys
from io import BytesIO
from pathlib import Path

import pandas as pd


def build_template_frames() -> dict[str, pd.DataFrame]:
    settings_df = pd.DataFrame(
        [
            {"key": "time_limit_seconds", "value": 30},
            {"key": "num_workers", "value": 8},
            {"key": "optimization_mode", "value": "preference"},
            {"key": "preference_weights", "value": "100,70,45,25,10,5,4,3,2"},
        ]
    )
    tracks_df = pd.DataFrame(
        {"track_name": ["Schiene 1", "Schiene 2", "Schiene 3", "Schiene 4"]}
    )
    rooms_df = pd.DataFrame(
        [
            {"id": "r1", "name": "Aula", "capacity": 20},
            {"id": "r2", "name": "Raum 2", "capacity": 15},
            {"id": "r3", "name": "Raum 3", "capacity": 12},
            {"id": "r4", "name": "Raum 4", "capacity": 10},
            {"id": "r5", "name": "Raum 5", "capacity": 8},
        ]
    )
    workshops_df = pd.DataFrame(
        [
            {
                "workshop_id": "ws01",
                "title": "Beispiel-Workshop",
                "fixed_track": "",
                "fixed_room": "",
            }
        ]
    )
    participants_df = pd.DataFrame(
        [
            {
                "Name": "Max Beispiel",
                "Email": "max.beispiel@example.org",
                "Hosted/Co-hosted 1": "ws01",
                "Hosted/Co-hosted 2": "",
                "Hosted/Co-hosted 3": "",
                "Priority 1": "",
                "Priority 2": "",
                "Priority 3": "",
                "Priority 4": "",
                "Priority 5": "",
                "Priority 6": "",
                "Priority 7": "",
                "Priority 8": "",
                "Priority 9": "",
            }
        ]
    )

    return {
        "Settings": settings_df,
        "Tracks": tracks_df,
        "Rooms": rooms_df,
        "Workshops": workshops_df,
        "Participants": participants_df,
    }


def build_template_workbook_bytes() -> bytes:
    buffer = BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        for sheet_name, frame in build_template_frames().items():
            frame.to_excel(writer, sheet_name=sheet_name, index=False)
    return buffer.getvalue()


def write_template_workbook(output_path: Path) -> None:
    output_path.write_bytes(build_template_workbook_bytes())


def main() -> int:
    output_path = Path(sys.argv[1]) if len(sys.argv) > 1 else Path("workshop_template.xlsx")
    write_template_workbook(output_path)

    print(f"Excel template written to {output_path}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
