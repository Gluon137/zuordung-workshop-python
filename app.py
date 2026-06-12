from __future__ import annotations

import json
import tempfile
from io import BytesIO
from pathlib import Path
from typing import Any

import pandas as pd
import streamlit as st

from create_excel_template import build_template_workbook_bytes
from generate_demo_data import build_demo_data, write_excel_workbook
from workshop_optimizer import InputError, load_data, render_text_report, solve_schedule


def build_demo_workbook_bytes() -> bytes:
    with tempfile.NamedTemporaryFile(delete=False, suffix=".xlsx") as tmp:
        tmp_path = Path(tmp.name)
    try:
        write_excel_workbook(build_demo_data(), tmp_path)
        return tmp_path.read_bytes()
    finally:
        tmp_path.unlink(missing_ok=True)


def save_uploaded_file(uploaded_file) -> Path:
    suffix = Path(uploaded_file.name).suffix or ".xlsx"
    with tempfile.NamedTemporaryFile(delete=False, suffix=suffix) as tmp:
        tmp.write(uploaded_file.getbuffer())
        return Path(tmp.name)


def run_optimizer_from_upload(uploaded_file) -> tuple[dict[str, Any], dict[str, Any], str]:
    temp_path = save_uploaded_file(uploaded_file)
    try:
        data = load_data(temp_path)
        result = solve_schedule(data)
        text_report = render_text_report(result)
        return data, result, text_report
    finally:
        temp_path.unlink(missing_ok=True)


def summarize_input(data: dict[str, Any]) -> pd.DataFrame:
    workshop_leaders = sum(len(workshop["leaders"]) for workshop in data["workshops"])
    return pd.DataFrame(
        [
            {"Kennzahl": "Schienen", "Wert": len(data["tracks"])},
            {"Kennzahl": "Raeume", "Wert": len(data["rooms"])},
            {"Kennzahl": "Workshops", "Wert": len(data["workshops"])},
            {"Kennzahl": "Teilnehmende", "Wert": len(data["participants"])},
            {"Kennzahl": "Leitungsrollen", "Wert": workshop_leaders},
            {
                "Kennzahl": "Gesamtkapazitaet pro Schiene",
                "Wert": sum(room["capacity"] for room in data["rooms"]),
            },
        ]
    )


def build_schedule_frame(result: dict[str, Any]) -> pd.DataFrame:
    rows = []
    for track in result["tracks"]:
        for room_entry in track["rooms"]:
            workshop = room_entry["workshop"]
            if workshop is None:
                rows.append(
                    {
                        "Schiene": track["track"],
                        "Raum": room_entry["room"],
                        "Kapazitaet": room_entry["capacity"],
                        "Workshop": "",
                        "Workshop-ID": "",
                        "Leitung": "",
                        "Teilnehmende": 0,
                        "Gesamtbelegung": 0,
                    }
                )
                continue
            rows.append(
                {
                    "Schiene": track["track"],
                    "Raum": room_entry["room"],
                    "Kapazitaet": room_entry["capacity"],
                    "Workshop": workshop["title"],
                    "Workshop-ID": workshop["workshop_id"],
                    "Leitung": ", ".join(leader["name"] for leader in workshop["leaders"]),
                    "Teilnehmende": workshop["attendee_count"],
                    "Gesamtbelegung": workshop["occupancy"],
                }
            )
    return pd.DataFrame(rows)


def build_participant_frame(result: dict[str, Any]) -> pd.DataFrame:
    rows = []
    for participant in result["participants"]:
        for item in participant["schedule"]:
            rows.append(
                {
                    "Person": participant["name"],
                    "Person-ID": participant["id"],
                    "Schiene": item["track"],
                    "Rolle": "Leitung" if item["mode"] == "leader" else "Teilnahme",
                    "Workshop": item["workshop_title"],
                    "Workshop-ID": item["workshop_id"],
                    "Raum": item["room"],
                    "Praeferenzrang": item.get("preference_rank"),
                }
            )
    return pd.DataFrame(rows)


def build_preference_frame(result: dict[str, Any]) -> pd.DataFrame:
    rows = [
        {"Rang": f"Wunsch {rank}", "Anzahl": hits}
        for rank, hits in result["stats"]["rank_hits"].items()
    ]
    rows.append(
        {
            "Rang": "Ohne Wunsch",
            "Anzahl": result["stats"]["unchosen_assignments"],
        }
    )
    return pd.DataFrame(rows)


def build_result_workbook_bytes(
    input_data: dict[str, Any], result: dict[str, Any], text_report: str
) -> bytes:
    summary_df = summarize_input(input_data)
    schedule_df = build_schedule_frame(result)
    participant_df = build_participant_frame(result)
    preference_df = build_preference_frame(result)

    overview_df = pd.DataFrame(
        [
            {"Kennzahl": "Status", "Wert": result["status"]},
            {"Kennzahl": "Zielfunktionswert", "Wert": result.get("objective_value", "")},
            {
                "Kennzahl": "Zuordnungen ohne Wunsch",
                "Wert": result["stats"]["unchosen_assignments"],
            },
        ]
    )

    report_df = pd.DataFrame({"Bericht": text_report.splitlines()})
    buffer = BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        overview_df.to_excel(writer, sheet_name="Overview", index=False)
        summary_df.to_excel(writer, sheet_name="Input Summary", index=False)
        preference_df.to_excel(writer, sheet_name="Preference Summary", index=False)
        schedule_df.to_excel(writer, sheet_name="Schedule", index=False)
        participant_df.to_excel(writer, sheet_name="Participants", index=False)
        report_df.to_excel(writer, sheet_name="Report", index=False)
    return buffer.getvalue()


def render_sidebar() -> None:
    st.sidebar.header("Vorlagen")
    st.sidebar.download_button(
        "Excel-Vorlage laden",
        data=build_template_workbook_bytes(),
        file_name="workshop_template.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True,
    )
    st.sidebar.download_button(
        "Demo-Datei laden",
        data=build_demo_workbook_bytes(),
        file_name="demo_data.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True,
    )

    st.sidebar.markdown(
        "\n".join(
            [
                "Erwartete Blaetter:",
                "- `Settings`",
                "- `Tracks`",
                "- `Rooms`",
                "- `Workshops`",
                "- `Participants`",
            ]
        )
    )


def render_results(input_data: dict[str, Any], result: dict[str, Any], text_report: str) -> None:
    preference_df = build_preference_frame(result)
    schedule_df = build_schedule_frame(result)
    participant_df = build_participant_frame(result)

    metric_columns = st.columns(4)
    metric_columns[0].metric("Status", result["status"])
    metric_columns[1].metric("Zielfunktionswert", result.get("objective_value", 0))
    metric_columns[2].metric(
        "Ohne Wunsch",
        result["stats"]["unchosen_assignments"],
    )
    metric_columns[3].metric(
        "Teilnahme-Zuordnungen",
        result["stats"]["total_attendee_assignments"],
    )

    tabs = st.tabs(["Uebersicht", "Zeitplan", "Teilnehmende", "Downloads"])

    with tabs[0]:
        left, right = st.columns([1.1, 1.4])
        with left:
            st.subheader("Eingabedaten")
            st.dataframe(summarize_input(input_data), use_container_width=True, hide_index=True)
            st.subheader("Wunscherfuellung")
            st.dataframe(preference_df, use_container_width=True, hide_index=True)
        with right:
            st.subheader("Raumbelegung")
            room_load_df = schedule_df.copy()
            room_load_df["Auslastung"] = room_load_df.apply(
                lambda row: (
                    f"{row['Gesamtbelegung']}/{row['Kapazitaet']}"
                    if row["Kapazitaet"]
                    else ""
                ),
                axis=1,
            )
            st.dataframe(
                room_load_df[
                    ["Schiene", "Raum", "Workshop", "Leitung", "Auslastung"]
                ],
                use_container_width=True,
                hide_index=True,
            )

    with tabs[1]:
        st.subheader("Plan nach Schienen und Raeumen")
        for track_name in schedule_df["Schiene"].drop_duplicates():
            st.markdown(f"**{track_name}**")
            track_df = schedule_df[schedule_df["Schiene"] == track_name].copy()
            track_df["Auslastung"] = track_df.apply(
                lambda row: f"{row['Gesamtbelegung']}/{row['Kapazitaet']}", axis=1
            )
            st.dataframe(
                track_df[
                    ["Raum", "Kapazitaet", "Workshop", "Leitung", "Teilnehmende", "Auslastung"]
                ],
                use_container_width=True,
                hide_index=True,
            )

    with tabs[2]:
        st.subheader("Teilnehmendenplaene")
        people = ["Alle"] + sorted(participant_df["Person"].unique().tolist())
        selected_person = st.selectbox("Person filtern", people)
        visible_df = participant_df
        if selected_person != "Alle":
            visible_df = participant_df[participant_df["Person"] == selected_person]
        st.dataframe(visible_df, use_container_width=True, hide_index=True)

    with tabs[3]:
        workbook_bytes = build_result_workbook_bytes(input_data, result, text_report)
        st.download_button(
            "Ergebnisbericht als TXT",
            data=text_report,
            file_name="workshop_report.txt",
            mime="text/plain",
            use_container_width=True,
        )
        st.download_button(
            "Ergebnis als JSON",
            data=json.dumps(result, indent=2, ensure_ascii=True),
            file_name="workshop_result.json",
            mime="application/json",
            use_container_width=True,
        )
        st.download_button(
            "Ergebnis als Excel",
            data=workbook_bytes,
            file_name="workshop_result.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )
        st.text_area("Textbericht", text_report, height=360)


def main() -> None:
    st.set_page_config(
        page_title="Workshop-Zuordnung",
        page_icon=":bar_chart:",
        layout="wide",
    )
    render_sidebar()

    st.title("Workshop-Zuordnung")
    st.write(
        "Excel-Datei hochladen, Optimierung starten und die Verteilung von Workshops, "
        "Raeumen und Teilnehmenden direkt im Browser pruefen."
    )

    uploaded_file = st.file_uploader(
        "Excel- oder JSON-Datei auswaehlen",
        type=["xlsx", "xlsm", "json"],
    )

    if uploaded_file is None:
        st.info("Lade eine Datei hoch oder nutze links die Vorlage bzw. Demo-Datei.")
        return

    st.caption(f"Geladene Datei: {uploaded_file.name}")

    if st.button("Optimierung starten", type="primary", use_container_width=True):
        with st.spinner("Berechne beste Zuordnung..."):
            try:
                input_data, result, text_report = run_optimizer_from_upload(uploaded_file)
            except InputError as exc:
                st.error(f"Eingabefehler: {exc}")
                return
            except Exception as exc:  # pragma: no cover - defensive UI layer
                st.error(f"Unerwarteter Fehler: {exc}")
                return
        st.session_state["input_data"] = input_data
        st.session_state["result"] = result
        st.session_state["text_report"] = text_report

    if "result" not in st.session_state:
        return

    result = st.session_state["result"]
    if "error" in result:
        st.error(result["error"])
        return

    render_results(
        st.session_state["input_data"],
        result,
        st.session_state["text_report"],
    )


if __name__ == "__main__":
    main()
