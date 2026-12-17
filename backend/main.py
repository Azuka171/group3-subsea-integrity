
from fastapi import FastAPI
from fastapi.middleware.cors import CORSMiddleware
from datetime import date
from typing import Literal
from uuid import uuid4
import sqlite3
from pydantic import BaseModel, Field
import os

app = FastAPI(
    title="Group 3 Subsea Integrity API",
    description="Engineering calculations and asset information for the Group 3 capstone project.",
    version="1.0.0"
)

# Permanent SQLite database for inspection findings
DATABASE_PATH = os.getenv("DATABASE_PATH", "inspection_findings.db")

def get_database_connection():
    connection = sqlite3.connect(DATABASE_PATH)
    connection.row_factory = sqlite3.Row
    return connection

def initialize_inspection_database():
    with get_database_connection() as connection:
        connection.execute("""
            CREATE TABLE IF NOT EXISTS inspection_findings (
                id TEXT PRIMARY KEY,
                riser TEXT NOT NULL,
                inspection_date TEXT NOT NULL,
                method TEXT NOT NULL,
                description TEXT NOT NULL,
                severity TEXT NOT NULL,
                status TEXT NOT NULL
            )
        """)

initialize_inspection_database()

# Allow local development and the deployed Vercel frontend
frontend_url = os.getenv("FRONTEND_URL", "http://localhost:5173")

app.add_middleware(
    CORSMiddleware,
    allow_origins=[
        "http://localhost:5173",
        frontend_url
    ],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)
# Group 3 project scenario
PROJECT = {
    "company": "ADEOYE OIL SERVICES LTD",
    "location": "US Gulf of Mexico",
    "water_depth_m": 1500,
    "facility": "Semisubmersible",
    "operating_history_years": 15,
    "proposed_extension_years": 15,
}

ASSETS = [
    {
        "id": "WELL-001",
        "name": "Subsea Production Wells",
        "quantity": 10,
        "unit": "wells",
        "status": "Operational"
    },
    {
        "id": "RISER-001",
        "name": "Steel Catenary Risers",
        "quantity": 4,
        "unit": "risers",
        "status": "Monitor"
    },
    {
        "id": "MOORING-001",
        "name": "Mooring Lines",
        "quantity": 12,
        "unit": "lines",
        "status": "Monitor"
    },
    {
        "id": "PIPE-001",
        "name": "Flowline Network",
        "quantity": 48,
        "unit": "km",
        "status": "Operational"
    },
]


@app.get("/")
def home():
    return {
        "message": "Group 3 Subsea Integrity API is running",
        "version": "1.0.0"
    }


@app.get("/api/health")
def health():
    return {
        "status": "healthy",
        "application": "Group 3 Subsea Integrity Platform"
    }


@app.get("/api/project")
def get_project():
    return PROJECT


@app.get("/api/assets")
def get_assets():
    return ASSETS


@app.get("/api/indicators")
def get_indicators():

    # 1. Riser fatigue calculation
    stress_range = 100
    sn_coefficient = 1.2e13
    sn_slope = 3
    annual_cycles = 4.0e5

    fatigue_life_cycles = sn_coefficient / (stress_range ** sn_slope)

    annual_fatigue_damage = annual_cycles / fatigue_life_cycles

    extension_years = 15
    additional_fatigue_damage = annual_fatigue_damage * extension_years

   
    current_fatigue_damage = 0.32
    projected_fatigue_damage = (
        current_fatigue_damage + additional_fatigue_damage
    )

    # 1a. Remaining fatigue life and DFF sensitivity
    remaining_fatigue_life_years = (
        (1.0 - current_fatigue_damage) / annual_fatigue_damage
    )

    # Project base case: Normal safety class, DFF 6
    safety_class = "Normal"
    base_case_dff = 6

    dff_6_allowable_damage = 1 / 6
    dff_6_exceeded = (
        current_fatigue_damage > dff_6_allowable_damage
    )
    dff_6_margin = (
        dff_6_allowable_damage - current_fatigue_damage
    )

    # Sensitivity cases only
    dff_3_allowable_damage = 1 / 3
    dff_10_allowable_damage = 1 / 10

    dff_3_remaining_life_years = (
        (dff_3_allowable_damage - current_fatigue_damage)
        / annual_fatigue_damage
    )

    dff_10_exceeded = (
        current_fatigue_damage > dff_10_allowable_damage
    )


    # 2. Mooring tension utilisation
    measured_tension = 8200
    minimum_breaking_load = 15000

    mooring_utilisation = (
        measured_tension / minimum_breaking_load
    ) * 100

    illustrative_limit = 60
    mooring_limit_kn = minimum_breaking_load * (illustrative_limit / 100)

    # 3. Pipeline VIV screening frequency
    strouhal_number = 0.20
    current_velocity = 1.0
    pipeline_diameter = 0.4064

    viv_frequency = (
        strouhal_number * current_velocity / pipeline_diameter
    )

    return {
        "riser_fatigue": {
            "stress_range_mpa": stress_range,
            "fatigue_life_cycles": round(fatigue_life_cycles, 2),
            "annual_cycles": annual_cycles,
            "annual_damage": round(annual_fatigue_damage, 4),
            "current_damage": current_fatigue_damage,
            "additional_15_year_damage": round(
                additional_fatigue_damage, 4
            ),
            "projected_damage": round(projected_fatigue_damage, 4),
            "remaining_fatigue_life_years": round(
                remaining_fatigue_life_years, 1
            ),
            "safety_class": safety_class,
            "base_case_dff": base_case_dff,
            "dff_6_allowable_damage": round(dff_6_allowable_damage, 4),
            "dff_6_exceeded": dff_6_exceeded,
            "dff_6_margin": round(dff_6_margin, 4),

            "dff_3_allowable_damage": round(dff_3_allowable_damage, 4),
            "dff_3_remaining_life_years": round(
                dff_3_remaining_life_years, 1
            ),
            "dff_10_allowable_damage": round(dff_10_allowable_damage, 2),
            "dff_10_exceeded": dff_10_exceeded,
            "assessment": "Requires engineering review"
        },
        
        "mooring": {
            "maximum_tension_kn": measured_tension,
            "minimum_breaking_load_kn": minimum_breaking_load,
            "utilisation_percent": round(mooring_utilisation, 2),
            "illustrative_limit_percent": illustrative_limit,
            "illustrative_limit_kn": mooring_limit_kn,
            "assessment": "Below illustrative screening limit"
            if mooring_utilisation < illustrative_limit
            else "Exceeds illustrative screening limit"
        },
        "pipeline_viv": {
            "strouhal_number": strouhal_number,
            "current_velocity_m_s": current_velocity,
            "outer_diameter_m": pipeline_diameter,
            "screening_frequency_hz": round(viv_frequency, 3),
            "assessment": "Preliminary screening only"
        }
    }

@app.get("/api/monitoring")
def get_monitoring():
    indicators = get_indicators()

    fatigue = indicators["riser_fatigue"]["projected_damage"]
    mooring = indicators["mooring"]["utilisation_percent"]
    viv_frequency = indicators["pipeline_viv"]["screening_frequency_hz"]

    alerts = []

    # Illustrative project screening rule, not a design acceptance criterion.
    if fatigue >= 0.80:
        alerts.append({
            "asset": "Steel Catenary Risers",
            "parameter": "Projected fatigue damage",
            "value": fatigue,
            "status": "Warning",
            "message": "Projected fatigue damage requires detailed engineering review."
        })

    if mooring >= 60:
        alerts.append({
            "asset": "Mooring Systems",
            "parameter": "Tension utilisation",
            "value": mooring,
            "status": "Warning",
            "message": "Mooring tension utilisation has reached the illustrative screening limit."
        })

    if not alerts:
        alerts.append({
            "asset": "Subsea Infrastructure",
            "parameter": "Condition monitoring",
            "value": "No rule-based alerts",
            "status": "Normal",
            "message": "No configured screening rule has been triggered."
        })

    return {
        "monitoring_mode": "Simulated data",
        "detection_method": "Rule-based screening",
        "sensor_indicators": [
            {
                "asset": "Steel Catenary Risers",
                "parameter": "Projected fatigue damage",
                "value": fatigue,
                "unit": "damage index"
            },
            {
                "asset": "Mooring Systems",
                "parameter": "Tension utilisation",
                "value": mooring,
                "unit": "%"
            },
            {
                "asset": "Pipeline Network",
                "parameter": "VIV screening frequency",
                "value": viv_frequency,
                "unit": "Hz"
            }
        ],
        "alerts": alerts,
        "recommendations": [
            "Review riser fatigue performance and inspect identified fatigue hotspots.",
            "Continue monitoring mooring tension and inspect line connectors.",
            "Conduct detailed pipeline VIV and fatigue assessment where required."
        ],
        "engineering_note": "These are illustrative screening results using simulated project data, not live sensor measurements or certified engineering assessments."
    }
@app.get("/api/maintenance")
def get_maintenance():
    return {
        "planned_inspections": 48,
        "completed_inspections": 39,
        "corrective_actions": 14,
        "completion_rate": 81.25,
        "activities": [
            {
                "asset": "Steel Catenary Risers",
                "activity": "Fatigue hotspot inspection",
                "priority": "High",
                "status": "Overdue"
            },
            {
                "asset": "Mooring Systems",
                "activity": "Chain and connector inspection",
                "priority": "High",
                "status": "In Progress"
            },
            {
                "asset": "Pipeline Network",
                "activity": "VIV and free-span assessment",
                "priority": "Medium",
                "status": "Planned"
            },
            {
                "asset": "Subsea Production Wells",
                "activity": "Routine integrity review",
                "priority": "Medium",
                "status": "Completed"
            }
        ]
    }

@app.get("/api/reports")
def get_reports():
    project = get_project()
    assets = get_assets()
    indicators = get_indicators()
    maintenance = get_maintenance()

    return {
        "project": project,
        "asset_summary": {
            "total_asset_categories": len(assets),
            "total_wells": 10,
            "total_risers": 4,
            "total_mooring_lines": 12,
            "flowline_network_km": 48
        },
        "integrity_summary": {
            "riser_fatigue_damage": indicators["riser_fatigue"]["projected_damage"],
            "mooring_utilisation_percent": indicators["mooring"]["utilisation_percent"],
            "pipeline_viv_frequency_hz": indicators["pipeline_viv"]["screening_frequency_hz"]
        },
        "maintenance_summary": {
            "planned_inspections": maintenance["planned_inspections"],
            "completed_inspections": maintenance["completed_inspections"],
            "completion_rate": maintenance["completion_rate"],
            "open_corrective_actions": maintenance["corrective_actions"]
        },
        "report_status": "Engineering review required",
        "data_note": "Illustrative project scenario data, not live operational measurements."
    }
class InspectionFinding(BaseModel):
    riser: str = Field(min_length=1, max_length=100)
    inspection_date: date
    method: str = Field(min_length=2, max_length=100)
    description: str = Field(min_length=5, max_length=1000)
    severity: Literal["Low", "Medium", "High", "Critical"]
    status: Literal["Open", "In Progress", "Closed"] = "Open"


# Riser inspection and findings register
# Records are stored permanently in SQLite.
@app.get("/api/inspection-findings")
def get_inspection_findings():
    connection = get_database_connection()

    try:
        rows = connection.execute("""
            SELECT * FROM inspection_findings
            ORDER BY inspection_date DESC
        """).fetchall()

        findings = [dict(row) for row in rows]

        return {
            "total_findings": len(findings),
            "findings": findings,
            "data_note": (
                "Inspection records must be populated with verified "
                "project information. No actual inspection findings "
                "are assumed."
            )
        }
    finally:
        connection.close()


@app.post("/api/inspection-findings")
def add_inspection_finding(finding: InspectionFinding):
    new_finding = {
        "id": f"IF-{uuid4().hex[:8].upper()}",
        **finding.model_dump(mode="json")
    }

    connection = get_database_connection()

    try:
        connection.execute("""
            INSERT INTO inspection_findings
            (id, riser, inspection_date, method, description, severity, status)
            VALUES (?, ?, ?, ?, ?, ?, ?)
        """, (
            new_finding["id"],
            new_finding["riser"],
            new_finding["inspection_date"],
            new_finding["method"],
            new_finding["description"],
            new_finding["severity"],
            new_finding["status"]
        ))

        connection.commit()

        total = connection.execute(
            "SELECT COUNT(*) FROM inspection_findings"
        ).fetchone()[0]

        return {
            "message": "Inspection finding added successfully.",
            "finding": new_finding,
            "total_findings": total
        }
    finally:
        connection.close()

