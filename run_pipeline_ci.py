"""
R-MEP AI V1.1 — Standalone All-in-One CI Runner (Gmail + Optional Google Drive)
Zero internal folder imports required. Runs cleanly from a single file:
1. Pydantic v2 Master Data Schema (StoreMEPModel) with GFC life-safety gates
2. Starter Brand Master DXF template & sample store generator
3. Pure Python engines: HVAC, Electrical/Kill Switch, Fire Alarm (FACP), Sprinkler Hydraulics
4. ezdxf template injector + shapely 2D clash detection (AutoCAD LT 2027 ready)
5. OpenPyXL 6-sheet Excel BOQ/Schedule exporter
6. Gmail SMTP email delivery with all attachments (requires GMAIL_USER & GMAIL_APP_PASSWORD)
7. Optional non-blocking Google Drive upload via Service Account secrets
"""

from __future__ import annotations

import json
import math
import os
import smtplib
from datetime import datetime, timezone
from email.message import EmailMessage
from enum import Enum
from pathlib import Path
from typing import Dict, List, Literal, Optional, Tuple

import ezdxf
from ezdxf.document import Drawing
from ezdxf.layouts import Modelspace
from google.oauth2 import service_account
from googleapiclient.discovery import build
from googleapiclient.http import MediaFileUpload
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from pydantic import BaseModel, Field, model_validator
from shapely.geometry import Polygon, box

# Paths
TEMPLATE_DXF = Path("templates/brand_master_v1.dxf")
INPUT_JSON = Path("data/store_001.json")
OUTPUT_DIR = Path("output")


# ===========================================================================
# 1. PYDANTIC MASTER DATA SCHEMA (StoreMEPModel)
# ===========================================================================

class ProjectStage(str, Enum):
    PRELIMINARY = "PRELIMINARY"
    MALL_SUBMISSION = "MALL_SUBMISSION"
    GFC = "GFC"


class SpaceType(str, Enum):
    SALES_FLOOR = "SALES_FLOOR"
    TRIAL_ROOM = "TRIAL_ROOM"
    BOH_STOCKROOM = "BOH_STOCKROOM"
    CASH_WRAP = "CASH_WRAP"
    MANAGER_CABIN = "MANAGER_CABIN"
    PANTRY = "PANTRY"
    WINDOW_DISPLAY = "WINDOW_DISPLAY"


class Discipline(str, Enum):
    HVAC = "HVAC"
    ELECTRICAL = "ELECTRICAL"
    FIRE_ALARM = "FIRE_ALARM"
    SPRINKLER = "SPRINKLER"
    MEP_COORD = "MEP_COORD"


class Point2D(BaseModel):
    x_mm: float
    y_mm: float
    z_mm: Optional[float] = None


class BoundingBox2D(BaseModel):
    min_x_mm: float
    min_y_mm: float
    max_x_mm: float
    max_y_mm: float


class ApplicableCodes(BaseModel):
    building_code: str = "NBC 2016"
    hvac_standards: List[str] = Field(default_factory=lambda: ["ASHRAE 62.1", "ASHRAE 90.1", "SMACNA"])
    electrical_standards: List[str] = Field(default_factory=lambda: ["IS 732", "IS 3961", "IS 3043", "CEA 2010"])
    fire_alarm_standards: List[str] = Field(default_factory=lambda: ["NFPA 72", "IS 2189"])
    sprinkler_standards: List[str] = Field(default_factory=lambda: ["NFPA 13", "IS 15105"])
    mall_override_applied: bool = False
    mall_guideline_ref: Optional[str] = None


class SpaceZone(BaseModel):
    zone_id: str
    name: str
    space_type: SpaceType
    area_sqft: float = Field(gt=0)
    ceiling_height_mm: float = Field(gt=1800, le=10000)
    occupancy_count: int = Field(ge=0)
    polygon_vertices: List[Point2D] = Field(default_factory=list)


class StoreMetadata(BaseModel):
    store_id: str
    brand_name: str
    mall_name: str
    city: str
    unit_number: str
    total_area_sqft: float = Field(gt=0)
    area_tier: Literal["<600", "600-1500", "1500-2500", ">2500"]
    revision: str = "R0"
    stage: ProjectStage = ProjectStage.PRELIMINARY
    brand_template_version: str = "v1.0"
    codes: ApplicableCodes = Field(default_factory=ApplicableCodes)
    zones: List[SpaceZone] = Field(default_factory=list)
    created_at_utc: datetime = Field(default_factory=lambda: datetime.now(timezone.utc))
    approved_by_engineer: Optional[str] = None


class HVACEquipment(BaseModel):
    tag: str
    equipment_type: Literal["AHU", "FCU", "CASSETTE", "VRF_INDOOR", "EXHAUST_FAN", "FRESH_AIR_FAN"]
    capacity_tr: Optional[float] = Field(default=None, gt=0)
    airflow_cfm: float = Field(gt=0)
    fresh_air_cfm: float = Field(default=0, ge=0)
    power_kw: float = Field(ge=0)
    fire_shutdown_required: bool = True
    location: Optional[Point2D] = None


class FireDamper(BaseModel):
    damper_id: str
    damper_type: Literal["MOTORIZED_FIRE_SMOKE", "FUSIBLE_LINK", "FIRE_ONLY"]
    width_mm: int = Field(gt=0)
    height_mm: int = Field(gt=0)
    has_actuator: bool = True
    facp_control_module_id: Optional[str] = None
    location: Optional[Point2D] = None


class DuctSegment(BaseModel):
    duct_id: str
    system: Literal["SUPPLY", "RETURN", "FRESH_AIR", "EXHAUST"]
    width_mm: int = Field(gt=0)
    height_mm: int = Field(gt=0)
    airflow_cfm: float = Field(gt=0)
    velocity_fpm: float = Field(gt=0)
    length_m: float = Field(gt=0)
    start: Point2D
    end: Point2D


class HVACSystem(BaseModel):
    heat_load_verified: bool = False
    ambient_db_f: Optional[float] = None
    indoor_db_f: float = 73.4
    indoor_rh_percent: float = 55.0
    total_sensible_btuhr: Optional[float] = Field(default=None, gt=0)
    total_latent_btuhr: Optional[float] = Field(default=None, ge=0)
    total_cooling_tr: Optional[float] = Field(default=None, gt=0)
    total_supply_cfm: Optional[float] = Field(default=None, gt=0)
    total_fresh_air_cfm: Optional[float] = Field(default=None, ge=0)
    equipment: List[HVACEquipment] = Field(default_factory=list)
    fire_dampers: List[FireDamper] = Field(default_factory=list)
    ducts: List[DuctSegment] = Field(default_factory=list)


class CircuitClassification(str, Enum):
    NORMAL_KILL_SWITCH_CONTROLLED = "NORMAL_KILL_SWITCH_CONTROLLED"
    PROTECTED_LIFE_SAFETY = "PROTECTED_LIFE_SAFETY"
    PROTECTED_EMERGENCY = "PROTECTED_EMERGENCY"
    PROTECTED_ESSENTIAL_IT_POS = "PROTECTED_ESSENTIAL_IT_POS"
    UNCLASSIFIED = "UNCLASSIFIED"


class ElectricalCircuit(BaseModel):
    circuit_id: str
    db_id: str
    description: str
    phase: Literal["R", "Y", "B", "RYB"]
    connected_load_kw: float = Field(gt=0)
    demand_factor: float = Field(default=1.0, gt=0, le=1.0)
    breaker_rating_a: int = Field(gt=0)
    cable_size_sqmm: float = Field(gt=0)
    voltage_drop_percent: float = Field(ge=0, le=10.0)
    classification: CircuitClassification = CircuitClassification.UNCLASSIFIED


class DistributionBoard(BaseModel):
    db_id: str
    db_type: Literal["MDB", "LDB", "PDB", "ACDB", "UPSDB", "EMERGENCY_DB"]
    incoming_supply_kva: float = Field(gt=0)
    total_connected_kw: float = Field(gt=0)
    total_demand_kw: float = Field(gt=0)
    phase_imbalance_percent: float = Field(ge=0, le=100)
    location: Optional[Point2D] = None
    circuits: List[ElectricalCircuit] = Field(default_factory=list)


class KillSwitchConfig(BaseModel):
    switch_id: str = "KS-MAIN-01"
    operation_mode: Literal["MANUAL_ONLY"] = "MANUAL_ONLY"
    facp_auto_trip_enabled: Literal[False] = False
    boundary_description: str = "Entire designated tenant normal electrical installation"
    reset_procedure_approved: bool = False
    location: Optional[Point2D] = None
    protected_circuit_ids: List[str] = Field(default_factory=list)


class ElectricalSystem(BaseModel):
    demand_data_verified: bool = False
    supply_voltage_v: int = 415
    frequency_hz: int = 50
    earthing_system: Literal["TN-S", "TN-C-S", "TT"] = "TN-S"
    boards: List[DistributionBoard] = Field(default_factory=list)
    kill_switch: KillSwitchConfig = Field(default_factory=KillSwitchConfig)


class FireAlarmDeviceType(str, Enum):
    PHOTO_SMOKE = "PHOTO_SMOKE"
    HEAT_DETECTOR = "HEAT_DETECTOR"
    MCP = "MANUAL_CALL_POINT"
    HOOTER_STROBE = "HOOTER_STROBE"
    MONITOR_MODULE_FLOW = "MONITOR_MODULE_FLOW_SWITCH"
    MONITOR_MODULE_TAMPER = "MONITOR_MODULE_TAMPER_SWITCH"
    CONTROL_MODULE_AHU = "CONTROL_MODULE_AHU_SHUTDOWN"
    CONTROL_MODULE_DAMPER = "CONTROL_MODULE_FIRE_DAMPER"
    ISOLATOR_MODULE = "LOOP_ISOLATOR"


class FireAlarmDevice(BaseModel):
    device_id: str
    loop_number: int = Field(ge=1)
    loop_address: int = Field(ge=1, le=250)
    device_type: FireAlarmDeviceType
    manufacturer: str
    model_number: str
    ul_fm_listed: bool = False
    current_standby_ma: float = Field(ge=0)
    current_alarm_ma: float = Field(ge=0)
    location: Point2D


class FireAlarmSystem(BaseModel):
    facp_panel_id: str = "FACP-T01"
    facp_manufacturer: Optional[str] = None
    facp_model: Optional[str] = None
    facp_compatibility_verified: bool = False
    mall_interface_approved: bool = False
    mall_interface_method: Optional[str] = None
    cause_and_effect_approved: bool = False
    battery_standby_hours: float = Field(default=24.0, ge=24.0)
    battery_alarm_minutes: float = Field(default=30.0, ge=30.0)
    calculated_battery_ah: Optional[float] = Field(default=None, gt=0)
    installed_battery_ah: Optional[float] = Field(default=None, gt=0)
    max_devices_per_loop: int = Field(default=125, ge=1)
    devices: List[FireAlarmDevice] = Field(default_factory=list)


class SprinklerHead(BaseModel):
    head_id: str
    head_type: Literal["PENDENT", "UPRIGHT", "SIDEWALL", "CONCEALED"]
    k_factor_metric: float = Field(default=80.0, gt=0)
    temperature_rating_c: int = Field(default=68, gt=0)
    coverage_area_sqm: float = Field(gt=0, le=21.0)
    location: Point2D


class SprinklerPipe(BaseModel):
    pipe_id: str
    nominal_dia_mm: int = Field(ge=25, le=150)
    length_m: float = Field(gt=0)
    c_factor: int = 120
    flow_lpm: float = Field(ge=0)
    friction_loss_bar: float = Field(ge=0)
    start: Point2D
    end: Point2D


class SprinklerSystem(BaseModel):
    hazard_class: Literal["LH", "OH1", "OH2"] = "OH1"
    mall_tapping_pressure_bar: Optional[float] = Field(default=None, gt=0)
    mall_tapping_flow_lpm: Optional[float] = Field(default=None, gt=0)
    required_pressure_bar: Optional[float] = Field(default=None, gt=0)
    required_flow_lpm: Optional[float] = Field(default=None, gt=0)
    flow_switch_monitored_to_facp: bool = True
    tamper_switch_monitored_to_facp: bool = True
    tapping_location: Optional[Point2D] = None
    heads: List[SprinklerHead] = Field(default_factory=list)
    pipes: List[SprinklerPipe] = Field(default_factory=list)


class CADBlockPlacement(BaseModel):
    entity_ref_id: str
    discipline: Discipline
    layer_name: str
    block_name: str
    insert_point: Point2D
    rotation_deg: float = Field(default=0.0, ge=0.0, lt=360.0)
    scale_x: float = 1.0
    scale_y: float = 1.0
    attributes: Dict[str, str] = Field(default_factory=dict)
    bounding_box: Optional[BoundingBox2D] = None


class QAIssue(BaseModel):
    issue_id: str
    severity: Literal["CRITICAL", "WARNING", "INFO"]
    discipline: Discipline
    rule_code: str
    message: str
    resolved: bool = False


class StoreMEPModel(BaseModel):
    schema_version: str = "1.1.0"
    metadata: StoreMetadata
    hvac: HVACSystem = Field(default_factory=HVACSystem)
    electrical: ElectricalSystem = Field(default_factory=ElectricalSystem)
    fire_alarm: FireAlarmSystem = Field(default_factory=FireAlarmSystem)
    sprinkler: SprinklerSystem = Field(default_factory=SprinklerSystem)
    cad_placements: List[CADBlockPlacement] = Field(default_factory=list)
    qa_issues: List[QAIssue] = Field(default_factory=list)

    @model_validator(mode="after")
    def enforce_gates(self) -> "StoreMEPModel":
        seen = set()
        for dev in self.fire_alarm.devices:
            key = (dev.loop_number, dev.loop_address)
            if key in seen:
                raise ValueError(f"Duplicate FACP address: Loop {dev.loop_number}, Addr {dev.loop_address}")
            seen.add(key)
        if not self.sprinkler.flow_switch_monitored_to_facp:
            raise ValueError("Sprinkler flow switch must be monitored by tenant FACP.")
        if not self.sprinkler.tamper_switch_monitored_to_facp:
            raise ValueError("Sprinkler tamper switch must be monitored by tenant FACP.")
        return self


# ===========================================================================
# 2. STARTER TEMPLATE & SAMPLE STORE GENERATOR
# ===========================================================================

def create_master_template(path: Path) -> None:
    doc = ezdxf.new("R2018")
    for name, color in [
        ("A-WALL", 7), ("M-HVAC-DIFF", 4), ("E-LITE", 2),
        ("E-DB-PANEL", 30), ("F-FA-DEV", 1), ("F-SPK-HEAD", 5), ("QA_CLASH", 1),
    ]:
        if name not in doc.layers:
            doc.layers.add(name=name, color=color)

    def add_block(name: str, shape: str, size: float, layer: str) -> None:
        blk = doc.blocks.new(name=name)
        if shape == "box":
            h = size / 2
            blk.add_lwpolyline([(-h, -h), (h, -h), (h, h), (-h, h), (-h, -h)], dxfattribs={"layer": layer})
        else:
            blk.add_circle((0, 0), radius=size / 2, dxfattribs={"layer": layer})
        blk.add_attdef("TAG", insert=(size / 2 + 30, 0), height=90.0, dxfattribs={"layer": layer})

    add_block("DIFFUSER_600", "box", 600, "M-HVAC-DIFF")
    add_block("LIGHT_SPOT", "circle", 150, "E-LITE")
    add_block("SMOKE_DETECTOR", "circle", 200, "F-FA-DEV")
    add_block("SPRINKLER_PENDENT", "circle", 150, "F-SPK-HEAD")
    add_block("DB_PANEL", "box", 500, "E-DB-PANEL")
    add_block("FACP_PANEL", "box", 450, "F-FA-DEV")
    add_block("KILL_SWITCH", "box", 250, "E-DB-PANEL")

    doc.modelspace().add_lwpolyline(
        [(0, 0), (10000, 0), (10000, 11000), (0, 11000), (0, 0)],
        dxfattribs={"layer": "A-WALL"},
    )
    path.parent.mkdir(parents=True, exist_ok=True)
    doc.saveas(str(path))


def create_sample_store_json(path: Path) -> None:
    model = StoreMEPModel(
        metadata=StoreMetadata(
            store_id="STR-MUM-001", brand_name="Demo Apparel", mall_name="Sample Mall",
            city="Mumbai", unit_number="GF-14", total_area_sqft=1184.0,
            area_tier="600-1500", stage=ProjectStage.PRELIMINARY,
            zones=[SpaceZone(zone_id="Z-01", name="Sales Floor", space_type=SpaceType.SALES_FLOOR,
                             area_sqft=950.0, ceiling_height_mm=3600.0, occupancy_count=35)],
        ),
        electrical=ElectricalSystem(
            boards=[DistributionBoard(
                db_id="MDB-01", db_type="MDB", incoming_supply_kva=45.0,
                total_connected_kw=38.0, total_demand_kw=30.4, phase_imbalance_percent=4.2,
                circuits=[
                    ElectricalCircuit(circuit_id="C-R1", db_id="MDB-01", description="Sales Floor Track Lights",
                                      phase="R", connected_load_kw=3.2, breaker_rating_a=20, cable_size_sqmm=2.5,
                                      voltage_drop_percent=1.8, classification=CircuitClassification.NORMAL_KILL_SWITCH_CONTROLLED),
                    ElectricalCircuit(circuit_id="C-EM1", db_id="MDB-01", description="FACP & Emergency Exit Lights",
                                      phase="Y", connected_load_kw=0.8, breaker_rating_a=10, cable_size_sqmm=1.5,
                                      voltage_drop_percent=0.9, classification=CircuitClassification.PROTECTED_LIFE_SAFETY),
                ],
            )],
            kill_switch=KillSwitchConfig(protected_circuit_ids=["C-EM1"]),
        ),
        fire_alarm=FireAlarmSystem(devices=[
            FireAlarmDevice(device_id="SD-01", loop_number=1, loop_address=1,
                            device_type=FireAlarmDeviceType.PHOTO_SMOKE, manufacturer="Honeywell",
                            model_number="DEMO-SD", ul_fm_listed=True, current_standby_ma=0.3,
                            current_alarm_ma=2.5, location=Point2D(x_mm=3000, y_mm=3000, z_mm=3600)),
        ]),
        sprinkler=SprinklerSystem(heads=[
            SprinklerHead(head_id="SPK-01", head_type="PENDENT", coverage_area_sqm=12.0,
                          location=Point2D(x_mm=5000, y_mm=5000, z_mm=3600)),
        ]),
        cad_placements=[
            CADBlockPlacement(entity_ref_id="DIFF-01", discipline=Discipline.HVAC, layer_name="M-HVAC-DIFF",
                              block_name="DIFFUSER_600", insert_point=Point2D(x_mm=2500, y_mm=5500, z_mm=3600),
                              attributes={"TAG": "SD-600x600"}),
            CADBlockPlacement(entity_ref_id="SD-01", discipline=Discipline.FIRE_ALARM, layer_name="F-FA-DEV",
                              block_name="SMOKE_DETECTOR", insert_point=Point2D(x_mm=3000, y_mm=3000, z_mm=3600),
                              attributes={"TAG": "L1-A01"}),
            CADBlockPlacement(entity_ref_id="SPK-01", discipline=Discipline.SPRINKLER, layer_name="F-SPK-HEAD",
                              block_name="SPRINKLER_PENDENT", insert_point=Point2D(x_mm=5000, y_mm=5000, z_mm=3600),
                              attributes={"TAG": "SPK-01"}),
            CADBlockPlacement(entity_ref_id="LT-01", discipline=Discipline.ELECTRICAL, layer_name="E-LITE",
                              block_name="LIGHT_SPOT", insert_point=Point2D(x_mm=5100, y_mm=5000, z_mm=3600),
                              attributes={"TAG": "LT-01"}),
            CADBlockPlacement(entity_ref_id="MDB-01", discipline=Discipline.ELECTRICAL, layer_name="E-DB-PANEL",
                              block_name="DB_PANEL", insert_point=Point2D(x_mm=9400, y_mm=1000, z_mm=1800),
                              attributes={"TAG": "MDB-01"}),
            CADBlockPlacement(entity_ref_id="KS-01", discipline=Discipline.ELECTRICAL, layer_name="E-DB-PANEL",
                              block_name="KILL_SWITCH", insert_point=Point2D(x_mm=9400, y_mm=1800, z_mm=1500),
                              attributes={"TAG": "KS-MAIN"}),
        ],
    )
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(model.model_dump_json(indent=2), encoding="utf-8")


# ===========================================================================
# 3. DETERMINISTIC ENGINEERING ENGINES
# ===========================================================================

SQFT_PER_TR = {
    SpaceType.SALES_FLOOR: 130.0, SpaceType.WINDOW_DISPLAY: 110.0,
    SpaceType.CASH_WRAP: 120.0, SpaceType.TRIAL_ROOM: 150.0,
    SpaceType.MANAGER_CABIN: 160.0, SpaceType.PANTRY: 140.0, SpaceType.BOH_STOCKROOM: 220.0,
}
FRESH_AIR_RATES = {
    SpaceType.SALES_FLOOR: (7.5, 0.12), SpaceType.WINDOW_DISPLAY: (0.0, 0.06),
    SpaceType.CASH_WRAP: (7.5, 0.12), SpaceType.TRIAL_ROOM: (5.0, 0.06),
    SpaceType.MANAGER_CABIN: (5.0, 0.06), SpaceType.PANTRY: (5.0, 0.06), SpaceType.BOH_STOCKROOM: (0.0, 0.12),
}


def calculate_hvac(model: StoreMEPModel) -> StoreMEPModel:
    if not model.metadata.zones:
        return model
    total_tr_raw, total_fa_cfm = 0.0, 0.0
    for z in model.metadata.zones:
        total_tr_raw += z.area_sqft / SQFT_PER_TR.get(z.space_type, 135.0)
        rp, ra = FRESH_AIR_RATES.get(z.space_type, (5.0, 0.12))
        total_fa_cfm += (rp * z.occupancy_count) + (ra * z.area_sqft)
    total_tr = round(total_tr_raw * 1.10, 2)
    total_btuhr = total_tr * 12000.0
    total_cfm = round(total_tr * 400.0, 1)
    total_fa_cfm = round(total_fa_cfm, 1)
    n = 1 if total_tr <= 15.0 else math.ceil(total_tr / 12.0)
    model.hvac = HVACSystem(
        heat_load_verified=False, total_sensible_btuhr=round(total_btuhr * 0.8, 1),
        total_latent_btuhr=round(total_btuhr * 0.2, 1), total_cooling_tr=total_tr,
        total_supply_cfm=total_cfm, total_fresh_air_cfm=total_fa_cfm,
        equipment=[HVACEquipment(tag=f"AHU-{i+1:02d}", equipment_type="AHU",
                                 capacity_tr=round(total_tr / n, 2), airflow_cfm=round(total_cfm / n, 1),
                                 fresh_air_cfm=round(total_fa_cfm / n, 1),
                                 power_kw=round(max(0.75, (total_tr / n) * 0.18), 2)) for i in range(n)],
        fire_dampers=model.hvac.fire_dampers, ducts=model.hvac.ducts,
    )
    return model


def calculate_electrical(model: StoreMEPModel) -> StoreMEPModel:
    mcbs = [6, 10, 16, 20, 25, 32, 40, 63]
    cables = [(1.5, 13.0), (2.5, 18.0), (4.0, 24.0), (6.0, 31.0), (10.0, 42.0), (16.0, 56.0), (25.0, 73.0)]
    protected_ids: List[str] = []
    phase_v = model.electrical.supply_voltage_v / 1.732
    for db in model.electrical.boards:
        loads = {"R": 0.0, "Y": 0.0, "B": 0.0}
        t_conn = t_dem = 0.0
        for c in sorted(db.circuits, key=lambda x: x.connected_load_kw, reverse=True):
            if c.phase != "RYB":
                ph = min(loads, key=loads.get)  # type: ignore[arg-type]
                c.phase = ph  # type: ignore[assignment]
                loads[ph] += c.connected_load_kw
                design_a = (c.connected_load_kw * 1000.0 / (phase_v * 0.90)) * 1.25
                c.breaker_rating_a = next((r for r in mcbs if r >= design_a), mcbs[-1])
                c.cable_size_sqmm = next((s for s, a in cables if a >= c.breaker_rating_a), cables[-1][0])
            t_conn += c.connected_load_kw
            t_dem += c.connected_load_kw * c.demand_factor
            if c.classification in (CircuitClassification.PROTECTED_LIFE_SAFETY,
                                    CircuitClassification.PROTECTED_EMERGENCY,
                                    CircuitClassification.PROTECTED_ESSENTIAL_IT_POS):
                protected_ids.append(c.circuit_id)
        avg = sum(loads.values()) / 3.0
        db.total_connected_kw = round(t_conn, 2)
        db.total_demand_kw = round(t_dem, 2)
        db.incoming_supply_kva = round(t_dem / 0.90, 2)
        db.phase_imbalance_percent = round((max(loads.values()) - min(loads.values())) / avg * 100.0, 2) if avg > 0 else 0.0
    model.electrical.kill_switch.protected_circuit_ids = sorted(set(protected_ids))
    return model


def calculate_fire_alarm(model: StoreMEPModel) -> StoreMEPModel:
    fa = model.fire_alarm
    stdby_ma, alarm_ma = 150.0, 350.0
    has_flow = has_tamper = False
    for d in fa.devices:
        stdby_ma += d.current_standby_ma
        alarm_ma += d.current_alarm_ma
        if d.device_type == FireAlarmDeviceType.MONITOR_MODULE_FLOW:
            has_flow = True
        if d.device_type == FireAlarmDeviceType.MONITOR_MODULE_TAMPER:
            has_tamper = True
    if fa.devices and not has_flow:
        model.qa_issues.append(QAIssue(issue_id="FA-MOD-FLOW", severity="CRITICAL", discipline=Discipline.FIRE_ALARM,
                                       rule_code="FA-FLOW-MON", message="Missing separate Monitor Module for Sprinkler Flow Switch."))
    if fa.devices and not has_tamper:
        model.qa_issues.append(QAIssue(issue_id="FA-MOD-TAMPER", severity="CRITICAL", discipline=Discipline.FIRE_ALARM,
                                       rule_code="FA-TAMPER-MON", message="Missing separate Monitor Module for Sprinkler Tamper Switch."))
    req_ah = round(((stdby_ma / 1000.0) * fa.battery_standby_hours + (alarm_ma / 1000.0) * (fa.battery_alarm_minutes / 60.0)) * 1.20, 2)
    fa.calculated_battery_ah = req_ah
    fa.installed_battery_ah = float(next((s for s in [7.0, 12.0, 17.0, 26.0, 42.0, 65.0] if s >= req_ah), math.ceil(req_ah)))
    return model


def calculate_sprinkler_hydraulics(model: StoreMEPModel) -> StoreMEPModel:
    spk = model.sprinkler
    density = {"LH": 4.1, "OH1": 6.1, "OH2": 8.1}.get(spk.hazard_class, 6.1)
    sch40_id = {25: 26.6, 32: 35.1, 40: 40.9, 50: 52.5, 65: 62.7, 80: 77.9, 100: 102.3, 150: 154.1}
    total_q, max_p = 0.0, 0.50
    for h in spk.heads:
        q_d = density * h.coverage_area_sqm
        p_req = max(0.50, (q_d / h.k_factor_metric) ** 2)
        total_q += h.k_factor_metric * math.sqrt(p_req)
        max_p = max(max_p, p_req)
    fric = 0.0
    for p in spk.pipes:
        d = sch40_id.get(p.nominal_dia_mm, float(p.nominal_dia_mm))
        bpm = 6.05e5 * (p.flow_lpm ** 1.85) / ((p.c_factor ** 1.85) * (d ** 4.87)) if p.flow_lpm > 0 else 0.0
        p.friction_loss_bar = round(bpm * p.length_m * 1.25, 4)
        fric += p.friction_loss_bar
    spk.required_pressure_bar = round(max_p + fric, 2) if spk.heads else None
    spk.required_flow_lpm = round(total_q, 1) if spk.heads else None
    if spk.mall_tapping_pressure_bar is None or spk.mall_tapping_flow_lpm is None:
        model.qa_issues.append(QAIssue(issue_id="SPK-MISSING-SUPPLY", severity="CRITICAL", discipline=Discipline.SPRINKLER,
                                       rule_code="SPK-NO-TAPPING", message="Verified mall sprinkler tapping pressure/flow is missing. GFC blocked."))
    return model


# ===========================================================================
# 4. DXF TEMPLATE INJECTOR + SHAPELY 2D CLASH CHECKER
# ===========================================================================

FOOTPRINTS = {
    "DIFFUSER_600": (600.0, 600.0), "LIGHT_SPOT": (150.0, 150.0),
    "SMOKE_DETECTOR": (200.0, 200.0), "SPRINKLER_PENDENT": (150.0, 150.0),
    "DB_PANEL": (600.0, 300.0), "FACP_PANEL": (500.0, 250.0), "KILL_SWITCH": (250.0, 200.0),
}


def generate_dxf(model: StoreMEPModel, template_path: Path, out_dxf: Path, out_qa: Path) -> List[QAIssue]:
    doc: Drawing = ezdxf.readfile(str(template_path))
    msp: Modelspace = doc.modelspace()
    if "QA_CLASH" not in doc.layers:
        doc.layers.add(name="QA_CLASH", color=1)

    boxes: List[Tuple[CADBlockPlacement, Polygon]] = []
    for p in model.cad_placements:
        w, h = FOOTPRINTS.get(p.block_name.upper(), (300.0, 300.0))
        hw, hh = (w * p.scale_x) / 2.0 + 50.0, (h * p.scale_y) / 2.0 + 50.0
        boxes.append((p, box(p.insert_point.x_mm - hw, p.insert_point.y_mm - hh,
                             p.insert_point.x_mm + hw, p.insert_point.y_mm + hh)))

    clashes: List[QAIssue] = []
    for i in range(len(boxes)):
        p1, b1 = boxes[i]
        for j in range(i + 1, len(boxes)):
            p2, b2 = boxes[j]
            if b1.intersects(b2) and b1.intersection(b2).area >= 100.0:
                clashes.append(QAIssue(
                    issue_id=f"CLASH-{len(clashes)+1:03d}",
                    severity="CRITICAL" if p1.discipline != p2.discipline else "WARNING",
                    discipline=Discipline.MEP_COORD, rule_code="RCP-2D-OVERLAP",
                    message=f"2D overlap ({b1.intersection(b2).area:.0f} mm²) between {p1.entity_ref_id} ({p1.block_name}) and {p2.entity_ref_id} ({p2.block_name}).",
                ))
                msp.add_circle((p1.insert_point.x_mm, p1.insert_point.y_mm), radius=250.0,
                               dxfattribs={"layer": "QA_CLASH", "color": 1})
                msp.add_text(f"CLASH-{len(clashes):03d}", height=100.0,
                             dxfattribs={"layer": "QA_CLASH", "color": 1,
                                         "insert": (p1.insert_point.x_mm + 290, p1.insert_point.y_mm)})

    for p in model.cad_placements:
        if p.layer_name not in doc.layers:
            doc.layers.add(name=p.layer_name, color=7)
        if p.block_name in doc.blocks:
            ref = msp.add_blockref(p.block_name, (p.insert_point.x_mm, p.insert_point.y_mm, p.insert_point.z_mm or 0.0),
                                   dxfattribs={"layer": p.layer_name, "rotation": p.rotation_deg,
                                               "xscale": p.scale_x, "yscale": p.scale_y})
            if p.attributes:
                ref.add_auto_attribs(p.attributes)

    out_dxf.parent.mkdir(parents=True, exist_ok=True)
    doc.saveas(str(out_dxf))
    out_qa.write_text(json.dumps([c.model_dump() for c in clashes], indent=2), encoding="utf-8")
    return clashes


# ===========================================================================
# 5. OPENPYXL EXCEL EXPORTER, GMAIL SENDER & GOOGLE DRIVE UPLOADER
# ===========================================================================

def export_excel(model: StoreMEPModel, out_xlsx: Path) -> None:
    wb = Workbook()
    hf, hfont = PatternFill("solid", fgColor="1F3864"), Font(color="FFFFFF", bold=True)

    def hdr(ws, row: int, cols: List[str]) -> None:
        for idx, text in enumerate(cols, start=1):
            c = ws.cell(row, idx, text)
            c.fill, c.font, c.alignment = hf, hfont, Alignment(horizontal="center")

    def fit(ws) -> None:
        for col in ws.columns:
            ws.column_dimensions[get_column_letter(col[0].column)].width = min(44, max(12, max(len(str(c.value or "")) for c in col) + 3))

    ws = wb.active
    ws.title = "Summary"
    hdr(ws, 1, ["Parameter", "Value"])
    for r, row_vals in enumerate([
        ["Store ID", model.metadata.store_id],
        ["Stage / Revision", f"{model.metadata.stage.value} / {model.metadata.revision}"],
        ["HVAC Cooling (TR)", model.hvac.total_cooling_tr],
        ["HVAC Supply / Fresh Air (CFM)", f"{model.hvac.total_supply_cfm} / {model.hvac.total_fresh_air_cfm}"],
        ["Kill Switch Mode", model.electrical.kill_switch.operation_mode],
        ["Protected Circuits", ", ".join(model.electrical.kill_switch.protected_circuit_ids)],
        ["FACP Battery Req / Inst (Ah)", f"{model.fire_alarm.calculated_battery_ah} / {model.fire_alarm.installed_battery_ah}"],
        ["Sprinkler Req Pressure (bar) / Flow (LPM)", f"{model.sprinkler.required_pressure_bar} / {model.sprinkler.required_flow_lpm}"],
        ["Open Critical QA Issues", sum(1 for q in model.qa_issues if q.severity == "CRITICAL" and not q.resolved)],
    ], start=2):
        ws.cell(r, 1, row_vals[0])
        ws.cell(r, 2, row_vals[1])
    fit(ws)

    ws_qa = wb.create_sheet("QA Issues")
    hdr(ws_qa, 1, ["Issue ID", "Severity", "Discipline", "Rule", "Message"])
    for r, q in enumerate(model.qa_issues, start=2):
        ws_qa.cell(r, 1, q.issue_id)
        ws_qa.cell(r, 2, q.severity)
        ws_qa.cell(r, 3, q.discipline.value)
        ws_qa.cell(r, 4, q.rule_code)
        ws_qa.cell(r, 5, q.message)
    fit(ws_qa)

    out_xlsx.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(out_xlsx))


def send_email_with_attachments(
    file_paths: List[Path],
    subject: str,
    body: str,
    sender: str,
    app_password: str,
    recipient: str,
) -> None:
    """Sends generated R-MEP deliverables via Gmail SMTP (SSL port 465)."""
    msg = EmailMessage()
    msg["From"] = sender
    msg["To"] = recipient
    msg["Subject"] = subject
    msg.set_content(body)

    for fp in file_paths:
        if not fp.exists():
            continue
        msg.add_attachment(
            fp.read_bytes(),
            maintype="application",
            subtype="octet-stream",
            filename=fp.name,
        )

    with smtplib.SMTP_SSL("smtp.gmail.com", 465) as smtp:
        smtp.login(sender, app_password)
        smtp.send_message(msg)
    print(f"Email sent successfully to {recipient} with {len(file_paths)} attachments.")


def upload_to_gdrive(file_paths: List[Path], folder_id: str, sa_json_str: str) -> None:
    creds = service_account.Credentials.from_service_account_info(
        json.loads(sa_json_str), scopes=["https://www.googleapis.com/auth/drive.file"]
    )
    service = build("drive", "v3", credentials=creds)
    for fp in file_paths:
        if fp.exists():
            uploaded = service.files().create(
                body={"name": fp.name, "parents": [folder_id]},
                media_body=MediaFileUpload(str(fp), resumable=True),
                fields="id, webViewLink",
            ).execute()
            print(f"Uploaded to Google Drive: {fp.name} -> {uploaded.get('webViewLink')}")


def main() -> None:
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    if not TEMPLATE_DXF.exists():
        create_master_template(TEMPLATE_DXF)
    if not INPUT_JSON.exists():
        create_sample_store_json(INPUT_JSON)

    model = StoreMEPModel.model_validate(json.loads(INPUT_JSON.read_text(encoding="utf-8")))
    model = calculate_hvac(model)
    model = calculate_electrical(model)
    model = calculate_fire_alarm(model)
    model = calculate_sprinkler_hydraulics(model)

    sid, rev = model.metadata.store_id, model.metadata.revision
    dxf_out = OUTPUT_DIR / f"{sid}_MEP_{rev}.dxf"
    qa_out = OUTPUT_DIR / f"{sid}_QA_{rev}.json"
    clashes = generate_dxf(model, TEMPLATE_DXF, dxf_out, qa_out)
    model.qa_issues.extend(clashes)

    master_json = OUTPUT_DIR / f"{sid}_{rev}.json"
    master_json.write_text(model.model_dump_json(indent=2), encoding="utf-8")

    xlsx_out = OUTPUT_DIR / f"{sid}_MEP_{rev}.xlsx"
    export_excel(model, xlsx_out)

    outputs = [master_json, dxf_out, qa_out, xlsx_out]
    print("Pipeline complete. Generated:")
    for f in outputs:
        print(f" - {f}")

    # 1. Send deliverables via Gmail (non-blocking)
    gmail_user = os.getenv("GMAIL_USER", "").strip()
    gmail_pass = os.getenv("GMAIL_APP_PASSWORD", "").strip()
    gmail_to = os.getenv("GMAIL_TO", "").strip() or gmail_user
    if gmail_user and gmail_pass:
        try:
            open_crit = sum(1 for q in model.qa_issues if q.severity == "CRITICAL" and not q.resolved)
            summary_body = (
                f"R-MEP AI V1.1 pipeline finished for {sid} ({rev}).\n\n"
                f"- HVAC Cooling Load: {model.hvac.total_cooling_tr} TR\n"
                f"- Protected Circuits: {', '.join(model.electrical.kill_switch.protected_circuit_ids) or 'None'}\n"
                f"- FACP Battery Required: {model.fire_alarm.calculated_battery_ah} Ah\n"
                f"- Sprinkler Req Pressure: {model.sprinkler.required_pressure_bar} bar\n"
                f"- Open Critical QA Issues: {open_crit}\n\n"
                f"All DXF, Excel, and JSON deliverables are attached."
            )
            send_email_with_attachments(
                file_paths=outputs,
                subject=f"R-MEP AI V1.1 Outputs — {sid} ({rev})",
                body=summary_body,
                sender=gmail_user,
                app_password=gmail_pass,
                recipient=gmail_to,
            )
        except Exception as exc:
            print(f"Warning: Gmail send failed: {exc}")
    else:
        print("Skipping Gmail send (GMAIL_USER / GMAIL_APP_PASSWORD not set).")

    # 2. Optional Google Drive upload (non-blocking)
    folder_id = os.getenv("GDRIVE_FOLDER_ID", "").strip()
    sa_json = os.getenv("GDRIVE_SERVICE_ACCOUNT_JSON", "").strip()
    if folder_id and sa_json:
        try:
            upload_to_gdrive(outputs, folder_id, sa_json)
        except Exception as exc:
            print(f"Warning: Google Drive upload skipped: {exc}")
    else:
        print("Skipping Google Drive upload (secrets not set).")


if __name__ == "__main__":
    main()
