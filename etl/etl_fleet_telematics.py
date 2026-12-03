import json
import os
import re
import warnings
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment

warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")

RAW_DIR = r"c:\laragon\www\Portofolio Rizky\doc Rizky\foto Rizky\Req_Data_12M"
OUT_BI_JSON = r"c:\laragon\www\Portofolio Rizky\client\public\fleet-analytics\fleet_kpi_data.json"
OUT_GOV_JSON = r"c:\laragon\www\Portofolio Rizky\client\public\fleet-governance\fleet_governance_data.json"
OUT_XLSX = r"c:\laragon\www\Portofolio Rizky\client\public\fleet-governance\Fleet_Ops_Governance_Report_12M.xlsx"

MONTH_ORDER = [
    ("2025-Maret.xlsx", "2025-03", "Mar 2025"),
    ("2025-April.xlsx", "2025-04", "Apr 2025"),
    ("2025-Mei.xlsx", "2025-05", "May 2025"),
    ("2025-Juni.xlsx", "2025-06", "Jun 2025"),
    ("2025-Juli.xlsx", "2025-07", "Jul 2025"),
    ("2025-Agustus.xlsx", "2025-08", "Aug 2025"),
    ("2025-Sept.xlsx", "2025-09", "Sep 2025"),
    ("2025-Okt.xlsx", "2025-10", "Oct 2025"),
    ("2025-Nov.xlsx", "2025-11", "Nov 2025"),
    ("2025-Des.xlsx", "2025-12", "Dec 2025"),
    ("2026-Jan.xlsx", "2026-01", "Jan 2026"),
    ("2026-Feb.xlsx", "2026-02", "Feb 2026"),
]


def parse_duration_hours(val):
    if val is None:
        return 0.0
    s = str(val).strip()
    if not s or s == "-----":
        return 0.0
    days = 0
    m = re.match(r"(\d+)\s+days?,?\s*(.+)", s, re.IGNORECASE)
    if m:
        days = int(m.group(1))
        s = m.group(2).strip()
    parts = s.split(":")
    try:
        if len(parts) == 3:
            return days * 24.0 + int(parts[0]) + int(parts[1]) / 60.0 + int(parts[2]) / 3600.0
        if len(parts) == 2:
            return days * 24.0 + int(parts[0]) / 60.0 + int(parts[1]) / 3600.0
    except ValueError:
        return 0.0
    return 0.0


def classify_region(loc):
    if not loc or loc == "-----":
        return "Other / Unknown"
    u = str(loc).upper()
    if any(k in u for k in ["POOL HUMALA", "WAREHOUSE HGM", "BEKASI", "JAWA BARAT", "JAKARTA", "BANTEN", "TANGERANG", "BOGOR", "DEPOK", "KARAWANG", "SUBANG", "CILEGON", "MERAK"]):
        return "Jabodetabek & West Java"
    if any(k in u for k in ["LAMPUNG", "BAKAUHENI", "MESUJI", "TULANG", "NATAR", "PESAWARAN"]):
        return "Lampung Corridor"
    if any(k in u for k in ["PALEMBANG", "SUMATERA SELATAN", "BANYUASIN", "BANYU ASIN", "OGAN", "BANGKA", "BELITUNG"]):
        return "South Sumatra & Bangka"
    if any(k in u for k in ["JAMBI", "RIAU", "PEKANBARU", "INDRAGIRI", "KAMPAR", "SIAK", "ROKAN", "BENGKALIS", "PELALAWAN", "DUMAI"]):
        return "Central Sumatra (Jambi/Riau)"
    if any(k in u for k in ["MEDAN", "SUMATERA UTARA", "ASAHAN", "ACEH", "SIMALUNGUN", "LABUHAN", "SIANTAR", "DELI SERDANG", "PADANGSIDIMPUAN", "MANDAILING", "SERDANG", "LANGKAT", "BINJAI"]):
        return "North Sumatra & Aceh"
    if any(k in u for k in ["BENGKULU", "SUMATERA BARAT", "PADANG", "PASAMAN", "SIJUNJUNG", "SOLOK", "BUKITTINGGI", "AGAM"]):
        return "West Sumatra & Bengkulu"
    return "Other / Transit"


def main():
    unit_map = {}
    driver_map = {}

    def anon_unit(plate):
        p = str(plate or "").strip()
        if not p or p == "-----":
            return "UNIT-UNK"
        if p not in unit_map:
            unit_map[p] = f"UNIT-{len(unit_map) + 1:02d}"
        return unit_map[p]

    def anon_driver(name):
        d = str(name or "").strip()
        if not d or d == "-----":
            return "UNASSIGNED"
        if d not in driver_map:
            driver_map[d] = f"DRV-{len(driver_map) + 1:02d}"
        return driver_map[d]

    monthly_kpis = []
    all_units_by_month = {}
    all_dwell_by_month = {}
    all_routes_global = {}
    unit_12m_agg = {}

    dwell_buckets = [
        ("Parkir 1 Jam", "1-2 Hours"),
        ("Parkir 2 Jam", "2-3 Hours"),
        ("Parkir 3 Jam", "3-4 Hours"),
        ("Parkir 4 Jam", "4-5 Hours"),
        ("Parkir diatas 5 Jam", ">5 Hours"),
    ]

    for fname, period_id, label in MONTH_ORDER:
        fpath = os.path.join(RAW_DIR, fname)
        if not os.path.exists(fpath):
            print("Missing:", fpath)
            continue
        wb = openpyxl.load_workbook(fpath, data_only=True)
        yr_prefix = period_id[:4]

        # 1. Mileage
        mileage_map = {}
        total_mileage = 0.0
        if "jarak tempuh" in wb.sheetnames:
            ws_mil = wb["jarak tempuh"]
            for idx, row in enumerate(ws_mil.iter_rows(values_only=True)):
                if idx == 0 or not row or not row[0]:
                    continue
                u_id = anon_unit(row[0])
                km = float(row[4] or 0.0)
                mileage_map[u_id] = round(km, 1)
                total_mileage += km

        # 2. Stale GPS
        stale_units = set()
        if "Unit latest data" in wb.sheetnames:
            ws_lat = wb["Unit latest data"]
            for idx, row in enumerate(ws_lat.iter_rows(values_only=True)):
                if idx == 0 or not row or not row[0]:
                    continue
                u_id = anon_unit(row[0])
                coord_t = str(row[2] or "").strip()
                if coord_t and not coord_t.startswith(yr_prefix):
                    # Also check if year is older than period year
                    try:
                        c_yr = int(coord_t[:4])
                        p_yr = int(yr_prefix)
                        if c_yr < p_yr:
                            stale_units.add(u_id)
                    except ValueError:
                        pass

        # 3. Posisi Aktual
        units_list = []
        moving_count = 0
        missing_drv = 0
        zero_odo = 0
        stale_gps_count = 0
        region_counts = {}

        if "Posisi Aktual" in wb.sheetnames:
            ws_pos = wb["Posisi Aktual"]
            for idx, row in enumerate(ws_pos.iter_rows(values_only=True)):
                if idx == 0 or not row or not row[1]:
                    continue
                u_id = anon_unit(row[1])
                d_id = anon_driver(row[2])
                speed = float(row[4] or 0.0)
                odo = float(row[5] or 0.0)
                loc = re.sub(r"\s+", " ", str(row[6] or "").strip())
                region = classify_region(loc)
                region_counts[region] = region_counts.get(region, 0) + 1

                is_missing_drv = d_id == "UNASSIGNED"
                is_zero_odo = odo == 0.0
                is_stale = u_id in stale_units

                if speed > 0:
                    moving_count += 1
                if is_missing_drv:
                    missing_drv += 1
                if is_zero_odo:
                    zero_odo += 1
                if is_stale:
                    stale_gps_count += 1

                flags = []
                if is_missing_drv:
                    flags.append("MISSING_DRIVER")
                if is_zero_odo:
                    flags.append("ZERO_ODOMETER")
                if is_stale:
                    flags.append("STALE_GPS")

                m_km = mileage_map.get(u_id, 0.0)
                units_list.append({
                    "periode": period_id,
                    "unitId": u_id,
                    "driverId": d_id,
                    "region": region,
                    "status": "Moving" if speed > 0 else "Parked / Idle",
                    "speedKmh": round(speed, 1),
                    "monthlyMileageKm": m_km,
                    "odometerKm": round(odo, 1),
                    "hasAnomaly": len(flags) > 0,
                    "flags": flags,
                })

                if u_id not in unit_12m_agg:
                    unit_12m_agg[u_id] = {
                        "unitId": u_id,
                        "monthsActive": 0,
                        "totalMileage12M": 0.0,
                        "maxOdometerKm": 0.0,
                        "minPositiveOdoKm": None,
                        "missingDriverMonths": 0,
                        "zeroOdometerMonths": 0,
                        "staleGpsMonths": 0,
                        "primaryRegion": region,
                        "dwellHours12M": 0.0,
                    }
                agg = unit_12m_agg[u_id]
                agg["monthsActive"] += 1
                agg["totalMileage12M"] += m_km
                if odo > agg["maxOdometerKm"]:
                    agg["maxOdometerKm"] = odo
                if odo > 0 and (agg["minPositiveOdoKm"] is None or odo < agg["minPositiveOdoKm"]):
                    agg["minPositiveOdoKm"] = odo
                if is_missing_drv:
                    agg["missingDriverMonths"] += 1
                if is_zero_odo:
                    agg["zeroOdometerMonths"] += 1
                if is_stale:
                    agg["staleGpsMonths"] += 1
                agg["primaryRegion"] = region

        # 4. Trip Monitoring
        sub_trips = 0
        parent_trips = 0
        drive_hours = 0.0
        trip_park_hours = 0.0
        if "Trip Monitoring" in wb.sheetnames:
            ws_trip = wb["Trip Monitoring"]
            for idx, row in enumerate(ws_trip.iter_rows(values_only=True)):
                if idx == 0 or not row or not row[0]:
                    continue
                no_val = str(row[0]).strip()
                route = re.sub(r"\s+", " ", str(row[3] or "").strip())
                d_hrs = parse_duration_hours(row[10])
                p_hrs = parse_duration_hours(row[11])
                if "." in no_val:
                    sub_trips += 1
                    if route:
                        if route not in all_routes_global:
                            all_routes_global[route] = {"route": route, "trips": 0, "driveHours": 0.0, "parkHours": 0.0}
                        all_routes_global[route]["trips"] += 1
                        all_routes_global[route]["driveHours"] += d_hrs
                        all_routes_global[route]["parkHours"] += p_hrs
                else:
                    parent_trips += 1
                    drive_hours += d_hrs
                    trip_park_hours += p_hrs

        # 5. Dwell-time 5 buckets
        dwell_summary = []
        total_dwell_ev = 0
        total_dwell_hrs = 0.0
        for sh_name, b_label in dwell_buckets:
            ev = 0
            hrs = 0.0
            if sh_name in wb.sheetnames:
                ws_d = wb[sh_name]
                for idx, row in enumerate(ws_d.iter_rows(values_only=True)):
                    if idx == 0 or not row or not row[0]:
                        continue
                    no_val = str(row[0]).strip()
                    if "." in no_val:
                        ev += 1
                        h = parse_duration_hours(row[5])
                        hrs += h
                        if row[1]:
                            u_id = anon_unit(row[1])
                            if u_id in unit_12m_agg:
                                unit_12m_agg[u_id]["dwellHours12M"] += h
            total_dwell_ev += ev
            total_dwell_hrs += hrs
            dwell_summary.append({"bucket": b_label, "events": ev, "totalHours": round(hrs, 1)})

        wb.close()

        monthly_kpis.append({
            "periode": period_id,
            "label": label,
            "totalUnits": len(units_list),
            "movingUnits": moving_count,
            "parkedUnits": len(units_list) - moving_count,
            "totalMileageKm": round(total_mileage, 1),
            "subTrips": sub_trips,
            "parentTrips": parent_trips,
            "driveHours": round(drive_hours, 1),
            "tripParkHours": round(trip_park_hours, 1),
            "dwellEvents": total_dwell_ev,
            "dwellHours": round(total_dwell_hrs, 1),
            "anomalies": {
                "missingDriver": missing_drv,
                "zeroOdometer": zero_odo,
                "staleGps": stale_gps_count,
                "totalFlags": missing_drv + zero_odo + stale_gps_count,
            },
            "regionBreakdown": [{"region": k, "count": v} for k, v in sorted(region_counts.items(), key=lambda x: x[1], reverse=True)],
        })
        all_units_by_month[period_id] = units_list
        all_dwell_by_month[period_id] = dwell_summary
        print(f"Processed {period_id}: {len(units_list)} units, {round(total_mileage,1)} km, {sub_trips} trips, {total_dwell_ev} dwell events")

    # Top routes 12M
    top_routes_12m = sorted(all_routes_global.values(), key=lambda x: x["trips"], reverse=True)[:12]
    for rt in top_routes_12m:
        rt["driveHours"] = round(rt["driveHours"], 1)
        rt["parkHours"] = round(rt["parkHours"], 1)

    # 12M Unit Governance & Maintenance Readiness
    governance_units = []
    for u_id, agg in sorted(unit_12m_agg.items()):
        total_flags = agg["missingDriverMonths"] + agg["zeroOdometerMonths"] + agg["staleGpsMonths"]
        score = max(0, round(100 - (total_flags / max(1, agg["monthsActive"] * 3)) * 100, 1))
        total_km = round(agg["totalMileage12M"], 1)
        # Maintenance tier based on 12M mileage & sensor health
        if agg["zeroOdometerMonths"] >= 3 or agg["staleGpsMonths"] >= 1:
            maint_status = "Sensor / GPS Calibration Required"
        elif total_km >= 75000:
            maint_status = "Major Service Due (>75k km/yr)"
        elif total_km >= 40000:
            maint_status = "Periodic PM Scheduled"
        else:
            maint_status = "Normal Operation"

        governance_units.append({
            "unitId": u_id,
            "primaryRegion": agg["primaryRegion"],
            "monthsActive": agg["monthsActive"],
            "totalMileage12M": total_km,
            "dwellHours12M": round(agg["dwellHours12M"], 1),
            "missingDriverMonths": agg["missingDriverMonths"],
            "zeroOdometerMonths": agg["zeroOdometerMonths"],
            "staleGpsMonths": agg["staleGpsMonths"],
            "dataQualityScore": score,
            "maintenanceStatus": maint_status,
        })

    # Totals 12M
    total_12m_km = round(sum(m["totalMileageKm"] for m in monthly_kpis), 1)
    total_12m_trips = sum(m["subTrips"] for m in monthly_kpis)
    total_12m_drive = round(sum(m["driveHours"] for m in monthly_kpis), 1)
    total_12m_dwell_ev = sum(m["dwellEvents"] for m in monthly_kpis)
    total_12m_dwell_hrs = round(sum(m["dwellHours"] for m in monthly_kpis), 1)
    total_12m_flags = sum(m["anomalies"]["totalFlags"] for m in monthly_kpis)

    bi_payload = {
        "metadata": {
            "title": "12-Month Fleet Operations, Dwell-Time & Telematics BI",
            "periodRange": "Mar 2025 – Feb 2026 (12 Months · 132 Excel Sheets)",
            "uniqueUnits": len(unit_map),
            "uniqueDrivers": len(driver_map),
            "anonymized": True,
        },
        "totals12M": {
            "totalMileageKm": total_12m_km,
            "totalSubTrips": total_12m_trips,
            "totalDriveHours": total_12m_drive,
            "totalDwellEvents": total_12m_dwell_ev,
            "totalDwellHours": total_12m_dwell_hrs,
            "totalAnomalyFlags": total_12m_flags,
        },
        "monthlyKpis": monthly_kpis,
        "dwellByMonth": all_dwell_by_month,
        "topRoutes12M": top_routes_12m,
        "unitsByMonth": all_units_by_month,
    }

    gov_payload = {
        "metadata": {
            "title": "Fleet Data Governance, Automated Reporting & Maintenance Readiness",
            "periodRange": "Mar 2025 – Feb 2026 (12 Months)",
            "totalUnitsTracked": len(governance_units),
            "avgDataQualityScore": round(sum(u["dataQualityScore"] for u in governance_units) / max(1, len(governance_units)), 1),
        },
        "monthlyAudit": [
            {
                "periode": m["periode"],
                "label": m["label"],
                "totalUnits": m["totalUnits"],
                "missingDriver": m["anomalies"]["missingDriver"],
                "zeroOdometer": m["anomalies"]["zeroOdometer"],
                "staleGps": m["anomalies"]["staleGps"],
                "totalFlags": m["anomalies"]["totalFlags"],
                "dwellHours": m["dwellHours"],
                "totalMileageKm": m["totalMileageKm"],
            }
            for m in monthly_kpis
        ],
        "unitScorecard": governance_units,
    }

    os.makedirs(os.path.dirname(OUT_BI_JSON), exist_ok=True)
    os.makedirs(os.path.dirname(OUT_GOV_JSON), exist_ok=True)

    with open(OUT_BI_JSON, "w", encoding="utf-8") as f:
        json.dump(bi_payload, f)
    with open(OUT_GOV_JSON, "w", encoding="utf-8") as f:
        json.dump(gov_payload, f)

    # Generate downloadable clean 3-sheet Excel report
    wb_out = openpyxl.Workbook()
    ws1 = wb_out.active
    ws1.title = "Executive_Monthly_KPI"
    headers1 = ["Periode", "Label", "Total Units", "Moving Units", "Total Mileage (km)", "Sub Trips", "Active Drive (hrs)", "Dwell Events", "Total Dwell (hrs)", "Missing Driver", "Zero Odometer", "Stale GPS"]
    ws1.append(headers1)
    for m in monthly_kpis:
        ws1.append([m["periode"], m["label"], m["totalUnits"], m["movingUnits"], m["totalMileageKm"], m["subTrips"], m["driveHours"], m["dwellEvents"], m["dwellHours"], m["anomalies"]["missingDriver"], m["anomalies"]["zeroOdometer"], m["anomalies"]["staleGps"]])

    ws2 = wb_out.create_sheet("Unit_12M_Governance_Scorecard")
    headers2 = ["Unit ID", "Primary Corridor", "Months Active", "12M Mileage (km)", "12M Dwell (hrs)", "Missing Driver Months", "Zero Odo Months", "Stale GPS Months", "Data Quality Score (%)", "Maintenance / Calibration Status"]
    ws2.append(headers2)
    for u in governance_units:
        ws2.append([u["unitId"], u["primaryRegion"], u["monthsActive"], u["totalMileage12M"], u["dwellHours12M"], u["missingDriverMonths"], u["zeroOdometerMonths"], u["staleGpsMonths"], u["dataQualityScore"], u["maintenanceStatus"]])

    ws3 = wb_out.create_sheet("Top_Routes_12M")
    ws3.append(["Route Name", "Total Trips (12M)", "Active Drive (hrs)", "En-Route Park (hrs)"])
    for rt in top_routes_12m:
        ws3.append([rt["route"], rt["trips"], rt["driveHours"], rt["parkHours"]])

    hdr_fill = PatternFill("solid", fgColor="0F172A")
    hdr_font = Font(bold=True, color="FFFFFF")
    for ws in [ws1, ws2, ws3]:
        ws.freeze_panes = "A2"
        for cell in ws[1]:
            cell.fill = hdr_fill
            cell.font = hdr_font
            cell.alignment = Alignment(horizontal="center")

    wb_out.save(OUT_XLSX)
    print("\n=== 12M ETL COMPLETE ===")
    print("Totals 12M:", json.dumps(bi_payload["totals12M"], indent=2))
    print("Unique Units:", len(unit_map), "| Unique Drivers:", len(driver_map), "| Avg DQ Score:", gov_payload["metadata"]["avgDataQualityScore"])


if __name__ == "__main__":
    main()
