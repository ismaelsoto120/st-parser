#!/usr/bin/env python3
"""
ServiceTitan Report Parser → Dashboard JSON Bridge
====================================================
Path 2: HVAC Bot sends ST reports → this script parses → writes dashboard_data.json
Path 3: User drops XLSX in upload zone → same parser runs client-side

This runs on the Clawdbot VPS as part of the HVAC bot pipeline.
When new reports arrive, the bot calls: python3 st_parser.py /path/to/reports/

Output: dashboard_data.json (consumed by the React dashboard)
"""
import pandas as pd
import json
import sys
import os
from datetime import datetime, date
from pathlib import Path

# ═══ COMMISSION STRUCTURE (CONFIRMED FROM CAREY'S SPREADSHEET) ═══
COMMISSION = {
    "salary": 100000,
    "targetBonus": 27212,
    "moTarget": 2268,
    "floor": 80,
    "cap": 200,
    "kpi1": {"name": "Gross Margin %", "weight": 0.5},
    "kpi2": {"name": "Revenue", "weight": 0.5},
    "budgetTargets": [
        {"m": "Jan", "revT": 94013, "gmT": 50},
        {"m": "Feb", "revT": 78862, "gmT": 50},
        {"m": "Mar", "revT": 96303, "gmT": 44.2},
        {"m": "Apr", "revT": 121234, "gmT": 50},
        {"m": "May", "revT": 172921, "gmT": 53},
        {"m": "Jun", "revT": 192551, "gmT": 53},
        {"m": "Jul", "revT": 201286, "gmT": 53},
        {"m": "Aug", "revT": 136186, "gmT": 50},
        {"m": "Sep", "revT": 147499, "gmT": 44.2},
        {"m": "Oct", "revT": 127552, "gmT": 50},
        {"m": "Nov", "revT": 142081, "gmT": 50},
        {"m": "Dec", "revT": 121514, "gmT": 48},
    ]
}

# ═══ TEAM ROSTER ═══
TECHS = {
    "Thomas Knight": {"role": "Service Tech", "type": "seller"},
    "Jonathan Alberto": {"role": "Service Tech", "type": "seller"},
    "Roger Bisick Jr": {"role": "Lead Installer", "type": "installer"},
    "Allin Sears": {"role": "Helper", "type": "installer"},
}

def find_column(df, keywords, exact=False):
    """Find column by keyword match"""
    for col in df.columns:
        col_lower = str(col).lower()
        for kw in keywords:
            if exact and kw.lower() == col_lower:
                return col
            elif not exact and kw.lower() in col_lower:
                return col
    return None

def safe_float(val, default=0):
    try:
        if pd.isna(val): return default
        return float(str(val).replace('$','').replace(',','').replace('(','').replace(')',''))
    except: return default

def parse_jobs_report(filepath):
    """Parse ServiceTitan Jobs/Invoice report"""
    df = pd.read_excel(filepath) if str(filepath).endswith(('.xlsx','.xls')) else pd.read_csv(filepath)
    
    rev_col = find_column(df, ['total revenue', 'revenue', 'invoice total', 'total'])
    gm_col = find_column(df, ['gross margin', 'margin', 'gross profit'])
    tech_col = find_column(df, ['technician', 'tech', 'assigned'])
    type_col = find_column(df, ['business unit', 'job type', 'type', 'category'])
    job_col = find_column(df, ['job number', 'job #', 'invoice #', 'job id'])
    
    if not rev_col:
        print(f"WARNING: Could not find revenue column in {filepath}")
        print(f"Available columns: {list(df.columns)}")
        return None
    
    result = {
        "totalRevenue": 0, "totalGP": 0, "totalJobs": 0,
        "techBreakdown": {}, "jobTypes": {},
        "jobs": [], "callbacks": 0
    }
    
    for _, row in df.iterrows():
        rev = safe_float(row.get(rev_col, 0))
        gp = safe_float(row.get(gm_col, 0)) if gm_col else 0
        tech = str(row.get(tech_col, 'Unknown')).strip() if tech_col else 'Unknown'
        jtype = str(row.get(type_col, 'Other')).strip() if type_col else 'Other'
        
        if rev == 0 and gp == 0: continue
        
        result["totalRevenue"] += rev
        result["totalGP"] += gp
        result["totalJobs"] += 1
        
        # Tech breakdown
        if tech not in result["techBreakdown"]:
            result["techBreakdown"][tech] = {"rev": 0, "gp": 0, "jobs": 0, "avgTicket": 0}
        result["techBreakdown"][tech]["rev"] += rev
        result["techBreakdown"][tech]["gp"] += gp
        result["techBreakdown"][tech]["jobs"] += 1
        
        # Job type breakdown
        if jtype not in result["jobTypes"]:
            result["jobTypes"][jtype] = {"rev": 0, "gp": 0, "jobs": 0}
        result["jobTypes"][jtype]["rev"] += rev
        result["jobTypes"][jtype]["gp"] += gp
        result["jobTypes"][jtype]["jobs"] += 1
        
        # Track individual jobs
        result["jobs"].append({
            "id": str(row.get(job_col, '')) if job_col else '',
            "tech": tech, "type": jtype,
            "rev": round(rev, 2), "gp": round(gp, 2),
            "gm": round((gp/rev*100) if rev > 0 else 0, 1)
        })
    
    # Calculate averages
    for tech in result["techBreakdown"]:
        t = result["techBreakdown"][tech]
        t["avgTicket"] = round(t["rev"] / t["jobs"], 2) if t["jobs"] > 0 else 0
        t["gm"] = round((t["gp"] / t["rev"] * 100) if t["rev"] > 0 else 0, 1)
    
    result["gm"] = round((result["totalGP"] / result["totalRevenue"] * 100) if result["totalRevenue"] > 0 else 0, 1)
    
    return result

def parse_estimates_report(filepath):
    """Parse ServiceTitan Estimates/Pipeline report"""
    df = pd.read_excel(filepath) if str(filepath).endswith(('.xlsx','.xls')) else pd.read_csv(filepath)
    
    status_col = find_column(df, ['status', 'estimate status', 'follow-up status'])
    value_col = find_column(df, ['total', 'amount', 'estimate total', 'value'])
    
    if not status_col or not value_col:
        print(f"WARNING: Could not find status/value columns in {filepath}")
        return None
    
    result = {"open": 0, "openValue": 0, "sold": 0, "soldValue": 0, 
              "dismissed": 0, "total": 0, "estimates": []}
    
    for _, row in df.iterrows():
        status = str(row.get(status_col, '')).strip().lower()
        value = safe_float(row.get(value_col, 0))
        
        result["total"] += 1
        
        if 'dismiss' in status:
            result["dismissed"] += 1
        elif 'sold' in status or 'won' in status:
            result["sold"] += 1
            result["soldValue"] += value
        else:
            result["open"] += 1
            result["openValue"] += value
    
    result["closeRate"] = round((result["sold"] / (result["total"] - result["dismissed"]) * 100) 
                                if (result["total"] - result["dismissed"]) > 0 else 0, 1)
    
    return result

def parse_job_costing_report(filepath):
    """Parse ServiceTitan Project Job Costing report"""
    df = pd.read_excel(filepath) if str(filepath).endswith(('.xlsx','.xls')) else pd.read_csv(filepath)
    
    labor_col = find_column(df, ['labor cost', 'labor', 'payroll'])
    material_col = find_column(df, ['material cost', 'materials', 'parts'])
    po_col = find_column(df, ['purchase order', 'po cost', 'po amount'])
    
    result = {"laborCost": 0, "materialCost": 0, "poCost": 0}
    
    for _, row in df.iterrows():
        result["laborCost"] += safe_float(row.get(labor_col, 0)) if labor_col else 0
        result["materialCost"] += safe_float(row.get(material_col, 0)) if material_col else 0
        result["poCost"] += safe_float(row.get(po_col, 0)) if po_col else 0
    
    return result

def calculate_commission(gm_actual, gm_target, rev_actual, rev_target):
    """Calculate commission using Carey's exact formula"""
    gm_achv = min(200, (gm_actual / gm_target * 100)) if gm_target > 0 else 0
    rev_achv = min(200, (rev_actual / rev_target * 100)) if rev_target > 0 else 0
    
    # 80% hard floor per KPI
    kpi1_pay = gm_achv if gm_achv >= 80 else 0
    kpi2_pay = rev_achv if rev_achv >= 80 else 0
    
    # 50/50 weighted
    weighted = min(200, kpi1_pay * 0.5 + kpi2_pay * 0.5)
    
    # Monthly payout
    payout = round(COMMISSION["moTarget"] * (weighted / 100))
    
    return {
        "kpi1": {"actual": gm_actual, "target": gm_target, "achv": round(gm_achv, 1), "aboveFloor": gm_achv >= 80},
        "kpi2": {"actual": rev_actual, "target": rev_target, "achv": round(rev_achv, 1), "aboveFloor": rev_achv >= 80},
        "weighted": round(weighted, 1),
        "payout": payout
    }

def run_sentinel_checks(data):
    """Run Sentinel data integrity validation"""
    checks = []
    
    # Layer 1: Source of Truth
    tech_rev_sum = sum(t["rev"] for t in data.get("techBreakdown", {}).values())
    total_rev = data.get("totalRevenue", 0)
    checks.append({
        "name": "Tech Revenue = Company Revenue",
        "expected": round(total_rev, 2),
        "actual": round(tech_rev_sum, 2),
        "pass": abs(tech_rev_sum - total_rev) < 1,
        "severity": "critical" if abs(tech_rev_sum - total_rev) >= 1 else "pass"
    })
    
    tech_job_sum = sum(t["jobs"] for t in data.get("techBreakdown", {}).values())
    total_jobs = data.get("totalJobs", 0)
    checks.append({
        "name": "Tech Jobs = Company Jobs",
        "expected": total_jobs,
        "actual": tech_job_sum,
        "pass": tech_job_sum == total_jobs,
        "severity": "critical" if tech_job_sum != total_jobs else "pass"
    })
    
    # GM% calculation check
    if total_rev > 0:
        gm_calc = round(data.get("totalGP", 0) / total_rev * 100, 1)
        gm_stated = data.get("gm", 0)
        checks.append({
            "name": "GP/Rev = Stated GM%",
            "expected": gm_stated,
            "actual": gm_calc,
            "pass": abs(gm_calc - gm_stated) < 0.2,
            "severity": "pass" if abs(gm_calc - gm_stated) < 0.2 else "warning"
        })
    
    passed = sum(1 for c in checks if c["severity"] == "pass")
    score = round((passed / len(checks) * 100)) if checks else 0
    
    return {"checks": checks, "passed": passed, "total": len(checks), "score": score}

def build_dashboard_json(reports_dir, output_path="dashboard_data.json"):
    """Main entry point: parse all reports and build dashboard JSON"""
    reports_dir = Path(reports_dir)
    
    # Find report files
    files = list(reports_dir.glob("*.xlsx")) + list(reports_dir.glob("*.xls")) + list(reports_dir.glob("*.csv"))
    
    if not files:
        print(f"No report files found in {reports_dir}")
        return None
    
    print(f"Found {len(files)} report files in {reports_dir}")
    
    # Parse each file
    jobs_data = None
    estimates_data = None
    costing_data = None
    
    for f in files:
        fname = f.name.lower()
        print(f"  Parsing: {f.name}")
        
        try:
            if any(kw in fname for kw in ['invoice', 'job', 'completed']):
                jobs_data = parse_jobs_report(f)
            elif any(kw in fname for kw in ['estimate', 'pipeline', 'opportunity']):
                estimates_data = parse_estimates_report(f)
            elif any(kw in fname for kw in ['costing', 'cost', 'project']):
                costing_data = parse_job_costing_report(f)
            else:
                # Try as jobs report by default
                result = parse_jobs_report(f)
                if result and result["totalJobs"] > 0:
                    if not jobs_data or result["totalJobs"] > jobs_data["totalJobs"]:
                        jobs_data = result
        except Exception as e:
            print(f"  ERROR parsing {f.name}: {e}")
    
    if not jobs_data:
        print("ERROR: No jobs data found")
        return None
    
    # Determine current month targets
    now = datetime.now()
    month_idx = now.month - 1  # 0-indexed
    current_targets = COMMISSION["budgetTargets"][month_idx]
    
    # Calculate days
    import calendar
    days_in_month = calendar.monthrange(now.year, now.month)[1]
    days_passed = now.day
    days_remaining = days_in_month - days_passed
    
    # Project full month revenue
    rev_per_day = jobs_data["totalRevenue"] / days_passed if days_passed > 0 else 0
    projected_rev = rev_per_day * days_in_month
    
    # Commission calculation
    comm_calc = calculate_commission(
        gm_actual=jobs_data["gm"],
        gm_target=current_targets["gmT"],
        rev_actual=projected_rev,
        rev_target=current_targets["revT"]
    )
    
    # Run Sentinel
    sentinel = run_sentinel_checks(jobs_data)
    
    # Build final JSON
    dashboard = {
        "meta": {
            "company": "2 Cool Air Conditioning",
            "location": "Pasco County, FL",
            "generatedAt": datetime.now().isoformat(),
            "reportDate": now.strftime("%Y-%m-%d"),
            "daysInMonth": days_in_month,
            "daysPassed": days_passed,
            "daysRemaining": days_remaining,
            "source": "ServiceTitan via HVAC Bot"
        },
        "revenue": {
            "mtd": round(jobs_data["totalRevenue"], 2),
            "projected": round(projected_rev, 2),
            "target": current_targets["revT"],
            "perDay": round(rev_per_day, 2),
            "neededPerDay": round((current_targets["revT"] - jobs_data["totalRevenue"]) / days_remaining, 2) if days_remaining > 0 else 0
        },
        "margin": {
            "gp": round(jobs_data["totalGP"], 2),
            "gm": jobs_data["gm"],
            "target": current_targets["gmT"],
            "achv": round((jobs_data["gm"] / current_targets["gmT"] * 100) if current_targets["gmT"] > 0 else 0, 1)
        },
        "jobs": {
            "total": jobs_data["totalJobs"],
            "avgTicket": round(jobs_data["totalRevenue"] / jobs_data["totalJobs"], 2) if jobs_data["totalJobs"] > 0 else 0,
            "byType": jobs_data["jobTypes"]
        },
        "techs": jobs_data["techBreakdown"],
        "pipeline": estimates_data or {"open": 0, "openValue": 0, "sold": 0, "soldValue": 0},
        "commission": {
            **COMMISSION,
            "current": comm_calc
        },
        "sentinel": sentinel,
        "costing": costing_data or {}
    }
    
    # Write JSON
    with open(output_path, 'w') as f:
        json.dump(dashboard, f, indent=2, default=str)
    
    print(f"\n✅ Dashboard data written to {output_path}")
    print(f"   Revenue: ${jobs_data['totalRevenue']:,.2f} MTD")
    print(f"   GM%: {jobs_data['gm']}%")
    print(f"   Jobs: {jobs_data['totalJobs']}")
    print(f"   Commission: ${comm_calc['payout']:,} (weighted {comm_calc['weighted']}%)")
    print(f"   Sentinel: {sentinel['score']}% ({sentinel['passed']}/{sentinel['total']} checks)")
    
    return dashboard

if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("Usage: python3 st_parser.py <reports_directory> [output.json]")
        print("  Reports directory should contain ServiceTitan .xlsx/.csv exports")
        sys.exit(1)
    
    reports_dir = sys.argv[1]
    output = sys.argv[2] if len(sys.argv) > 2 else "dashboard_data.json"
    
    result = build_dashboard_json(reports_dir, output)
    if result:
        print("\n✅ Ready for dashboard consumption")
    else:
        print("\n❌ Failed to generate dashboard data")
        sys.exit(1)
