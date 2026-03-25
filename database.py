import os
import json
from supabase import create_client, Client

SUPABASE_URL = os.getenv("SUPABASE_URL", "https://ynomqzrzeawdchwwuveq.supabase.co")
SUPABASE_KEY = os.getenv("SUPABASE_KEY", "eyJhbGciOiJIUzI1NiIsInR5cCI6IkpXVCJ9.eyJpc3MiOiJzdXBhYmFzZSIsInJlZiI6Inlub21xenJ6ZWF3ZGNod3d1dmVxIiwicm9sZSI6ImFub24iLCJpYXQiOjE3NzQ0MjM0MjQsImV4cCI6MjA4OTk5OTQyNH0.QQerKQJBKjtuooYBwsQ0eX6L3NhErTO_Ei68GbmyThk")

def get_client() -> Client:
    return create_client(SUPABASE_URL, SUPABASE_KEY)

def save_data(date: str, data_type: str, file_name: str, data_json: dict):
    sb = get_client()
    sb.table("daily_data").upsert({
        "date": date,
        "data_type": data_type,
        "file_name": file_name,
        "data_json": data_json
    }, on_conflict="date,data_type").execute()

def get_day_status(date: str) -> dict:
    sb = get_client()
    res = sb.table("daily_data").select("data_type, file_name, uploaded_at").eq("date", date).execute()
    status = {}
    for row in res.data:
        status[row["data_type"]] = {
            "file": row["file_name"],
            "at": row["uploaded_at"]
        }
    return status

def get_day_data(date: str) -> dict:
    sb = get_client()
    res = sb.table("daily_data").select("data_type, data_json").eq("date", date).execute()
    result = {}
    for row in res.data:
        result[row["data_type"]] = row["data_json"]
    return result

def save_journal(date: str, journals_json: dict, summary: str):
    sb = get_client()
    sb.table("generated_journals").upsert({
        "date": date,
        "journals_json": journals_json,
        "summary": summary
    }, on_conflict="date").execute()

def get_journal(date: str):
    sb = get_client()
    res = sb.table("generated_journals").select("journals_json, summary").eq("date", date).execute()
    return res.data[0] if res.data else None

def get_all_days(limit: int = 10) -> list:
    sb = get_client()
    res = sb.table("daily_data").select("date, data_type").order("date", desc=True).limit(50).execute()

    days = {}
    for row in res.data:
        d = row["date"]
        if d not in days:
            days[d] = []
        days[d].append(row["data_type"])

    gen_res = sb.table("generated_journals").select("date").execute()
    generated = {r["date"] for r in gen_res.data}

    result = []
    for date, types in sorted(days.items(), reverse=True)[:limit]:
        result.append({
            "date": date,
            "types": types,
            "generated": date in generated
        })
    return result

def get_incomplete_days(days_ago: int = 2) -> list:
    from datetime import datetime, timedelta
    cutoff = (datetime.now() - timedelta(days=days_ago)).strftime("%Y-%m-%d")
    sb = get_client()

    all_res = sb.table("daily_data").select("date").lte("date", cutoff).execute()
    all_dates = {r["date"] for r in all_res.data}

    gen_res = sb.table("generated_journals").select("date").execute()
    generated = {r["date"] for r in gen_res.data}

    return list(all_dates - generated)
