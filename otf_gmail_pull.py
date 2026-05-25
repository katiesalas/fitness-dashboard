#!/usr/bin/env python3
"""Pull OTbeatReport workout emails from Gmail and extract workout stats."""

import argparse
import base64
import csv
import re
import sys
from datetime import datetime
from pathlib import Path

from bs4 import BeautifulSoup
from google.auth.transport.requests import Request
from google.oauth2.credentials import Credentials
from google_auth_oauthlib.flow import InstalledAppFlow
from googleapiclient.discovery import build

SCOPES = ["https://www.googleapis.com/auth/gmail.readonly"]
CREDENTIALS_FILE = Path(__file__).parent / "credentials.json"
TOKEN_FILE = Path(__file__).parent / "token.json"

GMAIL_QUERY = "from:OTbeatReport@orangetheoryfitness.com"


def get_gmail_service():
    creds = None
    if TOKEN_FILE.exists():
        creds = Credentials.from_authorized_user_file(str(TOKEN_FILE), SCOPES)
    if not creds or not creds.valid:
        if creds and creds.expired and creds.refresh_token:
            creds.refresh(Request())
        else:
            flow = InstalledAppFlow.from_client_secrets_file(str(CREDENTIALS_FILE), SCOPES)
            creds = flow.run_local_server(port=0)
        TOKEN_FILE.write_text(creds.to_json())
    return build("gmail", "v1", credentials=creds)


def fetch_messages(service, since: str):
    date_obj = datetime.strptime(since, "%Y-%m-%d")
    after = date_obj.strftime("%Y/%m/%d")
    query = f"{GMAIL_QUERY} after:{after}"
    print(f"Query: {query}\n")

    messages, page_token = [], None
    while True:
        kwargs = {"userId": "me", "q": query, "maxResults": 100}
        if page_token:
            kwargs["pageToken"] = page_token
        result = service.users().messages().list(**kwargs).execute()
        messages.extend(result.get("messages", []))
        page_token = result.get("nextPageToken")
        if not page_token:
            break
    return messages


def get_html_body(payload) -> str:
    mime = payload.get("mimeType", "")
    data = payload.get("body", {}).get("data", "")
    if data and mime == "text/html":
        return base64.urlsafe_b64decode(data).decode("utf-8", errors="replace")
    for part in payload.get("parts", []):
        result = get_html_body(part)
        if result:
            return result
    return ""


def parse_int(text: str):
    m = re.search(r"[\d,]+", text.replace(",", ""))
    return int(m.group().replace(",", "")) if m else None


def parse_workout(subject: str, date_header: str, html: str) -> dict:
    soup = BeautifulSoup(html, "html.parser")
    # Use newline separator so we can match values on adjacent lines
    lines = [l.strip() for l in soup.get_text(separator="\n").splitlines() if l.strip()]
    text = "\n".join(lines)

    record = {
        "email_date": date_header,
        "subject": subject,
        "studio": None,
        "class_date": None,
        "calories": None,
        "splat_points": None,
        "steps": None,
        "avg_hr": None,
        "max_hr": None,
        "zones_min": {},
        "treadmill_miles": None,
    }

    # Studio + date: first few lines after "STUDIO WORKOUT SUMMARY"
    m = re.search(r"STUDIO WORKOUT SUMMARY\n(.+?)\n(\d{2}/\d{2}/\d{4})", text)
    if m:
        record["studio"] = m.group(1).strip()
        record["class_date"] = m.group(2)

    # Zone minutes — 5 consecutive integers before "MINUTES / ZONE"
    m = re.search(r"(\d+)\n(\d+)\n(\d+)\n(\d+)\n(\d+)\nMINUTES / ZONE", text)
    if m:
        record["zones_min"] = {
            "gray":   int(m.group(1)),
            "blue":   int(m.group(2)),
            "green":  int(m.group(3)),
            "orange": int(m.group(4)),
            "red":    int(m.group(5)),
        }

    # Calories — number before "CALORIES BURNED"
    m = re.search(r"(\d+)\nCALORIES BURNED", text)
    if m:
        record["calories"] = int(m.group(1))

    # Splat points — number before "SPLAT POINTS"
    m = re.search(r"(\d+)\nSPLAT POINTS", text)
    if m:
        record["splat_points"] = int(m.group(1))

    # Avg HR — number before "AVG. HEART-RATE"
    m = re.search(r"(\d+)\nAVG\. HEART-RATE", text)
    if m:
        record["avg_hr"] = int(m.group(1))

    # Peak/max HR — number after "Peak HR:"
    m = re.search(r"Peak HR:\n(\d+)", text)
    if m:
        record["max_hr"] = int(m.group(1))

    # Steps — number before "STEPS"
    m = re.search(r"([\d,]+)\nSTEPS", text)
    if m:
        record["steps"] = int(m.group(1).replace(",", ""))

    # Treadmill miles
    m = re.search(r"([\d.]+)\nmiles\nTotal Distance", text)
    if m:
        record["treadmill_miles"] = float(m.group(1))

    return record


def main():
    parser = argparse.ArgumentParser(description="Pull OTbeatReport emails from Gmail")
    parser.add_argument("--since", required=True, help="Start date YYYY-MM-DD")
    parser.add_argument("--dry-run", action="store_true", help="Print results, don't save")
    parser.add_argument("--output", default="otf_data.csv", help="Output file (default: otf_data.csv)")
    args = parser.parse_args()

    try:
        datetime.strptime(args.since, "%Y-%m-%d")
    except ValueError:
        print(f"Error: --since must be YYYY-MM-DD, got: {args.since}")
        sys.exit(1)

    print("Authenticating with Gmail...")
    service = get_gmail_service()

    msgs = fetch_messages(service, args.since)
    print(f"Found {len(msgs)} OTbeatReport emails\n")

    records = []
    for i, ref in enumerate(msgs):
        msg = service.users().messages().get(userId="me", id=ref["id"], format="full").execute()
        headers = {h["name"]: h["value"] for h in msg["payload"].get("headers", [])}
        subject = headers.get("Subject", "")
        date = headers.get("Date", "")
        html = get_html_body(msg["payload"])
        record = parse_workout(subject, date, html)
        records.append(record)

        # Dry-run: one line per email
        cal  = f"{record['calories']:4d} cal"          if record["calories"]     is not None else "   ? cal"
        spl  = f"{record['splat_points']:2d} splat"    if record["splat_points"] is not None else " ? splat"
        avg  = f"avg {record['avg_hr']:3d} bpm"        if record["avg_hr"]       is not None else "avg   ? bpm"
        max_ = f"max {record['max_hr']:3d} bpm"        if record["max_hr"]       is not None else "max   ? bpm"
        d    = record["class_date"] or date[:16]
        print(f"  {i+1:3d}. {d}  {cal}  {spl}  {avg}  {max_}")

    print(f"\n{len(records)} workouts from {args.since} to today")

    if args.dry_run:
        print("[dry-run] Nothing saved.")
        return

    out = Path(args.output)
    fieldnames = [
        "class_date", "studio", "calories", "splat_points", "steps",
        "avg_hr", "max_hr",
        "zone_gray_min", "zone_blue_min", "zone_green_min", "zone_orange_min", "zone_red_min",
        "treadmill_miles",
    ]
    with out.open("w", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=fieldnames, extrasaction="ignore")
        writer.writeheader()
        for r in records:
            row = {k: r.get(k) for k in fieldnames}
            zones = r.get("zones_min", {})
            row["zone_gray_min"]   = zones.get("gray")
            row["zone_blue_min"]   = zones.get("blue")
            row["zone_green_min"]  = zones.get("green")
            row["zone_orange_min"] = zones.get("orange")
            row["zone_red_min"]    = zones.get("red")
            writer.writerow(row)
    print(f"Saved {len(records)} rows to {out}")


if __name__ == "__main__":
    main()
