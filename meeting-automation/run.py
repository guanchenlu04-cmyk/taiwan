#!/usr/bin/env python3
"""Create next month's Teams meetings and invite members.

Edit members.csv (and rarely rules.csv), then run:
    python run.py            # preview only, nothing is sent
    python run.py --send     # really create meetings and send invites
Options: --month YYYY-MM  (default: next month)
"""
import argparse, calendar, csv, datetime as dt, json, os, sys

HERE = os.path.dirname(os.path.abspath(__file__))
SENT_LOG = os.path.join(HERE, "sent_log.json")
# Public Microsoft Graph CLI client id: sign in with your own work account.
CLIENT_ID = os.environ.get("GRAPH_CLIENT_ID", "14d82eec-204b-4c2f-b7e8-296a70dab67e")
SCOPES = ["Calendars.ReadWrite", "OnlineMeetings.ReadWrite"]
GRAPH = "https://graph.microsoft.com/v1.0"
DAYS = ["monday", "tuesday", "wednesday", "thursday", "friday", "saturday", "sunday"]


def nth_weekday(year, month, weekday, nth):
    """nth = 1..4 or 'last'. weekday: 0=Monday."""
    if str(nth).lower() == "last":
        d = dt.date(year, month, calendar.monthrange(year, month)[1])
        return d - dt.timedelta(days=(d.weekday() - weekday) % 7)
    first = dt.date(year, month, 1)
    d = first + dt.timedelta(days=(weekday - first.weekday()) % 7 + 7 * (int(nth) - 1))
    if d.month != month:
        raise ValueError(f"No week {nth} {DAYS[weekday]} in {year}-{month:02d}")
    return d


def fmt(d, f):
    """strftime that works on Windows too (no %-d / %-I)."""
    f = f.replace("%-d", str(d.day))
    if hasattr(d, "hour"):
        f = f.replace("%-I", str(d.hour % 12 or 12))
    return d.strftime(f)


def read_csv(name):
    with open(os.path.join(HERE, name), newline="", encoding="utf-8-sig") as f:
        return [{k.strip(): (v or "").strip() for k, v in r.items()} for r in csv.DictReader(f)]


def yes(v):
    return v.strip().lower() in ("yes", "y", "true", "1", "x")


def members_for(body, members):
    out, seen = [], set()
    for m in members:
        if not yes(m.get("Active", "yes")) or not m.get("Email"):
            continue
        if m["Email"].lower() in seen:
            continue
        seen.add(m["Email"].lower())
        bodies = [b.strip().upper() for b in m.get("Bodies", "").replace(";", ",").split(",")]
        if body.upper() in bodies:
            out.append(m)
        else:
            seen.discard(m["Email"].lower())
    return out


def read_text(name):
    p = os.path.join(HERE, name)
    return open(p, encoding="utf-8").read().strip() if os.path.exists(p) else ""


def notice_html(rule, date, start_hm, end_hm):
    """Agenda comes from agenda_<BODY>.txt (one item per line); signature from signature.txt."""
    lines = [l.strip() for l in read_text(f"agenda_{rule['Body'].upper()}.txt").splitlines() if l.strip()]
    agenda = ("<p><b>Agenda</b></p><ol>" + "".join(f"<li>{l}</li>" for l in lines) + "</ol>") if lines else ""
    sig = "<br>".join(read_text("signature.txt").splitlines())
    return (
        f"<p>{rule['Title']}:</p>"
        f"<p>Looking forward to seeing you at {start_hm} on {fmt(date, '%A, %B %-d, %Y')} "
        f"({rule['TimeZone']}). Join with the Teams link in this invitation; no Tulane account is needed.</p>"
        f"{agenda}<p>Many thanks,<br>{sig}</p>"
    )


def plan(month_start, rules, members):
    items = []
    for r in rules:
        if not yes(r.get("Active", "yes")):
            continue
        d = nth_weekday(month_start.year, month_start.month, DAYS.index(r["Weekday"].lower()), r["WeekOfMonth"])
        h, m = (int(x) for x in r["StartTime"].split(":"))
        start = dt.datetime.combine(d, dt.time(h, m))
        end = start + dt.timedelta(minutes=int(r["DurationMin"]))
        items.append(dict(rule=r, date=d, start=start, end=end, people=members_for(r["Body"], members)))
    return items


def get_token():
    import msal
    app = msal.PublicClientApplication(CLIENT_ID, authority="https://login.microsoftonline.com/organizations")
    flow = app.initiate_device_flow(scopes=SCOPES)
    if "user_code" not in flow:
        sys.exit(f"Could not start sign-in: {flow}")
    print(flow["message"])  # tells you to open microsoft.com/devicelogin and enter a code
    res = app.acquire_token_by_device_flow(flow)
    if "access_token" not in res:
        sys.exit(f"Sign-in failed: {res.get('error_description', res)}")
    return res["access_token"]


def send(item, token):
    import requests
    H = {"Authorization": f"Bearer {token}", "Content-Type": "application/json"}
    r = item["rule"]
    fmt = "%Y-%m-%dT%H:%M:%S"
    ev = {
        "subject": f"{r['Title']} - {fmt(item['date'], '%b %-d, %Y')}",
        "body": {"contentType": "HTML", "content": notice_html(r, item["date"], fmt(item["start"], "%-I:%M %p"), fmt(item["end"], "%-I:%M %p"))},
        "start": {"dateTime": item["start"].strftime(fmt), "timeZone": r["TimeZone"]},
        "end": {"dateTime": item["end"].strftime(fmt), "timeZone": r["TimeZone"]},
        "attendees": [{"emailAddress": {"address": p["Email"], "name": p.get("Name", "")}, "type": "required"} for p in item["people"]],
        "isOnlineMeeting": True,
        "onlineMeetingProvider": "teamsForBusiness",
    }
    resp = requests.post(f"{GRAPH}/me/events", headers=H, json=ev, timeout=60)
    if resp.status_code >= 300:
        raise RuntimeError(f"Create event failed: {resp.status_code} {resp.text}")
    join = (resp.json().get("onlineMeeting") or {}).get("joinUrl")
    # Let outside guests skip the lobby.
    try:
        q = requests.get(f"{GRAPH}/me/onlineMeetings", headers=H, params={"$filter": f"JoinWebUrl eq '{join}'"}, timeout=60)
        mid = q.json()["value"][0]["id"]
        p = requests.patch(f"{GRAPH}/me/onlineMeetings/{mid}", headers=H, timeout=60, json={
            "lobbyBypassSettings": {"scope": "everyone", "isDialInBypassEnabled": True},
            "allowedPresenters": "organizer"})
        if p.status_code >= 300:
            raise RuntimeError(p.text)
    except Exception as e:  # invite already sent; just warn
        print(f"  WARNING: could not change lobby setting ({e}). Set 'Who can bypass the lobby' manually or ask IT.")
    return join


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--send", action="store_true", help="actually create meetings and send invites")
    ap.add_argument("--month", help="YYYY-MM (default: next month)")
    a = ap.parse_args()
    if a.month:
        y, m = (int(x) for x in a.month.split("-"))
    else:
        t = dt.date.today()
        y, m = (t.year + (t.month == 12), t.month % 12 + 1)
    items = plan(dt.date(y, m, 1), read_csv("rules.csv"), read_csv("members.csv"))
    log = json.load(open(SENT_LOG)) if os.path.exists(SENT_LOG) else {}
    token = get_token() if a.send else None
    for it in items:
        key = f"{it['rule']['Body']}|{it['date']}"
        names = ", ".join(p["Email"] for p in it["people"]) or "(no members!)"
        print(f"{it['rule']['Title']}: {fmt(it['date'], '%a %b %-d')} {it['start']:%H:%M}-{it['end']:%H:%M} -> {len(it['people'])} invitees: {names}")
        if not a.send:
            continue
        if key in log:
            print("  already sent, skipping"); continue
        if not it["people"]:
            print("  skipped: no members"); continue
        try:
            log[key] = send(it, token)
            json.dump(log, open(SENT_LOG, "w"), indent=2)
            print("  SENT. Join link:", log[key])
        except Exception as e:
            print("  FAILED:", e)
    if not a.send:
        print("\nPreview only. Run with --send to create the meetings.")


if __name__ == "__main__":
    main()
