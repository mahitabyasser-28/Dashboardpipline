"""
Pipeline contact-rule alerts (Egypt): emails every Team Leader and every Sales Manager the penalty status of the
people they are in charge of, twice a day (11:00 and 18:00 Cairo time).

Same rules as the "SLA & penalties" tab of the Open Pipeline Health dashboard:
    CONTACT LIMIT   days allowed since the last call / task / meeting logged on the opportunity
                    (Opportunity.LastActivityDate; the creation date if nothing was ever logged)
                        First Meeting 14 · Waiting Release 30 · Negotiating 2 · Closing 1
    POINTS          past the limit by up to 2x = 1 point, up to 3x = 2, beyond that or never contacted = 3,
                    multiplied by the stage weight (Negotiating and Closing x3)
    REP LEVEL       total points of the rep's open opportunities:
                        1-4 Level 1 reminder · 5-9 Level 2 written warning · 10+ Level 3 sales manager
    TEAM LEADER     flagged to the sales manager when the team's on-time rate is under 85%
    (The repeat-offender and "no action logged" rules use the dashboard's shared action log, so they are shown on
     the dashboard only.)

WHO GETS WHAT
    Team Leader     their reps (and their own opportunities): levels, every late opportunity, calls due in 48 h.
    Sales Manager   their team leaders' scores, the Level 3 reps escalated to them, and their Level 2 reps.
    General Manager the sales managers who need escalation (SM_ESCALATION), at GM_SEND_HOURS.
    OPS_TO          opportunities whose owner is in no team (so nothing is lost).
    Hierarchy = the dashboard's rules: rep -> team leader by the owner's "Team for Tracking membership";
    team leader -> sales manager up the Salesforce manager chain (or TL_SALES_MANAGER_OVERRIDE).
    Email addresses come from the User records in Salesforce (EMAIL_OVERRIDE to change one).

HOW TO RUN
    Colab:   run your login cell  sf = Salesforce(username=..., password=..., security_token=...)
             then paste this file into the next cell and run it. Add SMTP_USER / SMTP_PASSWORD to Colab Secrets.
    GitHub:  .github/workflows/pipeline_sla_alerts.yml (sent with this file) runs it at 11:00 and 18:00 Cairo.
             Repository secrets: SF_USERNAME, SF_PASSWORD, SF_SECURITY_TOKEN, SMTP_USER, SMTP_PASSWORD (SF_DOMAIN optional).
    pip install simple-salesforce

    START WITH TEST_MODE = True: every email goes to TEST_TO only (subject starts with [TEST]) so you can check them.
    Set TEST_MODE = False when they look right.
"""

import csv
import html as _html
import os
import re
import smtplib
import sys
from collections import defaultdict
from datetime import date, datetime, timedelta, timezone
from email.message import EmailMessage
from email.utils import formataddr
from zoneinfo import ZoneInfo

# ----------------------------------------------------------------------------- settings
TEST_MODE = True                                   # ◀◀ True = every email goes to TEST_TO only
TEST_TO = ["mahitab.yasser@speakol.com"]
SEND_EMAIL = True                                  # False = only write the HTML previews to OUT_DIR
OPS_TO = ["mahitab.yasser@speakol.com"]            # opportunities whose owner is in no team
ALWAYS_BCC = ["mahitab.yasser@speakol.com"]        # a copy of every email (leave [] for none)
CC_SM_ON_TL_EMAIL = False                          # also copy each team leader's email to their sales manager
EMAIL_OVERRIDE = {}                                # e.g. {"Ayman Osama": "ayman.osama@speakol.com"}

# ◀◀ General Manager report: sales managers who need escalation
GM_NAME = "Ahmed Sarwat"                           # the GM's Salesforce user (email taken from there)
GM_TO = []                                         # set to send elsewhere, e.g. ["ahmed.sarwat@speakol.com"]
GM_SEND_HOURS = [11]                               # GM report at 11:00 only; [11, 18] for both runs
SM_ESCALATION = {                                  # a sales manager is escalated to the GM when ANY is true
    "on_time_below": 85,                           #   their area's on-time rate is under this %
    "flagged_tls": 2,                              #   this many of their team leaders are flagged
    "level3_reps": 3,                              #   this many of their reps are at Level 3
    "hot_late": 3,                                 #   this many Negotiating / Closing opportunities are late
}

DASHBOARD_URL = "https://claude.ai/artifact/NPadgpH9V7ZzcsVhN7yhYJ#penalties"   # ◀◀ the dashboard must be shared
                                                                                   #    with the team to open
SEND_HOURS_CAIRO = [11, 18]                        # scheduled runs: 11:00 and 18:00 Cairo time
SMTP_HOST, SMTP_PORT = os.environ.get("SMTP_HOST") or "smtp.gmail.com", 587
OUT_DIR = "sla_alerts_output"

REGION_FLD, REGION_VAL = "Lead_Region__c", "Egypt"
TEAM_FLD = "team_for_tracking_membership__c"
SALES_MANAGER_NAMES = ["Islam Hussein", "Mohamed Abdelaziz", "Mohamed Elghoul", "Mohamed Karam", "Nouran Elhennawy"]
TEAM_LEADER_NAMES = ["Amr Abass", "Ayman Osama", "Bernadette Atfy", "Kareem Moghazy", "Karim Mohamed", "Khaled Fares",
                     "Mohamed Bassel", "Mohamed Hazem", "Mohamed Samir", "Mohanad Mohamed", "Mostafa Morsy",
                     "Mostafa Zohair", "Osama El Anany"]
TL_SALES_MANAGER_OVERRIDE = {}                     # e.g. {"Amr Abass": "Mohamed Karam"} if Salesforce's manager is wrong

# ◀◀ the rules (keep them the same as the dashboard's "SLA & penalties" tab)
SLA_DAYS = {"Qualified First Meeting": 14, "Qualified - Waiting Release": 30,
            "Qualified Negotiating": 2, "Qualified Closing": 1}
STAGE_WEIGHT = {"Qualified First Meeting": 1, "Qualified - Waiting Release": 1,
                "Qualified Negotiating": 3, "Qualified Closing": 3}
TIERS = (2, 3)                 # up to 2x the limit = 1 point, up to 3x = 2, beyond (or never contacted) = 3
LEVEL_POINTS = (1, 5, 10)      # points for Level 1, 2, 3
TL_COMPLIANCE_TARGET = 85      # % on time under which a team leader is flagged
DUE_SOON_DAYS = 2              # "call within 48 hours" list
MAX_OPPS_PER_REP = 15          # late opportunities listed per rep in an email (the rest are counted)

CAIRO = ZoneInfo("Africa/Cairo")
LEVELS = [("On track", "#2f8a4e", "#dff1e4"), ("Level 1 · Reminder", "#18201f", "#e9ecea"),
          ("Level 2 · Written warning", "#b7791f", "#f8ecd3"), ("Level 3 · Sales manager", "#c2412d", "#f8e0db")]
ACTION = {1: "Remind the rep today. Every late client is contacted within 24 hours.",
          2: "Give a written warning and log it on the dashboard (Log action).",
          3: "Escalated to the sales manager, who decides the consequence."}
INK, MUTED, LINE, SOFT, ACCENT, OK, WARN, BAD = ("#18201f", "#5d6a68", "#dfe4e2", "#f5f6f4", "#0d6670",
                                                 "#2f8a4e", "#b7791f", "#c2412d")


# ----------------------------------------------------------------------------- data
def norm(s):
    return re.sub(r"\s+", " ", (s or "").strip()).lower()


def short_stage(s):
    return re.sub(r"^Qualified\s*-?\s*", "", s or "")


def latest_note(raw, n=150):
    """Last non-empty line of the opportunity notes (the newest update), without HTML."""
    if not raw:
        return ""
    t = re.sub(r"</p>\s*<p>|<br\s*/?>", "\n", str(raw))
    t = _html.unescape(re.sub(r"<[^>]+>", "", t))
    lines = [x.strip() for x in t.splitlines() if x.strip()]
    if not lines:
        return ""
    s = lines[-1]
    return s if len(s) <= n else s[:n - 1] + "…"


def fetch(sf):
    users = {}
    for r in sf.query_all(f"SELECT Id, Name, Email, ManagerId, IsActive, {TEAM_FLD} FROM User")["records"]:
        low = {k.lower(): v for k, v in r.items()}          # Salesforce returns the field as Team_for_Tracking_…
        users[r["Id"]] = {"name": (r.get("Name") or "").strip(), "email": r.get("Email") or "",
                          "mgr": r.get("ManagerId"), "active": r.get("IsActive", True),
                          "team": str(low.get(TEAM_FLD.lower()) or "").strip()}
    if not any(u["team"] for u in users.values()):
        print(f"   🚨 no user has a value in {TEAM_FLD}: check the field name")
    opps = sf.query_all("SELECT Id, Name, StageName, Amount, CreatedDate, LastActivityDate, OwnerId, Owner.Name, "
                        "Account.Name, Opportunity_Notes__c FROM Opportunity "
                        f"WHERE IsClosed = false AND {REGION_FLD} = '{REGION_VAL}'")["records"]
    base = "https://" + sf.sf_instance if getattr(sf, "sf_instance", None) else ""
    return users, opps, base


def hierarchy(users):
    def find(nm, role):
        hits = [u for u, v in users.items() if norm(v["name"]) == norm(nm) and v["active"]]
        if not hits:
            print(f"   ⚠️ {role} '{nm}' not found or inactive in Salesforce, skipped")
            return None
        if len(hits) > 1:                          # same name twice: the one who manages team leaders
            tln = {norm(n) for n in TEAM_LEADER_NAMES}
            hits.sort(key=lambda h: -sum(1 for v in users.values() if v["mgr"] == h and norm(v["name"]) in tln))
        return hits[0]
    SM = {u: users[u]["name"] for u in (find(n, "Sales Manager") for n in SALES_MANAGER_NAMES) if u}
    TL = {u: users[u]["name"] for u in (find(n, "Team Leader") for n in TEAM_LEADER_NAMES) if u}
    sm_by_name = {norm(v): k for k, v in SM.items()}
    tl_sm = {}
    for t in TL:
        ov = next((v for k, v in TL_SALES_MANAGER_OVERRIDE.items() if norm(k) == norm(TL[t])), None)
        if ov and norm(ov) in sm_by_name:
            tl_sm[t] = sm_by_name[norm(ov)]
            continue
        cur, seen = users[t]["mgr"], set()
        while cur and cur in users and cur not in seen and cur not in SM:
            seen.add(cur)
            cur = users[cur]["mgr"]
        tl_sm[t] = cur if cur in SM else None
        if tl_sm[t] is None:
            print(f"   ⚠️ Team Leader '{TL[t]}' has no Sales Manager above them in Salesforce")
    return SM, TL, tl_sm


def build_rows(users, opps, today):
    SM, TL, tl_sm = hierarchy(users)

    def team_to_tl(v):
        v = norm(v)
        if not v:
            return None
        for t, nm in TL.items():
            a = norm(nm)
            if a == v or a.startswith(v) or v.startswith(a):
                return t
        return None

    rows, skipped = [], defaultdict(int)
    for o in opps:
        st = o.get("StageName") or ""
        if st not in SLA_DAYS:
            skipped[st] += 1
            continue
        own = o.get("OwnerId") or ""
        oname = ((o.get("Owner") or {}).get("Name") or users.get(own, {}).get("name") or "—").strip()
        if own in SM:
            sm, tl, rep = own, None, oname
        elif own in TL:
            sm, tl, rep = tl_sm[own], own, f"{oname} (TL)"
        else:
            t = team_to_tl(users.get(own, {}).get("team"))
            sm, tl, rep = (tl_sm[t], t, oname) if t else (None, None, oname)
        la = date.fromisoformat(o["LastActivityDate"][:10]) if o.get("LastActivityDate") else None
        cr = date.fromisoformat(o["CreatedDate"][:10]) if o.get("CreatedDate") else today
        dsa = max(0, (today - (la or cr)).days)
        L, w = SLA_DAYS[st], STAGE_WEIGHT.get(st, 1)
        if dsa > L:
            x = dsa / L
            tier = 3 if la is None else (1 if x <= TIERS[0] else 2 if x <= TIERS[1] else 3)
            pts, left = tier * w, 0
        else:
            pts, left = 0, L - dsa
        rows.append({"id": o["Id"], "name": o.get("Name") or "", "acct": (o.get("Account") or {}).get("Name") or "",
                     "stage": st, "amt": o.get("Amount") or 0, "rep": rep, "tl": tl, "sm": sm,
                     "dsa": dsa, "never": la is None, "la": la, "L": L, "pts": pts, "over": max(0, dsa - L),
                     "left": left, "soon": pts == 0 and left <= min(DUE_SOON_DAYS, L // 2),
                     "today": la == today, "note": latest_note(o.get("Opportunity_Notes__c"))})
    if skipped:
        print(f"   ℹ️ open opportunities in stages without a contact rule (not scored): {dict(skipped)}")
    return rows, SM, TL, tl_sm


def level_of(pts):
    return 3 if pts >= LEVEL_POINTS[2] else 2 if pts >= LEVEL_POINTS[1] else 1 if pts >= LEVEL_POINTS[0] else 0


def rep_stats(rows):
    by = defaultdict(list)
    for r in rows:
        by[r["rep"]].append(r)
    out = []
    for rep, l in by.items():
        late = sorted([r for r in l if r["pts"]], key=lambda r: (-r["pts"], -r["over"] / r["L"], -r["amt"]))
        pts = sum(r["pts"] for r in late)
        out.append({"rep": rep, "rows": l, "n": len(l), "late": late, "b": len(late), "pts": pts, "lv": level_of(pts),
                    "comp": 100 * (len(l) - len(late)) / len(l), "soon": [r for r in l if r["soon"]],
                    "hot": sum(1 for r in late if STAGE_WEIGHT.get(r["stage"], 1) > 1)})
    return sorted(out, key=lambda s: (-s["lv"], -s["pts"], s["comp"], s["rep"]))


def totals(rows):
    late = [r for r in rows if r["pts"]]
    reps = rep_stats(rows)
    return {"n": len(rows), "b": len(late), "pts": sum(r["pts"] for r in late),
            "comp": 100 * (len(rows) - len(late)) / len(rows) if rows else 100.0,
            "value": sum(r["amt"] for r in late), "soon": sum(1 for r in rows if r["soon"]),
            "today": sum(1 for r in rows if r["today"]), "lv": [sum(1 for s in reps if s["lv"] == i) for i in range(4)]}


# ----------------------------------------------------------------------------- email html (inline styles)
def e(x):
    return _html.escape(str(x if x is not None else ""))


def money(v):
    if not v:
        return "—"
    return f"{v / 1e9:,.2f}B" if v >= 1e9 else f"{v / 1e6:,.1f}M" if v >= 1e6 else f"{v / 1e3:,.0f}K"


def pill(lv):
    nm, fg, bg = LEVELS[lv]
    return (f'<span style="display:inline-block;padding:2px 8px;border-radius:10px;background:{bg};color:{fg};'
            f'font-size:12px;font-weight:600;white-space:nowrap">{nm}</span>')


def pct_badge(p):
    fg, bg = (OK, "#dff1e4") if p >= TL_COMPLIANCE_TARGET else ((WARN, "#f8ecd3") if p >= 60 else (BAD, "#f8e0db"))
    return f'<span style="padding:1px 6px;border-radius:4px;background:{bg};color:{fg};font-weight:600">{p:.0f}%</span>'


TH = f'style="text-align:left;padding:6px 8px;border-bottom:2px solid {INK};font-size:12px;color:{MUTED};font-weight:600"'
THR = TH.replace("text-align:left", "text-align:right")
TD = f'style="padding:6px 8px;border-bottom:1px solid {LINE};font-size:13px;vertical-align:top"'
TDR = TD.replace("vertical-align:top", "vertical-align:top;text-align:right;white-space:nowrap")


def tiles(items):
    cells = "".join(f'<td style="padding:4px;width:{100 // len(items)}%"><div style="border:1px solid {LINE};'
                    f'border-top:3px solid {c};border-radius:6px;padding:10px 12px;background:#fff">'
                    f'<div style="font-size:12px;color:{MUTED}">{e(l)}</div>'
                    f'<div style="font-size:24px;font-weight:700;color:{INK};line-height:1.2">{v}</div>'
                    f'<div style="font-size:12px;color:{MUTED}">{s}</div></div></td>' for l, v, s, c in items)
    return f'<table role="presentation" style="width:100%;border-collapse:collapse;margin:8px 0 14px"><tr>{cells}</tr></table>'


def h2(t, sub=""):
    return (f'<h2 style="font-size:16px;margin:22px 0 6px;color:{INK}">{e(t)}'
            + (f' <span style="font-weight:400;font-size:13px;color:{MUTED}">{e(sub)}</span>' if sub else "") + '</h2>')


def opp_link(r, base):
    nm = e(r["name"])
    return f'<a href="{e(base)}/{e(r["id"])}" style="color:{INK};font-weight:600">{nm}</a>' if base else f"<b>{nm}</b>"


def late_table(late, base, limit=MAX_OPPS_PER_REP):
    head = (f'<tr><th {TH}>Opportunity</th><th {TH}>Stage</th><th {THR}>Days since contact</th><th {THR}>Limit</th>'
            f'<th {THR}>Points</th><th {THR}>Amount</th><th {TH}>Latest note</th></tr>')
    body = "".join(
        f'<tr><td {TD}>{opp_link(r, base)}<div style="font-size:12px;color:{MUTED}">{e(r["acct"])}</div></td>'
        f'<td {TD}>{e(short_stage(r["stage"]))}</td>'
        f'<td {TDR}><b style="color:{BAD}">{r["dsa"]}</b>{" · never" if r["never"] else ""}</td>'
        f'<td {TDR}>{r["L"]}</td><td {TDR}><b>{r["pts"]}</b></td><td {TDR}>{money(r["amt"])}</td>'
        f'<td {TD}><div dir="auto" style="font-size:12px;color:{MUTED};max-width:260px">{e(r["note"]) or "—"}</div></td></tr>'
        for r in late[:limit])
    more = (f'<p style="font-size:12px;color:{MUTED};margin:4px 0 0">…and {len(late) - limit} more on the dashboard.</p>'
            if len(late) > limit else "")
    return f'<table style="width:100%;border-collapse:collapse;margin:4px 0 6px">{head}{body}</table>{more}'


def soon_list(soon, base, limit=20):
    items = sorted(soon, key=lambda r: (r["left"], -STAGE_WEIGHT.get(r["stage"], 1), -r["amt"]))
    li = "".join(f'<li style="margin:2px 0">{opp_link(r, base)} · {e(r["rep"])} · {e(short_stage(r["stage"]))} · '
                 f'<b>{"today" if r["left"] == 0 else str(r["left"]) + " day" + ("s" if r["left"] > 1 else "")} left</b></li>'
                 for r in items[:limit])
    more = f'<li style="color:{MUTED}">…and {len(items) - limit} more</li>' if len(items) > limit else ""
    return f'<ul style="margin:4px 0;padding-left:18px;font-size:13px">{li}{more}</ul>'


def button():
    return (f'<p style="margin:18px 0"><a href="{e(DASHBOARD_URL)}" style="background:{ACCENT};color:#fff;'
            'padding:10px 16px;border-radius:6px;text-decoration:none;font-weight:600;display:inline-block">'
            'Open the pipeline dashboard</a></p>')


def rules_footer():
    lim = " · ".join(f"{short_stage(s)} {d} day{'s' if d > 1 else ''}" for s, d in SLA_DAYS.items())
    return (f'<p style="font-size:12px;color:{MUTED};line-height:1.6;border-top:1px solid {LINE};padding-top:10px;'
            f'margin-top:22px"><b>The rules.</b> Contact every open client at least every: {lim}. Contact = a call, '
            f'task or meeting logged on the opportunity in Salesforce. Points per late opportunity: up to '
            f'{TIERS[0]}x the limit = 1, up to {TIERS[1]}x = 2, beyond or never contacted = 3, times 3 in Negotiating '
            f'and Closing. Level 1 from {LEVEL_POINTS[0]} point, Level 2 from {LEVEL_POINTS[1]}, Level 3 from '
            f'{LEVEL_POINTS[2]}. Team leaders under {TL_COMPLIANCE_TARGET}% on time are flagged to their sales manager. '
            'Log every call in Salesforce: editing the note alone does not count.</p>')


def wrap(title, sub, body):
    return (f'<div style="font-family:Arial,Helvetica,sans-serif;color:{INK};max-width:880px;font-size:14px;'
            f'line-height:1.45"><div style="border-top:4px solid {ACCENT};padding-top:10px">'
            f'<div style="font-size:12px;color:{ACCENT};font-weight:600">Pipeline contact rules · Egypt</div>'
            f'<h1 style="font-size:22px;margin:4px 0 2px">{e(title)}</h1>'
            f'<div style="font-size:13px;color:{MUTED}">{e(sub)}</div></div>{body}{button()}{rules_footer()}</div>')


def kpi_tiles(t, evening):
    return tiles([
        ("On time", pct_badge(t["comp"]), f'{t["n"] - t["b"]:,} of {t["n"]:,} contacted in time', OK if t["comp"] >= TL_COMPLIANCE_TARGET else BAD),
        ("Past the limit", f'{t["b"]:,}', f'EGP {money(t["value"])} · {t["pts"]:,} points', BAD),
        ("Level 2 / Level 3 reps", f'{t["lv"][2]} / {t["lv"][3]}', f'{t["lv"][1]} at Level 1', WARN),
        (("Contacted today" if evening else "Due in 48 hours"),
         f'{t["today"] if evening else t["soon"]:,}',
         "calls, tasks or meetings logged today" if evening else "contact them to avoid points", ACCENT)])


def rep_table(reps, show_tl=False):
    head = (f'<tr><th {TH}>Rep</th>' + (f'<th {TH}>Team leader</th>' if show_tl else "")
            + f'<th {THR}>Open</th><th {THR}>Late</th><th {THR}>On time</th><th {THR}>Points</th>'
              f'<th {TH}>Level</th><th {TH}>What to do</th></tr>')
    body = "".join(
        f'<tr><td {TD}><b>{e(s["rep"])}</b>' + (f'<div style="font-size:12px;color:{MUTED}">{len(s["soon"])} due in 48 h</div>' if s["soon"] else "")
        + '</td>' + (f'<td {TD}>{e(s.get("tl_name", ""))}</td>' if show_tl else "")
        + f'<td {TDR}>{s["n"]}</td><td {TDR}>{s["b"] or "–"}'
        + (f' <span style="color:{BAD}">({s["hot"]} hot)</span>' if s["hot"] else "")
        + f'</td><td {TDR}>{pct_badge(s["comp"])}</td><td {TDR}><b>{s["pts"]}</b></td><td {TD}>{pill(s["lv"])}</td>'
          f'<td {TD}><span style="font-size:12px">{e(ACTION.get(s["lv"], "—"))}</span></td></tr>'
        for s in reps)
    return f'<table style="width:100%;border-collapse:collapse">{head}{body}</table>'


def tl_email(tl_name, sm_name, rows, base, when, evening):
    reps = rep_stats(rows)
    t = totals(rows)
    flagged = t["comp"] < TL_COMPLIANCE_TARGET
    status = (f'<div style="background:#f8e0db;border-left:4px solid {BAD};padding:10px 12px;border-radius:6px;margin:6px 0">'
              f'<b>Your team is under the {TL_COMPLIANCE_TARGET}% target</b> ({t["comp"]:.0f}% on time), so you are '
              f'flagged to {e(sm_name or "your sales manager")}.</div>' if flagged else
              f'<div style="background:#dff1e4;border-left:4px solid {OK};padding:10px 12px;border-radius:6px;margin:6px 0">'
              f'<b>Your team is on target</b> ({t["comp"]:.0f}% on time).</div>')
    body = kpi_tiles(t, evening) + status
    body += h2("Your reps", "most urgent first") + rep_table([s for s in reps if s["pts"] or s["soon"]] or reps)
    for s in [s for s in reps if s["late"]]:
        body += (h2(f'{s["rep"]} · {s["b"]} late · {s["pts"]} point{"" if s["pts"] == 1 else "s"}') + f'<div style="margin:-2px 0 4px">{pill(s["lv"])}</div>'
                 + late_table(s["late"], base))
    soon = [r for r in rows if r["soon"]]
    if soon:
        body += h2("Contact before they become late", f"{len(soon)} within {DUE_SOON_DAYS * 24} hours") + soon_list(soon, base)
    ok = [s["rep"] for s in reps if not s["pts"] and not s["soon"]]
    if ok:
        body += f'<p style="font-size:13px;color:{OK}">On track with nothing due: {e(", ".join(ok))}.</p>'
    subj = (f'{"🔴" if t["lv"][3] else "🟠" if t["lv"][2] else "🟢"} {tl_name}\'s team: {t["b"]} late · {t["lv"][3]} at Level 3 · '
            f'{t["comp"]:.0f}% on time · {when}')
    return subj, wrap(f"{tl_name}'s team", f"{when} · {len(reps)} reps · {t['n']:,} open opportunities", body)


def sm_email(sm_name, rows, TLn, base, when, evening):
    t = totals(rows)
    by_tl = defaultdict(list)
    for r in rows:
        by_tl[r["tl"]].append(r)
    trow = []
    for tl, l in by_tl.items():
        x = totals(l)
        trow.append((TLn.get(tl, "Your own opportunities"), len({r["rep"] for r in l}), x))
    trow.sort(key=lambda z: (z[2]["comp"] >= TL_COMPLIANCE_TARGET, z[2]["comp"]))
    head = (f'<tr><th {TH}>Team leader</th><th {THR}>Reps</th><th {THR}>Open</th><th {THR}>Late</th><th {THR}>On time</th>'
            f'<th {THR}>Points</th><th {THR}>L2</th><th {THR}>L3</th><th {TH}>Status</th></tr>')
    tb = "".join(f'<tr><td {TD}><b>{e(n)}</b></td><td {TDR}>{reps}</td><td {TDR}>{x["n"]:,}</td><td {TDR}>{x["b"] or "–"}</td>'
                 f'<td {TDR}>{pct_badge(x["comp"])}</td><td {TDR}>{x["pts"]}</td><td {TDR}>{x["lv"][2] or "–"}</td>'
                 f'<td {TDR}>{x["lv"][3] or "–"}</td><td {TD}>'
                 + (f'<b style="color:{BAD}">Flagged to you</b>' if x["comp"] < TL_COMPLIANCE_TARGET else f'<span style="color:{OK}">On target</span>')
                 + '</td></tr>' for n, reps, x in trow)
    body = kpi_tiles(t, evening) + h2("Your team leaders", f"flagged under {TL_COMPLIANCE_TARGET}% on time") \
        + f'<table style="width:100%;border-collapse:collapse">{head}{tb}</table>'
    reps = rep_stats(rows)
    tl_of_rep = {r["rep"]: TLn.get(r["tl"], "—") for r in rows}
    for s in reps:
        s["tl_name"] = tl_of_rep.get(s["rep"], "—")
    l3 = [s for s in reps if s["lv"] == 3]
    body += h2("Level 3 · escalated to you", f"{len(l3)} rep{'s' if len(l3) != 1 else ''}")
    if l3:
        for s in l3:
            body += (f'<h3 style="font-size:14px;margin:14px 0 4px">{e(s["rep"])} <span style="font-weight:400;color:{MUTED}">'
                     f'· {e(s["tl_name"])} · {s["b"]} late · {s["pts"]} points</span></h3>' + late_table(s["late"], base, 8))
    else:
        body += f'<p style="color:{OK}">No rep is at Level 3.</p>'
    l2 = [s for s in reps if s["lv"] == 2]
    if l2:
        body += h2("Level 2 · written warning from the team leader", f"{len(l2)} reps") + rep_table(l2, show_tl=True)
    nf = sum(1 for _, _, x in trow if x["comp"] < TL_COMPLIANCE_TARGET)
    subj = (f'{"🔴" if t["lv"][3] else "🟠" if t["lv"][2] else "🟢"} {sm_name}: {t["lv"][3]} rep{"" if t["lv"][3] == 1 else "s"} '
            f'at Level 3 · {nf} team leader{"" if nf == 1 else "s"} flagged · {when}')
    return subj, wrap(f"{sm_name} · teams overview", f"{when} · {len(trow)} teams · {len(reps)} reps · {t['n']:,} open opportunities", body)


def ops_email(rows, base, when):
    reps = rep_stats(rows)
    body = (f'<p>These open opportunities belong to people who are in no team (their Team for Tracking membership '
            f'matches no team leader), so no team leader or sales manager receives them. Fix the user records in '
            f'Salesforce or add the team leader to TEAM_LEADER_NAMES.</p>' + kpi_tiles(totals(rows), False)
            + rep_table(reps))
    return f"Pipeline contact rules: {len(rows)} opportunities with no team · {when}", wrap("Owners in no team", when, body)



def sm_status(rows, TLn):
    """Scores of one sales manager's area and the reasons to escalate them (SM_ESCALATION)."""
    t = totals(rows)
    by_tl = defaultdict(list)
    for r in rows:
        by_tl[r["tl"]].append(r)
    flagged = sorted((TLn[tl], totals(l)["comp"]) for tl, l in by_tl.items()
                     if tl in TLn and totals(l)["comp"] < TL_COMPLIANCE_TARGET)
    reps = rep_stats(rows)
    l3 = [s for s in reps if s["lv"] == 3]
    hot = sorted([r for r in rows if r["pts"] and STAGE_WEIGHT.get(r["stage"], 1) > 1], key=lambda r: -r["amt"])
    E = SM_ESCALATION
    why = []
    if t["comp"] < E["on_time_below"]:
        why.append(f'on-time rate {t["comp"]:.0f}%, under {E["on_time_below"]}%')
    if len(flagged) >= E["flagged_tls"]:
        why.append(f'{len(flagged)} team leaders flagged')
    if len(l3) >= E["level3_reps"]:
        why.append(f'{len(l3)} reps at Level 3')
    if len(hot) >= E["hot_late"]:
        why.append(f'{len(hot)} Negotiating / Closing deals late (EGP {money(sum(r["amt"] for r in hot))})')
    return {"t": t, "teams": sum(1 for tl in by_tl if tl in TLn), "reps": len(reps), "flagged": flagged,
            "l3": l3, "hot": hot, "why": why}


def gm_email(rows, SM, TL, tl_sm, base, when):
    TLn = TL
    areas = []
    for sm, nm in SM.items():
        mine = [r for r in rows if r["sm"] == sm]
        if mine:
            areas.append((nm, sm_status(mine, TLn)))
    for tl in [t for t in TL if not tl_sm.get(t)]:              # team leaders with no sales manager above them
        mine = [r for r in rows if r["tl"] == tl]
        if mine:
            areas.append((f"No sales manager: {TL[tl]}'s team", sm_status(mine, TLn)))
    areas.sort(key=lambda a: (-len(a[1]["why"]), a[1]["t"]["comp"]))
    esc = [a for a in areas if a[1]["why"]]
    t = totals(rows)
    l3_all = sum(len(a[1]["l3"]) for a in areas)
    body = tiles([
        ("Branch on time", pct_badge(t["comp"]), f'{t["n"] - t["b"]:,} of {t["n"]:,} contacted in time',
         OK if t["comp"] >= TL_COMPLIANCE_TARGET else BAD),
        ("Past the limit", f'{t["b"]:,}', f'EGP {money(t["value"])} in pipeline', BAD),
        ("Reps at Level 3", f'{t["lv"][3]}', f'{l3_all} under a sales manager', WARN),
        ("Sales managers escalated", f'{len(esc)} of {len(areas)}', "need your decision" if esc else "none today",
         BAD if esc else OK)])
    body += h2("Sales managers who need your attention", f"{len(esc)} escalated")
    if not esc:
        body += f'<p style="color:{OK}">No sales manager meets an escalation rule today.</p>'
    for nm, a in esc:
        x = a["t"]
        body += (f'<div style="border:1px solid {LINE};border-left:4px solid {BAD};border-radius:6px;padding:10px 14px;'
                 f'margin:10px 0"><div style="font-size:16px;font-weight:700">{e(nm)} <span style="font-weight:400;'
                 f'font-size:13px;color:{MUTED}">{a["teams"]} teams · {a["reps"]} reps · {x["n"]:,} open · '
                 f'{x["comp"]:.0f}% on time · {x["pts"]} points</span></div>'
                 f'<ul style="margin:6px 0 8px;padding-left:18px;color:{BAD};font-weight:600">'
                 + "".join(f"<li>{e(w)}</li>" for w in a["why"]) + "</ul>")
        if a["flagged"]:
            body += (f'<div style="font-size:13px;margin:4px 0"><b>Flagged team leaders:</b> '
                     + ", ".join(f'{e(n)} ({c:.0f}%)' for n, c in a["flagged"]) + "</div>")
        if a["l3"]:
            body += (f'<div style="font-size:13px;margin:4px 0"><b>Level 3 reps:</b> '
                     + ", ".join(f'{e(s["rep"])} ({s["b"]} late, {s["pts"]} pts)' for s in a["l3"]) + "</div>")
        if a["hot"]:
            hh = (f'<tr><th {TH}>Late Negotiating / Closing deal</th><th {TH}>Rep</th><th {TH}>Stage</th>'
                  f'<th {THR}>Days since contact</th><th {THR}>Amount</th><th {TH}>Latest note</th></tr>')
            hb = "".join(f'<tr><td {TD}>{opp_link(r, base)}</td><td {TD}>{e(r["rep"])}</td><td {TD}>{e(short_stage(r["stage"]))}</td>'
                         f'<td {TDR}><b style="color:{BAD}">{r["dsa"]}</b> / {r["L"]}</td><td {TDR}>{money(r["amt"])}</td>'
                         f'<td {TD}><div dir="auto" style="font-size:12px;color:{MUTED};max-width:240px">{e(r["note"]) or "—"}</div></td></tr>'
                         for r in a["hot"][:8])
            body += f'<table style="width:100%;border-collapse:collapse;margin:6px 0">{hh}{hb}</table>'
        body += "</div>"
    head = (f'<tr><th {TH}>Sales manager</th><th {THR}>Teams</th><th {THR}>Reps</th><th {THR}>Open</th><th {THR}>Late</th>'
            f'<th {THR}>On time</th><th {THR}>Points</th><th {THR}>TLs flagged</th><th {THR}>L3 reps</th>'
            f'<th {THR}>Hot late</th><th {THR}>At stake</th><th {TH}>Status</th></tr>')
    tb = "".join(f'<tr><td {TD}><b>{e(nm)}</b></td><td {TDR}>{a["teams"]}</td><td {TDR}>{a["reps"]}</td>'
                 f'<td {TDR}>{a["t"]["n"]:,}</td><td {TDR}>{a["t"]["b"] or "–"}</td><td {TDR}>{pct_badge(a["t"]["comp"])}</td>'
                 f'<td {TDR}>{a["t"]["pts"]}</td><td {TDR}>{len(a["flagged"]) or "–"}</td><td {TDR}>{len(a["l3"]) or "–"}</td>'
                 f'<td {TDR}>{len(a["hot"]) or "–"}</td><td {TDR}>{money(a["t"]["value"])}</td><td {TD}>'
                 + (f'<b style="color:{BAD}">Escalated</b>' if a["why"] else f'<span style="color:{OK}">On track</span>')
                 + "</td></tr>" for nm, a in areas)
    body += h2("All sales managers") + f'<table style="width:100%;border-collapse:collapse">{head}{tb}</table>'
    big = sorted([r for r in rows if r["pts"]], key=lambda r: -r["amt"])[:10]
    if big:
        nm_of = lambda r: SM.get(r["sm"]) or (f"{TL[r['tl']]}'s team" if r["tl"] in TL else "No team")
        bh = (f'<tr><th {TH}>Deal</th><th {TH}>Sales manager</th><th {TH}>Rep</th><th {TH}>Stage</th>'
              f'<th {THR}>Days since contact</th><th {THR}>Amount</th></tr>')
        bb = "".join(f'<tr><td {TD}>{opp_link(r, base)}</td><td {TD}>{e(nm_of(r))}</td><td {TD}>{e(r["rep"])}</td>'
                     f'<td {TD}>{e(short_stage(r["stage"]))}</td><td {TDR}><b style="color:{BAD}">{r["dsa"]}</b> / {r["L"]}</td>'
                     f'<td {TDR}><b>{money(r["amt"])}</b></td></tr>' for r in big)
        body += h2("Largest late deals", "top 10 by amount") + f'<table style="width:100%;border-collapse:collapse">{bh}{bb}</table>'
    orphan = [r for r in rows if r["tl"] is None and r["sm"] is None]
    if orphan:
        ot = totals(orphan)
        body += (f'<p style="font-size:13px;margin-top:16px;background:{SOFT};padding:10px 12px;border-radius:6px">'
                 f'<b>Not under any sales manager:</b> {ot["n"]:,} open opportunities owned by people in no team, '
                 f'{ot["b"]} of them late ({ot["pts"]} points). Their owners need a team in Salesforce.</p>')
    E = SM_ESCALATION
    body += (f'<p style="font-size:12px;color:{MUTED};margin-top:14px"><b>When a sales manager is escalated.</b> '
             f'Any of: their area is under {E["on_time_below"]}% on time · {E["flagged_tls"]}+ team leaders flagged '
             f'(team under {TL_COMPLIANCE_TARGET}%) · {E["level3_reps"]}+ reps at Level 3 · {E["hot_late"]}+ '
             'Negotiating or Closing deals past their limit.</p>')
    subj = (f'{"🔴" if esc else "🟢"} Sales managers: {len(esc)} escalated · branch {t["comp"]:.0f}% on time · '
            f'{t["lv"][3]} reps at Level 3 · {when}')
    return subj, wrap("Sales manager escalations", f"{when} · for the General Manager", body)

# ----------------------------------------------------------------------------- send
def _secret(name):
    try:
        from google.colab import userdata
        return userdata.get(name)
    except Exception:
        return os.environ.get(name)


def send_all(mails):
    """mails: list of (to list, cc list, subject, html)."""
    os.makedirs(OUT_DIR, exist_ok=True)
    stamp = datetime.now(CAIRO).strftime("%Y%m%d_%H%M")
    for i, (to, cc, subj, body) in enumerate(mails):
        fn = os.path.join(OUT_DIR, f"{stamp}_{i:02d}_{re.sub(r'[^A-Za-z0-9]+', '_', subj)[:60]}.html")
        with open(fn, "w", encoding="utf-8") as f:
            f.write(f"<!-- To: {', '.join(to)} | Cc: {', '.join(cc)} -->\n{body}")
    print(f"   previews written to {OUT_DIR}/")
    log_path = os.path.join(OUT_DIR, "sent_log.csv")
    new_log = not os.path.exists(log_path)
    if not SEND_EMAIL:
        print("   SEND_EMAIL = False: nothing sent")
        return
    user, password = _secret("SMTP_USER"), _secret("SMTP_PASSWORD")
    if not user or not password:
        if os.environ.get("GITHUB_ACTIONS"):
            raise RuntimeError("SMTP_USER / SMTP_PASSWORD secrets are missing")
        print("   Email skipped: add SMTP_USER and SMTP_PASSWORD to Colab Secrets (key icon).")
        return
    sent = 0
    with smtplib.SMTP(SMTP_HOST, SMTP_PORT, timeout=60) as s, open(log_path, "a", newline="", encoding="utf-8") as lf:
        w = csv.writer(lf)
        if new_log:
            w.writerow(["sent_at_cairo", "to", "cc", "subject", "test_mode"])
        s.starttls()
        s.login(user, password)
        for to, cc, subj, body in mails:
            real_to, real_cc = to, cc
            if TEST_MODE:
                subj = f"[TEST · for {', '.join(to)}] {subj}"
                to, cc = TEST_TO, []
            if not to:
                print(f"   ⚠️ no address for: {subj}")
                continue
            m = EmailMessage()
            m["Subject"], m["From"], m["To"] = subj, formataddr(("Pipeline Alerts", user)), ", ".join(to)
            if cc:
                m["Cc"] = ", ".join(cc)
            m.set_content("This email is best viewed in HTML. Open the pipeline dashboard: " + DASHBOARD_URL)
            m.add_alternative(body, subtype="html")
            s.send_message(m, to_addrs=list(dict.fromkeys(to + cc + ([] if TEST_MODE else ALWAYS_BCC))))
            w.writerow([datetime.now(CAIRO).strftime("%Y-%m-%d %H:%M"), "; ".join(real_to), "; ".join(real_cc), subj, TEST_MODE])
            sent += 1
    print(f"   ✉️ sent {sent} email(s){' (TEST MODE → ' + ', '.join(TEST_TO) + ')' if TEST_MODE else ''}")


def run(sf=None, users=None, opps=None, base=None, now=None):
    now = now or datetime.now(CAIRO)
    today = now.date()
    evening = now.hour >= 15
    when = f"{'18:00' if evening else '11:00'} check · {now:%a %d %b %Y}"
    if users is None:
        users, opps, base = fetch(sf)
    print(f"   {len(opps):,} open opportunities · {len(users):,} users")
    rows, SM, TL, tl_sm = build_rows(users, opps, today)
    email_of = lambda uid: EMAIL_OVERRIDE.get(users[uid]["name"]) or users[uid]["email"]
    mails = []
    for tl, nm in TL.items():
        mine = [r for r in rows if r["tl"] == tl]
        if not mine:
            continue
        smn = SM.get(tl_sm.get(tl)) if tl_sm.get(tl) else None
        subj, body = tl_email(nm, smn, mine, base, when, evening)
        cc = [email_of(tl_sm[tl])] if CC_SM_ON_TL_EMAIL and tl_sm.get(tl) else []
        mails.append(([email_of(tl)] if email_of(tl) else [], cc, subj, body))
    for sm, nm in SM.items():
        mine = [r for r in rows if r["sm"] == sm]
        if mine:
            subj, body = sm_email(nm, mine, TL, base, when, evening)
            mails.append(([email_of(sm)] if email_of(sm) else [], [], subj, body))
    if (18 if evening else 11) in GM_SEND_HOURS:
        gm_id = next((u for u, v in users.items() if norm(v["name"]) == norm(GM_NAME) and v["active"]), None)
        gm_to = GM_TO or ([EMAIL_OVERRIDE.get(GM_NAME) or users[gm_id]["email"]] if gm_id else [])
        if not gm_to:
            print(f"   ⚠️ GM '{GM_NAME}' not found in Salesforce: set GM_TO")
        subj, body = gm_email(rows, SM, TL, tl_sm, base, when)
        mails.append((gm_to, [], subj, body))
    orphan = [r for r in rows if r["tl"] is None and r["sm"] is None]
    if orphan and OPS_TO:
        subj, body = ops_email(orphan, base, when)
        mails.append((OPS_TO, [], subj, body))
    t = totals(rows)
    print(f"   {t['comp']:.0f}% on time · {t['b']:,} late · {t['pts']:,} points · Level 3 reps: {t['lv'][3]} · "
          f"{len(mails)} email(s) to build")
    send_all(mails)
    return rows, mails


# ----------------------------------------------------------------------------- schedule (GitHub Actions)
def _slot_for_cron():
    """GitHub starts the job at both possible UTC times for each send (Cairo is UTC+2 in winter, UTC+3 in summer).
    Returns the Cairo send hour this run is for, or None if this run is the wrong one for today's offset."""
    cron = os.environ.get("SCHEDULE_CRON")
    if not cron:
        return -1                                               # manual run: send now
    off = int(datetime.now(CAIRO).utcoffset().total_seconds() // 3600)
    h = int(cron.split()[1])
    return next((s for s in SEND_HOURS_CAIRO if s - 1 - off == h), None)


if __name__ == "__main__" or "sf" in globals():
    slot = _slot_for_cron()
    if slot is None:
        print("Not a send time for today's Cairo offset; nothing to do.")
    else:
        if slot >= 0:                                            # wait until 2 minutes before the send hour
            import time as _t
            now = datetime.now(CAIRO)
            target = now.replace(hour=slot, minute=0, second=0, microsecond=0) - timedelta(minutes=2)
            if (target - now).total_seconds() > 0:
                print(f"Waiting until {target:%H:%M} Cairo time …")
                _t.sleep((target - now).total_seconds())
        if "sf" not in globals() and os.environ.get("SF_USERNAME"):
            from simple_salesforce import Salesforce
            _tok = (os.environ.get("SF_SECURITY_TOKEN") or os.environ.get("SF_TOKEN") or "").strip()
            if not _tok:
                print("   ⚠️ SF_SECURITY_TOKEN is empty: add it under Settings → Secrets and variables → Actions")
            sf = Salesforce(username=os.environ["SF_USERNAME"], password=os.environ.get("SF_PASSWORD", ""),
                            security_token=_tok, domain=os.environ.get("SF_DOMAIN") or "login")
        if "sf" not in globals():
            sys.exit("Run your Salesforce login cell first:  sf = Salesforce(username=..., password=..., security_token=...)")
        run(sf)
