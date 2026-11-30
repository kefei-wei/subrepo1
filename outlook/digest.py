"""Turn stored thread analyses into a short HTML digest email."""
from __future__ import annotations

import datetime as dt
from html import escape

URGENCY_COLOR = {5: "#b00020", 4: "#d35400", 3: "#b7950b", 2: "#555555", 1: "#888888"}
FONT = "font-family:Segoe UI,Calibri,Arial,sans-serif;font-size:14px;color:#222;"


def score(t: dict) -> int:
    a = t["analysis"]
    return (
        a["urgency"] * 2
        + a["importance"]
        + (t["weight"] or 0)
        + 2 * (t["to_me"] or 0)
        + 2 * (t["vip"] or 0)
        + (t["high_importance"] or 0)
        + (2 if a["status"] == "needs_my_action" else 0)
    )


def _when(s: str) -> str:
    d = dt.datetime.strptime(s[:16], "%Y-%m-%d %H:%M")
    return d.strftime("%a %m/%d %I:%M %p").replace(" 0", " ")


def _badge(u: int) -> str:
    return (
        f'<span style="color:#fff;background:{URGENCY_COLOR[u]};padding:1px 6px;'
        f'border-radius:3px;font-size:12px;">U{u}</span>'
    )


def _thread_html(t: dict, show_actions: bool = True) -> str:
    a = t["analysis"]
    meta = f'last from {escape(t["last_sender"] or "?")}, {_when(t["newest"])}'
    if t.get("folders"):
        meta += f' &middot; {escape(t["folders"])}'
    html = (
        f'<div style="margin:0 0 14px 0;">{_badge(a["urgency"])} '
        f'<b>{escape(t["topic"] or "(no subject)")}</b>'
        f'<br><span style="color:#666;font-size:12px;">{meta}</span>'
        f'<br>{escape(a["summary"])}'
    )
    if show_actions and a["action_items"]:
        html += '<ul style="margin:4px 0 0 0;">'
        for it in a["action_items"]:
            due = f' <b style="color:#b00020;">due {escape(it["deadline"])}</b>' if it["deadline"] else ""
            by = f' <span style="color:#666;">({escape(it["requested_by"])})</span>' if it["requested_by"] else ""
            html += f"<li>{escape(it['task'])}{due}{by}</li>"
        html += "</ul>"
    return html + "</div>"


def _one_liner(t: dict) -> str:
    a = t["analysis"]
    return (
        f'<li><b>{escape(t["topic"] or "(no subject)")}</b> '
        f'<span style="color:#666;">({escape(t["last_sender"] or "?")})</span> '
        f'&mdash; {escape(a["summary"])}</li>'
    )


def _section(title: str, body: str) -> str:
    return (
        f'<h3 style="margin:18px 0 8px 0;font-size:16px;border-bottom:1px solid #ddd;'
        f'padding-bottom:3px;">{title}</h3>{body}'
    )


def categorize(threads: list[dict], new_since: str) -> dict:
    """Score, sort and split threads into the digest/report sections."""
    for t in threads:
        t["new"] = t["newest"] > new_since
        t["score"] = score(t)
    threads.sort(key=lambda t: t["score"], reverse=True)

    open_ = [t for t in threads if t["analysis"]["status"] != "resolved"]
    # Urgent: open action items at any age, or anything else urgent that is new.
    urgent = [t for t in open_ if t["analysis"]["urgency"] >= 4
              and (t["new"] or t["analysis"]["status"] == "needs_my_action")]
    ids = {t["conversation_id"] for t in urgent}
    return {
        "urgent": urgent,
        "actions": [t for t in open_ if t["new"] and t["analysis"]["status"] == "needs_my_action"
                    and t["conversation_id"] not in ids],
        "still_open": [t for t in open_ if not t["new"] and t["analysis"]["status"] == "needs_my_action"
                       and t["conversation_id"] not in ids],
        "waiting": [t for t in open_ if t["new"] and t["analysis"]["status"] == "waiting_on_others"
                    and t["conversation_id"] not in ids],
        "fyi": [t for t in threads if t["new"] and t["analysis"]["status"] in ("fyi", "resolved")
                and t["conversation_id"] not in ids],
    }


def build_digest(
    threads: list[dict],
    counts: list[tuple[str, int, int]],
    last_digest: str,
    now: dt.datetime,
    cfg: dict,
) -> tuple[str, str, int]:
    """Returns (subject, html, number_of_threads_shown)."""
    c = categorize(threads, last_digest)
    urgent, actions, still_open, waiting, fyi = (c[k] for k in ("urgent", "actions", "still_open", "waiting", "fyi"))

    n_items = sum(len(t["analysis"]["action_items"]) for t in urgent + actions + still_open)
    since = _when(last_digest)
    parts = [
        f'<div style="{FONT}">',
        f'<p style="margin:0 0 6px 0;"><b>{len(urgent)}</b> urgent &middot; '
        f'<b>{n_items}</b> action items &middot; {sum(t["new"] for t in threads)} threads with new '
        f'activity since {since}.</p>',
    ]
    if urgent:
        parts.append(_section("Needs attention now", "".join(_thread_html(t) for t in urgent)))
    if actions:
        parts.append(_section("Your action items", "".join(_thread_html(t) for t in actions)))
    if still_open:
        parts.append(_section(
            "Still open from earlier",
            "".join(_thread_html(t) for t in still_open[: cfg.get("still_open_limit", 10)]),
        ))
    if waiting:
        parts.append(_section("Waiting on others", "<ul>" + "".join(_one_liner(t) for t in waiting) + "</ul>"))
    if fyi:
        lim = cfg.get("fyi_limit", 15)
        more = f"<p style='color:#666;'>...and {len(fyi) - lim} more.</p>" if len(fyi) > lim else ""
        parts.append(_section("FYI", "<ul>" + "".join(_one_liner(t) for t in fyi[:lim]) + "</ul>" + more))
    if counts:
        rows = "".join(
            f"<li>{escape(f)}: {n}" + (f" ({h} marked high importance)" if h else "") + "</li>"
            for f, n, h in counts
        )
        parts.append(_section("Not analyzed (count only)", f"<ul>{rows}</ul>"))
    if not (urgent or actions or still_open or waiting or fyi):
        parts.append("<p>Nothing needs your attention right now.</p>")
    parts.append(
        f'<p style="color:#999;font-size:11px;margin-top:20px;">Generated {now:%Y-%m-%d %H:%M} by your '
        f"email agent. Summaries are AI-generated; check the original email before acting.</p></div>"
    )

    half = "AM" if now.hour < 12 else "PM"
    subject = (
        f'{cfg.get("subject_prefix", "[Email Digest]")} {now:%a %m/%d} {half}: '
        f"{len(urgent)} urgent, {n_items} action items"
    )
    shown = len(urgent) + len(actions) + len(still_open) + len(waiting) + len(fyi)
    return subject, "".join(parts), shown
