"""Personal email agent: collect -> analyze threads with Claude -> digest email to yourself.

Usage (from this folder):
  python email_agent.py --list-folders           show your Outlook folder paths for config.yaml
  python email_agent.py --analyze                collect new mail and analyze changed threads (hourly)
  python email_agent.py --analyze --digest       same, then build and send the digest (twice a day)
  python email_agent.py --digest --dry-run       build the digest into digests/ without sending
  python email_agent.py --report                 build an easy-to-read HTML report and open it
  python email_agent.py --analyze --report       fetch and analyze new mail first, then build the report
  python email_agent.py --list-models            show the models your gateway offers
  python email_agent.py --test-llm               send one made-up thread to the model and print the result
"""
from __future__ import annotations

import argparse
import datetime as dt
import logging
import os
import sys
import time
from logging.handlers import RotatingFileHandler
from pathlib import Path

import yaml

from store import Store

HERE = Path(__file__).resolve().parent
FMT = "%Y-%m-%d %H:%M:%S"
log = logging.getLogger("email_agent")


# ---------------------------------------------------------------- setup
def load_config() -> dict:
    with open(HERE / "config.yaml", encoding="utf-8") as f:
        return yaml.safe_load(f)


def setup_logging() -> None:
    (HERE / "logs").mkdir(exist_ok=True)
    handlers: list[logging.Handler] = [
        RotatingFileHandler(HERE / "logs" / "agent.log", maxBytes=2_000_000, backupCount=5, encoding="utf-8")
    ]
    if sys.stdout is not None:  # pythonw has no console
        handlers.append(logging.StreamHandler(sys.stdout))
    logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)s %(name)s: %(message)s",
                        handlers=handlers)


class RunLock:
    """Keeps the hourly and digest runs from overlapping."""

    def __init__(self, path: Path, stale_minutes: int = 60) -> None:
        self.path, self.stale = path, stale_minutes * 60
        self.fd: int | None = None

    def __enter__(self):
        for _ in range(2):
            try:
                self.fd = os.open(self.path, os.O_CREAT | os.O_EXCL | os.O_WRONLY)
                os.write(self.fd, str(os.getpid()).encode())
                return self
            except FileExistsError:
                if time.time() - self.path.stat().st_mtime > self.stale:
                    self.path.unlink(missing_ok=True)
                    continue
                # Another run is active: wait for it rather than skipping (a digest must not be lost).
                for _ in range(60):
                    time.sleep(10)
                    if not self.path.exists():
                        break
        raise SystemExit("Another run is still in progress; giving up.")

    def __exit__(self, *exc):
        if self.fd is not None:
            os.close(self.fd)
        self.path.unlink(missing_ok=True)


def is_vip(rec: dict, vips: list[str]) -> bool:
    name, addr = rec["sender_name"].lower(), rec["sender_addr"].lower()
    for v in vips:
        v = v.lower().strip()
        if v and (v == name or v == addr or (v.startswith("@") and addr.endswith(v))):
            return True
    return False


# ---------------------------------------------------------------- steps
def collect(ol, store: Store, cfg: dict, now: dt.datetime) -> None:
    c = cfg.get("collect", {})
    last = store.get_meta("last_collect")
    if last:
        since = dt.datetime.strptime(last, FMT) - dt.timedelta(hours=c.get("overlap_hours", 2))
    else:
        since = now - dt.timedelta(hours=c.get("first_run_lookback_hours", 48))
    prefix = cfg["digest"].get("subject_prefix", "[Email Digest]")
    vips = cfg.get("vip_senders") or []

    sources = [(f["path"], f.get("mode", "analyze"), int(f.get("weight", 3)), False)
               for f in cfg["folders"] if f.get("mode", "analyze") != "skip"]
    if cfg.get("include_sent_items", True):
        sources.append(("Sent Items", "context", 0, True))

    for path, mode, weight, is_sent in sources:
        try:
            folder = ol.resolve_folder(path)
        except KeyError as e:
            log.error("%s", e)
            continue
        added = 0
        for rec in ol.iter_messages(folder, since, sent_folder=is_sent):
            if rec["subject"].startswith(prefix):
                continue  # never ingest our own digests
            vip = is_vip(rec, vips)
            rec.update(folder=path, mode=mode, weight=weight + (2 if vip else 0), vip=int(vip))
            added += store.add_message(rec)
        store.commit()
        log.info("Collected %d new message(s) from %s", added, path)
    store.set_meta("last_collect", now.strftime(FMT))


def analyze(ol, store: Store, cfg: dict, now: dt.datetime) -> None:
    from analyzer import build_thread_text, make_analyzer

    a = cfg.get("analysis", {})
    window = (now - dt.timedelta(days=a.get("window_days", 3))).strftime(FMT)
    todo = store.threads_needing_analysis(window)
    limit = a.get("max_threads_per_run", 40)
    if len(todo) > limit:
        log.warning("%d threads changed; analyzing the newest %d this run, the rest next run", len(todo), limit)
        todo = todo[:limit]
    if not todo:
        log.info("No changed threads to analyze")
        return

    analyzer = make_analyzer(cfg, ol.my_name, ol.my_address)
    for conv_id, newest in todo:
        msgs = store.thread_messages(conv_id, a.get("max_messages_per_thread", 12))
        text = build_thread_text(msgs, a.get("max_chars_per_message", 3000), a.get("max_chars_latest_message", 8000))
        try:
            result = analyzer.analyze(text)
        except Exception as e:  # leave it unanalyzed; next hourly run retries
            log.error("Analysis failed for '%s': %s", msgs[-1]["topic"], e)
            continue
        store.save_analysis(conv_id, newest, now.strftime(FMT), result)
        log.info("Analyzed '%s': %s U%d, %d action item(s)", msgs[-1]["topic"], result["status"],
                 result["urgency"], len(result["action_items"]))


def digest(ol, store: Store, cfg: dict, now: dt.datetime, dry_run: bool) -> None:
    from digest import build_digest

    d = cfg["digest"]
    last = store.get_meta("last_digest") or (now - dt.timedelta(hours=12)).strftime(FMT)
    window = (now - dt.timedelta(days=d.get("open_item_days", 7))).strftime(FMT)
    threads = store.threads_for_digest(window)
    counts = store.count_only_counts(last)
    subject, html, shown = build_digest(threads, counts, last, now, d)

    out_dir = HERE / "digests"
    out_dir.mkdir(exist_ok=True)
    page = f"<html><head><meta charset='utf-8'><title>{subject}</title></head><body>{html}</body></html>"
    (out_dir / f"digest_{now:%Y%m%d_%H%M}.html").write_text(page, encoding="utf-8")
    (out_dir / "latest.html").write_text(page, encoding="utf-8")
    log.info("Digest built: %s", subject)

    delivery = d.get("delivery", "send")
    if dry_run or delivery == "file":
        log.info("Not emailing (dry run / delivery=file). See digests/latest.html")
        return
    if shown == 0 and not d.get("send_when_empty", True):
        log.info("Nothing to report; skipping email")
    else:
        ol.send_to_self(subject, html, delivery, expected_address=cfg.get("my_address", ""))
        log.info("Digest %s to %s", "saved to Drafts" if delivery == "draft" else "sent", ol.my_address)
    store.set_meta("last_digest", now.strftime(FMT))


def make_report(store: Store, cfg: dict, now: dt.datetime, hours: float | None,
                open_it: bool, my_name: str = "") -> Path:
    from report import build_report

    r = cfg.get("report") or {}
    hours = hours or r.get("new_hours", 24)
    new_since = (now - dt.timedelta(hours=hours)).strftime(FMT)
    window = (now - dt.timedelta(days=cfg["digest"].get("open_item_days", 7))).strftime(FMT)
    html = build_report(store.threads_for_digest(window), store.count_only_counts(new_since),
                        new_since, now, my_name)
    out_dir = HERE / "reports"
    out_dir.mkdir(exist_ok=True)
    (out_dir / f"report_{now:%Y%m%d_%H%M}.html").write_text(html, encoding="utf-8")
    latest = out_dir / "latest.html"
    latest.write_text(html, encoding="utf-8")
    log.info("Report written: %s", latest)
    if open_it and hasattr(os, "startfile"):
        os.startfile(latest)  # opens in your default browser (local file only)
    return latest


# ---------------------------------------------------------------- LLM helpers
SAMPLE_THREAD = [
    dict(topic="Thermal vacuum test readiness", received="2026-11-30 08:10:00", sender_name="Test Lead",
         sender_addr="lead@example.com", folder="Inbox", to_me=1, cc_me=0, from_me=0, vip=0, importance=2,
         is_meeting=0, subject="Thermal vacuum test readiness",
         body="Hi, can you confirm by tomorrow noon that flight software build 4.2 is frozen for TVAC? "
              "We also need the VectorCAST coverage report attached to the readiness review. Thanks"),
]


def test_llm(cfg: dict, list_only: bool) -> int:
    from analyzer import build_thread_text, make_analyzer

    an = make_analyzer(cfg, "Your Name", "you@example.com")
    if list_only:
        for m in an.list_models():
            print(m)
        return 0
    text = build_thread_text(SAMPLE_THREAD, 3000, 8000)
    import json

    print(json.dumps(an.analyze(text), indent=2))
    return 0


# ---------------------------------------------------------------- main
def main() -> int:
    p = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    p.add_argument("--list-folders", action="store_true")
    p.add_argument("--analyze", action="store_true", help="collect new mail and analyze changed threads")
    p.add_argument("--digest", action="store_true", help="build and send the digest")
    p.add_argument("--dry-run", action="store_true", help="write the digest to digests/ but don't email it")
    p.add_argument("--report", action="store_true", help="build the HTML report and open it in your browser")
    p.add_argument("--hours", type=float, default=None,
                   help="for --report: what counts as 'new' (default report.new_hours in config)")
    p.add_argument("--no-open", action="store_true", help="for --report: write the file but don't open it")
    p.add_argument("--list-models", action="store_true", help="list models offered by the gateway")
    p.add_argument("--test-llm", action="store_true", help="analyze a made-up thread to check the LLM setup")
    args = p.parse_args()

    setup_logging()
    os.chdir(HERE)
    from safety import verify_code_safety

    verify_code_safety()  # refuses to run if any code path could send/delete/modify mail
    if args.list_models or args.test_llm:
        return test_llm(load_config(), list_only=args.list_models)

    from outlook_client import Outlook

    if args.list_folders:
        ol = Outlook()
        print(f"Signed in as {ol.my_name} <{ol.my_address}>\n")
        for path, count in ol.list_folders():
            print(f"{count:>7}  {path}")
        return 0
    if not (args.analyze or args.digest or args.report):
        p.print_help()
        return 1

    cfg = load_config()
    if args.analyze and "REPLACE" in str(cfg["llm"]):
        log.error("Fill in the REPLACE values under llm: in config.yaml first")
        return 1
    if args.digest and "REPLACE" in str(cfg.get("my_address", "")):
        log.error("Set my_address in config.yaml first")
        return 1

    with RunLock(HERE / ".run.lock"):
        now = dt.datetime.now().replace(microsecond=0)
        store = Store(str(HERE / "agent.db"))
        try:
            ol = Outlook() if (args.analyze or args.digest) else None
            if args.analyze:
                collect(ol, store, cfg, now)
                analyze(ol, store, cfg, now)
            if args.digest:
                digest(ol, store, cfg, now, args.dry_run)
            if args.report or (args.digest and (cfg.get("report") or {}).get("with_digest")):
                make_report(store, cfg, now, args.hours, open_it=args.report and not args.no_open,
                            my_name=ol.my_name if ol else "")
            keep = cfg.get("retention_days", 30)
            store.prune((now - dt.timedelta(days=keep)).strftime(FMT))
        except Exception:
            log.exception("Run failed")
            return 2
        finally:
            store.close()
    return 0


if __name__ == "__main__":
    sys.exit(main())
