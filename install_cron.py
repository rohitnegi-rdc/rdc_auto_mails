#!/usr/bin/env python3
"""
Build (and optionally install) the crontab for all mail jobs from .env.

Each job's trigger time is <JOB>_SCHEDULE in .env, a standard 5-field cron expression
("minute hour day-of-month month day-of-week"). A job with no schedule is not installed.

    venv/bin/python install_cron.py            # dry run: show what would be installed
    venv/bin/python install_cron.py --apply    # write it into the current user's crontab
    venv/bin/python install_cron.py --remove   # take the jobs out of the crontab again

Only the block between the BEGIN/END markers is touched; the rest of the crontab is kept.
Changing a job's mode (<JOB>_MODE) needs no reinstall. Changing a schedule does.
"""
import re
import shlex
import subprocess
import sys
from pathlib import Path

import config

# job name (the <JOB> prefix used in .env) -> script, relative to the repo root
JOBS = {
    "wip":       "wip_mail/wip_mail_alert.py",
    "admixture": "admixture_mail/admix_report_KJ_final.py",
    "cement":    "cement_mail/cement_inventory_KJ_Mail.py",
    "credit":    "credit_limit_mail/final_credit_limit_mail.py",
    "interorg":  "interorg_mail/ERPMailAlert1.py",
    "ultrafine": "ultrafine_mail/UF_mail.py",
    "captive":   "captive_volume_mail/captive_volume_mail.py",
}

BEGIN = "# BEGIN cashflow-mail-jobs (managed by install_cron.py - do not edit by hand)"
END = "# END cashflow-mail-jobs"
CRON_FIELD = re.compile(r"^[0-9*/,\-A-Za-z]+$")


def schedule_for(job):
    expr = " ".join((config.env(f"{job.upper()}_SCHEDULE", "") or "").split())
    if not expr:
        return None
    fields = expr.split(" ")
    if len(fields) != 5 or not all(CRON_FIELD.match(f) for f in fields):
        sys.exit(f"{job.upper()}_SCHEDULE={expr!r} is not a 5-field cron expression "
                 f"(minute hour day-of-month month day-of-week)")
    return expr


def build_block(python):
    log_dir = config.ROOT / "logs"
    lines = [BEGIN,
             f"CRON_TZ={config.env('TIMEZONE', 'Asia/Kolkata')}",
             "PYTHONIOENCODING=utf-8"]
    print(f"{'job':<10} {'mode':<5} schedule")
    for job, script in JOBS.items():
        expr = schedule_for(job)
        print(f"{job:<10} {config.mode(job):<5} {expr or '(no schedule - not installed)'}")
        if not expr:
            continue
        # flock -n: skip a run if the previous one is still going
        lock = f"/tmp/cashflow_{job}.lock"
        cmd = (f"cd {shlex.quote(str(config.ROOT))} && flock -n {lock} "
               f"{shlex.quote(python)} {shlex.quote(script)} "
               f">> {shlex.quote(str(log_dir / (job + '.log')))} 2>&1")
        lines.append(f"{expr} {cmd}")
    lines.append(END)
    return lines


def current_crontab():
    res = subprocess.run(["crontab", "-l"], capture_output=True, text=True)
    return res.stdout if res.returncode == 0 else ""     # non-zero = no crontab yet


def strip_block(text):
    out, skipping = [], False
    for line in text.splitlines():
        if line.startswith("# BEGIN cashflow-mail-jobs"):
            skipping = True
        elif line.startswith("# END cashflow-mail-jobs"):
            skipping = False
        elif not skipping:
            out.append(line)
    while out and not out[-1].strip():
        out.pop()
    return out


def write_crontab(lines):
    text = "\n".join(lines) + "\n"
    res = subprocess.run(["crontab", "-"], input=text, text=True, capture_output=True)
    if res.returncode != 0:
        sys.exit(f"crontab rejected the new schedule (existing crontab left unchanged):\n{res.stderr}")


def main():
    args = set(sys.argv[1:])
    if args - {"--apply", "--remove"}:
        sys.exit(__doc__)

    if "--remove" in args:
        write_crontab(strip_block(current_crontab()))
        print("Removed the cashflow mail jobs from the crontab.")
        return

    block = build_block(sys.executable)
    print("\n" + "\n".join(block))
    if "--apply" not in args:
        print("\n(dry run - nothing installed; add --apply to install)")
        return
    (config.ROOT / "logs").mkdir(exist_ok=True)
    kept = strip_block(current_crontab())
    write_crontab(kept + ([""] if kept else []) + block)
    print("\nInstalled. Check with: crontab -l")


if __name__ == "__main__":
    main()
