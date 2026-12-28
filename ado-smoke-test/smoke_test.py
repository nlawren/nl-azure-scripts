"""Azure DevOps smoke test.

One run proves three things at once:
  * the self-hosted agent picks up and runs jobs (and reports its pool and version),
  * the Okta API token still works (user counts and password age),
  * SendGrid still delivers (an email with an Excel attachment to the JSM mailbox).

If any part fails, the script exits non-zero, the pipeline goes red, and no
"successful" email is sent, so a missing ticket is itself the alert.

Environment variables:
  OKTA_ORG_URL       e.g. https://yourorg.okta.com
  OKTA_API_TOKEN     secret, from the variable group
  SENDGRID_API_KEY   secret, from the variable group
  MAIL_FROM          verified SendGrid sender
  MAIL_TO            the JSM mailbox
  AGENT_POOL_NAME    the pool name the YAML asked for
  OUTPUT_DIR         where to write the .xlsx (defaults to the current folder)

Running locally:
  Copy .env.example to .env next to this script and fill it in. The script loads
  it only when it is NOT running in Azure DevOps (TF_BUILD unset), and real
  environment variables always win over .env. Either of these works:
    uv run smoke_test.py --dry-run
    uv run --env-file .env smoke_test.py --dry-run
  Leave out --dry-run only when MAIL_TO is your own address, or the run will open
  a JSM ticket.
"""

import argparse
import base64
import json
import os
import statistics
import sys
import time
from collections import Counter
from dataclasses import dataclass
from datetime import UTC, datetime
from pathlib import Path
from typing import Any

import requests
from dotenv import load_dotenv
from openpyxl import Workbook
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter

TIMEOUT = 30
PAGE_SIZE = 200
SENDGRID_URL = "https://api.sendgrid.com/v3/mail/send"
AGENT_RELEASES_URL = "https://api.github.com/repos/microsoft/azure-pipelines-agent/releases/latest"
XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
HTTP_TOO_MANY_REQUESTS = 429
HTTP_ACCEPTED = 202
DOTENV_PATH = Path(__file__).with_name(".env")

# (label, lowest age in days, highest age in days or None for open-ended)
AGE_BUCKETS: list[tuple[str, int, int | None]] = [
    ("0-90 days", 0, 90),
    ("91-180 days", 91, 180),
    ("181-365 days", 181, 365),
    ("Over 1 year", 366, None),
]


def load_local_env() -> None:
    """Load .env for local runs only; in a pipeline, settings come from the variable group.

    Azure DevOps sets TF_BUILD=True on every run. Skipping .env there means a .env
    committed by mistake can never quietly fill in a missing pipeline variable.
    """
    if os.environ.get("TF_BUILD"):
        if DOTENV_PATH.exists():
            # Shows as a yellow warning on the run summary.
            print(f"##vso[task.logissue type=warning]{DOTENV_PATH.name} found in repo; ignored")
        return
    if load_dotenv(DOTENV_PATH, override=False):
        print(f"Loaded local settings from {DOTENV_PATH}")


def required_env(name: str) -> str:
    """Return an env var, failing clearly if it is missing or an unresolved $(macro)."""
    value = os.environ.get(name, "").strip()
    if not value or value.startswith("$("):
        sys.exit(f"Missing required environment variable: {name}")
    return value


# --------------------------------------------------------------------------- Okta


def okta_session(token: str) -> requests.Session:
    """Build a session with Okta SSWS auth."""
    session = requests.Session()
    session.headers.update({"Authorization": f"SSWS {token}", "Accept": "application/json"})
    return session


def okta_get_all(session: requests.Session, url: str, params: dict[str, Any]) -> list[dict]:
    """Follow Okta's Link-header pagination, backing off on rate limits."""
    results: list[dict] = []
    next_url: str | None = url
    next_params: dict[str, Any] | None = params
    while next_url:
        response = session.get(next_url, params=next_params, timeout=TIMEOUT)
        if response.status_code == HTTP_TOO_MANY_REQUESTS:
            reset = float(response.headers.get("X-Rate-Limit-Reset", time.time() + 60))
            wait = max(reset - time.time(), 1)
            print(f"Okta rate limit hit, waiting {wait:.0f}s")
            time.sleep(wait)
            continue
        response.raise_for_status()
        results.extend(response.json())
        next_url = response.links.get("next", {}).get("url")
        next_params = None  # the next link already carries the cursor and limit
    return results


def fetch_users(org_url: str, token: str) -> list[dict]:
    """Return every Okta user, deprovisioned ones included."""
    session = okta_session(token)
    users_url = f"{org_url.rstrip('/')}/api/v1/users"
    # The plain list leaves out DEPROVISIONED users, so ask for those separately.
    current = okta_get_all(session, users_url, {"limit": PAGE_SIZE})
    deprovisioned = okta_get_all(
        session, users_url, {"search": 'status eq "DEPROVISIONED"', "limit": PAGE_SIZE}
    )
    return current + deprovisioned


def parse_okta_date(value: str | None) -> datetime | None:
    """Parse an Okta timestamp, or None if absent."""
    return datetime.fromisoformat(value) if value else None


@dataclass
class OktaSummary:
    """Counts and password ages worked out from the Okta user list."""

    total: int
    status_counts: Counter[str]
    active_rows: list[dict[str, Any]]
    ages: list[int]
    no_password: int

    @property
    def active(self) -> int:
        """Number of ACTIVE users."""
        return self.status_counts.get("ACTIVE", 0)

    def bucket_counts(self) -> list[tuple[str, int]]:
        """Count active users in each password-age bucket."""
        return [
            (label, sum(1 for a in self.ages if a >= low and (high is None or a <= high)))
            for label, low, high in AGE_BUCKETS
        ]


def summarise(users: list[dict], now: datetime) -> OktaSummary:
    """Work out status counts and password age for active users."""
    status_counts = Counter(u.get("status", "UNKNOWN") for u in users)
    rows: list[dict[str, Any]] = []
    ages: list[int] = []
    no_password = 0
    for user in users:
        if user.get("status") != "ACTIVE":
            continue
        profile = user.get("profile", {})
        changed = parse_okta_date(user.get("passwordChanged"))
        age = (now - changed).days if changed else None
        if age is None:
            no_password += 1  # e.g. federated or passwordless users
        else:
            ages.append(age)
        last_login = parse_okta_date(user.get("lastLogin"))
        rows.append(
            {
                "Login": profile.get("login", ""),
                "Name": f"{profile.get('firstName', '')} {profile.get('lastName', '')}".strip(),
                "Password changed": changed.date().isoformat() if changed else "Never / not set",
                "Days since change": age,
                "Last login": last_login.date().isoformat() if last_login else "Never",
            }
        )
    rows.sort(
        key=lambda r: -1 if r["Days since change"] is None else r["Days since change"], reverse=True
    )
    return OktaSummary(len(users), status_counts, rows, ages, no_password)


# -------------------------------------------------------------------------- Agent


def read_agent_config() -> dict[str, Any]:
    """Read the agent's own .agent file (pool it is registered in), if it can be found."""
    home = os.environ.get("AGENT_HOMEDIRECTORY")
    if not home:
        return {}
    try:
        return json.loads(Path(home, ".agent").read_text(encoding="utf-8-sig"))
    except OSError, json.JSONDecodeError:
        return {}


def latest_agent_release() -> str | None:
    """Return the newest agent version on GitHub, or None if it can't be reached."""
    try:
        response = requests.get(
            AGENT_RELEASES_URL, headers={"Accept": "application/vnd.github+json"}, timeout=10
        )
        response.raise_for_status()
        return str(response.json()["tag_name"]).lstrip("v")
    except requests.RequestException, KeyError, ValueError:
        return None


def agent_info() -> dict[str, str]:
    """Collect agent and run details from the predefined pipeline variables."""
    env = os.environ.get
    config = read_agent_config()
    collection = env("SYSTEM_COLLECTIONURI", "")
    project = env("SYSTEM_TEAMPROJECT", "")
    build_id = env("BUILD_BUILDID", "")
    run_url = f"{collection}{project}/_build/results?buildId={build_id}" if build_id else "local"
    return {
        "Agent pool (requested)": env("AGENT_POOL_NAME", "unknown"),
        "Agent pool (registered)": str(config.get("poolName", config.get("poolId", "unknown"))),
        "Agent name": env("AGENT_NAME", "local"),
        "Agent version": env("AGENT_VERSION", "n/a"),
        "Latest agent on GitHub": latest_agent_release() or "could not check",
        "Agent machine": env("AGENT_MACHINENAME", os.uname().nodename),
        "Agent OS": f"{env('AGENT_OS', sys.platform)} {env('AGENT_OSARCHITECTURE', '')}".strip(),
        "Python": sys.version.split()[0],
        "Pipeline": env("BUILD_DEFINITIONNAME", "local run"),
        "Run number": env("BUILD_BUILDNUMBER", "n/a"),
        "Run URL": run_url,
    }


# ---------------------------------------------------------------------- Workbook


def autosize(sheet: Any) -> None:  # noqa: ANN401 - openpyxl worksheet types are loose
    """Widen columns to fit their content."""
    for column in sheet.columns:
        width = max(len(str(cell.value or "")) for cell in column)
        sheet.column_dimensions[get_column_letter(column[0].column)].width = min(width + 2, 60)


def build_workbook(
    path: Path, summary: OktaSummary, agent: dict[str, str], now: datetime, *, detail: bool
) -> None:
    """Write the summary sheet, and the per-user sheet when asked for."""
    bold = Font(bold=True)
    wb = Workbook()
    ws = wb.active
    ws.title = "Summary"

    def section(title: str, rows: list[tuple[str, Any]]) -> None:
        ws.append([title])
        ws.cell(ws.max_row, 1).font = bold
        for row in rows:
            ws.append(list(row))
        ws.append([])

    section("Run", [("Generated (UTC)", now.strftime("%Y-%m-%d %H:%M")), *agent.items()])
    section(
        "Okta users",
        [("Total", summary.total), *sorted(summary.status_counts.items())],
    )
    median = statistics.median(summary.ages) if summary.ages else "n/a"
    section(
        "Password age (active users)",
        [
            ("Median days since change", median),
            ("Oldest (days)", max(summary.ages, default="n/a")),
            *summary.bucket_counts(),
            ("No password set", summary.no_password),
        ],
    )
    autosize(ws)

    if detail:
        users = wb.create_sheet("Active users")
        headers = list(summary.active_rows[0]) if summary.active_rows else ["Login"]
        users.append(headers)
        for cell in users[1]:
            cell.font = bold
        for row in summary.active_rows:
            users.append([row[h] for h in headers])
        users.freeze_panes = "A2"
        users.auto_filter.ref = users.dimensions
        autosize(users)

    wb.save(path)


# ------------------------------------------------------------------------- Email


def email_body(summary: OktaSummary, agent: dict[str, str]) -> str:
    """Write the plain-text message that becomes the JSM ticket description."""
    ages = summary.ages
    over_year = sum(1 for a in ages if a > 365)  # noqa: PLR2004
    median = f"{statistics.median(ages):.0f}" if ages else "n/a"
    return "\n".join(
        [
            "Azure DevOps pipeline successful.",
            "",
            f"Okta: {summary.total:,} users in total, {summary.active:,} active.",
            (
                f"Password age (active users): median {median} days, "
                f"oldest {max(ages, default=0):,} days, {over_year:,} over a year, "
                f"{summary.no_password:,} with no password set (e.g. federated)."
            ),
            "",
            (
                f"Agent: {agent['Agent name']} v{agent['Agent version']} "
                f"(latest on GitHub: {agent['Latest agent on GitHub']})"
            ),
            (
                f"Pool: {agent['Agent pool (requested)']} "
                f"(registered: {agent['Agent pool (registered)']})"
            ),
            f"Machine: {agent['Agent machine']}, {agent['Agent OS']}, Python {agent['Python']}",
            f"Run: {agent['Run number']} - {agent['Run URL']}",
            "",
            "This confirms the self-hosted agent, the Okta API token and SendGrid all work.",
        ]
    )


def send_email(  # noqa: PLR0913
    *, api_key: str, sender: str, recipient: str, subject: str, body: str, attachment: Path
) -> None:
    """Send the email with the workbook attached; SendGrid returns 202 when it accepts it."""
    payload = {
        "personalizations": [{"to": [{"email": recipient}]}],
        "from": {"email": sender},
        "subject": subject,
        "content": [{"type": "text/plain", "value": body}],
        "attachments": [
            {
                "content": base64.b64encode(attachment.read_bytes()).decode(),
                "filename": attachment.name,
                "type": XLSX_MIME,
                "disposition": "attachment",
            }
        ],
    }
    response = requests.post(
        SENDGRID_URL,
        json=payload,
        headers={"Authorization": f"Bearer {api_key}"},
        timeout=TIMEOUT,
    )
    if response.status_code != HTTP_ACCEPTED:
        sys.exit(f"SendGrid returned {response.status_code}: {response.text}")


# -------------------------------------------------------------------------- Main


def main() -> None:
    """Run the smoke test."""
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("--dry-run", action="store_true", help="write the file, skip the email")
    parser.add_argument(
        "--detail", action="store_true", help="add a per-user sheet (logins and password dates)"
    )
    args = parser.parse_args()
    load_local_env()

    now = datetime.now(UTC)
    org_url = required_env("OKTA_ORG_URL")
    token = required_env("OKTA_API_TOKEN")

    print("Querying Okta...")
    summary = summarise(fetch_users(org_url, token), now)
    print(f"Okta: {summary.total} total, {summary.active} active")

    agent = agent_info()
    for key, value in agent.items():
        print(f"{key}: {value}")

    out_dir = Path(os.environ.get("OUTPUT_DIR", "."))
    out_dir.mkdir(parents=True, exist_ok=True)
    workbook = out_dir / f"ado-smoke-test-{now:%Y%m%d-%H%M}.xlsx"
    build_workbook(workbook, summary, agent, now, detail=args.detail)
    print(f"Wrote {workbook}")

    body = email_body(summary, agent)
    if args.dry_run:
        print("Dry run, email not sent:\n")
        print(body)
        return

    subject = (
        f"ADO smoke test OK - {summary.active:,} active Okta users - "
        f"agent {agent['Agent name']} v{agent['Agent version']}"
    )
    send_email(
        api_key=required_env("SENDGRID_API_KEY"),
        sender=required_env("MAIL_FROM"),
        recipient=required_env("MAIL_TO"),
        subject=subject,
        body=body,
        attachment=workbook,
    )
    print(f"Email sent to {os.environ['MAIL_TO']}")


if __name__ == "__main__":
    main()
