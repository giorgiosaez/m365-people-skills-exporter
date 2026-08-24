import argparse
import csv
import json
import shutil
import subprocess
import sys
import time
from pathlib import Path
from urllib.parse import quote

import requests
from requests import Response
from requests.exceptions import RequestException


GRAPH_ROOT = "https://graph.microsoft.com"
USER_FIELDS = ["id", "displayName", "userPrincipalName", "mail", "userType"]
SKILL_FIELDS = [
    "id",
    "displayName",
    "proficiency",
    "categories",
    "createdDateTime",
    "lastModifiedDateTime",
]
DEFAULT_SCOPE = ["https://graph.microsoft.com/User.Read.All"]
TRANSIENT_STATUS_CODES = {429, 500, 502, 503, 504}
AUTH_METHODS = ["auto", "azure-cli", "device-code"]
SKILL_BATCH_SIZE = 20


class GraphRequestError(RuntimeError):
    def __init__(self, status_code: int, message: str) -> None:
        super().__init__(message)
        self.status_code = status_code


def format_graph_error(response: Response) -> str:
    try:
        payload = response.json()
    except ValueError:
        return f"Graph request failed: {response.status_code} {response.text}"

    error = payload.get("error") or {}
    code = error.get("code")
    message = error.get("message")

    if response.status_code == 401 and code == "InvalidAuthenticationToken":
        if message and (
            "InteractionRequired" in message or "TokenCreatedWithOutdatedPolicies" in message
        ):
            return (
                "Graph rejected the current delegated token because the session must be refreshed to satisfy "
                "current access policies. Re-run 'az login' and try again, or switch to --auth-method device-code. "
                f"Details: {message}"
            )

    return f"Graph request failed: {response.status_code} {response.text}"


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Export Microsoft 365 People Skills for all users discoverable in Microsoft Graph."
    )
    parser.add_argument(
        "--auth-method",
        choices=AUTH_METHODS,
        default="auto",
        help="Authentication method. 'auto' prefers Azure CLI and falls back to device-code if --client-id is supplied.",
    )
    parser.add_argument("--client-id", help="Entra app registration client ID for device-code delegated auth.")
    parser.add_argument(
        "--tenant-id",
        default="common",
        help="Tenant ID or tenant domain for device-code auth. Defaults to 'common'.",
    )
    parser.add_argument("--output-csv", required=True, help="Path to the CSV output file.")
    parser.add_argument("--output-json", help="Optional path to the JSON output file.")
    parser.add_argument("--user-filter", help="Optional OData filter for /users.")
    parser.add_argument(
        "--users-file",
        help="Optional text file containing one email address, user principal name, or user object ID per line.",
    )
    parser.add_argument(
        "--user-page-size",
        type=int,
        default=999,
        help="Page size for listing users. Graph supports up to 999.",
    )
    parser.add_argument(
        "--max-users",
        type=int,
        default=50,
        help="Hard limit on the total number of users to process. Use 0 for all users. Defaults to 50.",
    )
    parser.add_argument(
        "--include-guests",
        action="store_true",
        help="Include guest users when enumerating users.",
    )
    parser.add_argument(
        "--skip-empty-skill-users",
        action="store_true",
        help="Skip users that return no confirmed skills.",
    )
    parser.add_argument(
        "--max-retries",
        type=int,
        default=5,
        help="Maximum retries for transient Graph failures.",
    )
    args = parser.parse_args()

    if not 1 <= args.user_page_size <= 999:
        parser.error("--user-page-size must be between 1 and 999")

    if args.max_users < 0:
        parser.error("--max-users must be 0 or greater")

    if args.auth_method == "device-code" and not args.client_id:
        parser.error("--client-id is required when --auth-method device-code is used")

    if args.auth_method == "auto" and not args.client_id and shutil.which("az") is None:
        parser.error("Azure CLI was not found. Install Azure CLI or provide --client-id to use device-code auth")

    return args


def acquire_device_code_access_token(client_id: str, tenant_id: str) -> str:
    try:
        import msal
    except ImportError as exc:
        raise RuntimeError(
            "MSAL is required for device-code auth. Install dependencies from requirements.txt or use --auth-method azure-cli"
        ) from exc

    authority = f"https://login.microsoftonline.com/{tenant_id}"
    app = msal.PublicClientApplication(client_id=client_id, authority=authority)
    flow = app.initiate_device_flow(scopes=DEFAULT_SCOPE)

    if "user_code" not in flow:
        raise RuntimeError(f"Failed to create device code flow: {json.dumps(flow, indent=2)}")

    print(flow["message"])
    result = app.acquire_token_by_device_flow(flow)

    if "access_token" not in result:
        raise RuntimeError(f"Failed to obtain access token: {json.dumps(result, indent=2)}")

    return result["access_token"]


def acquire_azure_cli_access_token(tenant_id: str | None) -> str:
    az_executable = shutil.which("az")
    if az_executable is None:
        raise RuntimeError("Azure CLI was not found on PATH. Install Azure CLI or use --auth-method device-code")

    command = [
        az_executable,
        "account",
        "get-access-token",
        "--resource-type",
        "ms-graph",
        "--output",
        "json",
    ]

    if tenant_id and tenant_id != "common":
        command.extend(["--tenant", tenant_id])

    result = subprocess.run(command, capture_output=True, text=True, check=False)
    if result.returncode != 0:
        stderr = result.stderr.strip()
        raise RuntimeError(
            "Azure CLI could not provide a Microsoft Graph token. Run 'az login' first or use --auth-method device-code. "
            f"Details: {stderr}"
        )

    payload = json.loads(result.stdout)
    access_token = payload.get("accessToken")
    if not access_token:
        raise RuntimeError("Azure CLI returned no access token for Microsoft Graph")

    return access_token


def acquire_access_token(auth_method: str, client_id: str | None, tenant_id: str) -> str:
    if auth_method == "azure-cli":
        print("Acquiring delegated Microsoft Graph token from Azure CLI...")
        return acquire_azure_cli_access_token(tenant_id)

    if auth_method == "device-code":
        print("Acquiring delegated Microsoft Graph token with device-code auth...")
        if client_id is None:
            raise RuntimeError("--client-id is required when --auth-method device-code is used")
        return acquire_device_code_access_token(client_id, tenant_id)

    if shutil.which("az") is not None:
        print("Attempting Azure CLI auth first...")
        try:
            return acquire_azure_cli_access_token(tenant_id)
        except RuntimeError as exc:
            if client_id:
                print(f"Azure CLI auth unavailable: {exc}", file=sys.stderr)
                print("Falling back to device-code auth...")
                return acquire_device_code_access_token(client_id, tenant_id)
            raise

    if client_id:
        print("Azure CLI not found. Using device-code auth...")
        return acquire_device_code_access_token(client_id, tenant_id)

    raise RuntimeError("No usable authentication method was available")


class GraphClient:
    def __init__(self, access_token: str, max_retries: int) -> None:
        self.max_retries = max_retries
        self.session = requests.Session()
        self.session.headers.update(
            {
                "Authorization": f"Bearer {access_token}",
                "Accept": "application/json",
                "Content-Type": "application/json",
            }
        )

    def request(self, method: str, url: str, *, json_body=None, headers=None) -> dict:
        last_error: Response | None = None
        last_exception: Exception | None = None

        for attempt in range(1, self.max_retries + 1):
            try:
                response = self.session.request(
                    method=method,
                    url=url,
                    json=json_body,
                    headers=headers,
                    timeout=60,
                )
            except RequestException as exc:
                last_exception = exc
                if attempt == self.max_retries:
                    break

                delay_seconds = min(2 ** attempt, 30)
                print(
                    f"Transient request failure on attempt {attempt}/{self.max_retries}. "
                    f"Retrying in {delay_seconds} seconds... Error: {exc}",
                    file=sys.stderr,
                )
                time.sleep(delay_seconds)
                continue

            if response.status_code not in TRANSIENT_STATUS_CODES:
                if response.ok:
                    if response.content:
                        return response.json()
                    return {}

                raise GraphRequestError(response.status_code, format_graph_error(response))

            last_error = response
            if attempt == self.max_retries:
                break

            retry_after_header = response.headers.get("Retry-After")
            if retry_after_header and retry_after_header.isdigit():
                delay_seconds = max(int(retry_after_header), 2)
            else:
                delay_seconds = min(2 ** attempt, 30)

            print(
                f"Transient Graph failure on attempt {attempt}/{self.max_retries}. "
                f"Status={response.status_code}. Retrying in {delay_seconds} seconds...",
                file=sys.stderr,
            )
            time.sleep(delay_seconds)

        if last_error is None:
            if last_exception is not None:
                raise RuntimeError(f"Graph request failed after retries: {last_exception}") from last_exception
            raise RuntimeError("Graph request failed after retries without a response")

        raise RuntimeError(f"Graph request failed after retries: {last_error.status_code} {last_error.text}")


def build_users_url(user_page_size: int, user_filter: str | None) -> str:
    params = [
        f"$select={','.join(USER_FIELDS)}",
        f"$top={user_page_size}",
    ]
    if user_filter:
        safe_filter_chars = "()',$ ="
        params.append(f"$filter={quote(user_filter, safe=safe_filter_chars)}")
    return f"{GRAPH_ROOT}/v1.0/users?{'&'.join(params)}"


def enumerate_users(
    client: GraphClient,
    user_page_size: int,
    user_filter: str | None,
    include_guests: bool,
    max_users: int,
):
    users = []
    next_link = build_users_url(user_page_size, user_filter)

    while next_link:
        payload = client.request("GET", next_link)
        for user in payload.get("value", []):
            if not include_guests and user.get("userType") == "Guest":
                continue
            users.append(user)

            if max_users and len(users) >= max_users:
                return users

        next_link = payload.get("@odata.nextLink")

    return users


def load_user_identifiers(users_file: str) -> list[str]:
    path = Path(users_file)
    try:
        lines = path.read_text(encoding="utf-8-sig").splitlines()
    except OSError as exc:
        raise RuntimeError(f"Unable to read users file '{path}': {exc}") from exc

    identifiers = []
    seen = set()
    for line in lines:
        identifier = line.strip()
        if not identifier or identifier.startswith("#"):
            continue

        normalized_identifier = identifier.casefold()
        if normalized_identifier not in seen:
            identifiers.append(identifier)
            seen.add(normalized_identifier)

    if not identifiers:
        raise RuntimeError(f"Users file '{path}' does not contain any user principal names or object IDs")

    return identifiers


def resolve_users(client: GraphClient, user_identifiers: list[str]) -> list[dict]:
    users = []
    select_clause = ",".join(USER_FIELDS)

    for identifier in user_identifiers:
        encoded_identifier = quote(identifier, safe="")
        url = f"{GRAPH_ROOT}/v1.0/users/{encoded_identifier}?$select={select_clause}"
        try:
            users.append(client.request("GET", url))
            continue
        except GraphRequestError as exc:
            if exc.status_code != 404 or "@" not in identifier:
                print(f"Failed to resolve user '{identifier}': {exc}", file=sys.stderr)
                continue

        escaped_identifier = identifier.replace("'", "''")
        email_filter = (
            f"mail eq '{escaped_identifier}' or "
            f"otherMails/any(address:address eq '{escaped_identifier}') or "
            f"proxyAddresses/any(address:address eq 'SMTP:{escaped_identifier}') or "
            f"proxyAddresses/any(address:address eq 'smtp:{escaped_identifier}')"
        )
        encoded_filter = quote(email_filter, safe="")
        email_url = (
            f"{GRAPH_ROOT}/v1.0/users?$select={select_clause}"
            f"&$filter={encoded_filter}&$count=true&$top=2"
        )

        try:
            matches = client.request(
                "GET",
                email_url,
                headers={"ConsistencyLevel": "eventual"},
            ).get("value", [])
        except RuntimeError as exc:
            print(f"Failed to resolve email '{identifier}': {exc}", file=sys.stderr)
            continue

        if len(matches) == 1:
            users.append(matches[0])
        elif not matches:
            print(f"No user found for '{identifier}'", file=sys.stderr)
        else:
            print(f"Multiple users found for '{identifier}'; use a user object ID instead", file=sys.stderr)

    return users


def chunked(items, size: int):
    for index in range(0, len(items), size):
        yield items[index : index + size]


def empty_skill_row(user: dict) -> dict:
    return {
        "UserId": user.get("id"),
        "UserPrincipalName": user.get("userPrincipalName"),
        "DisplayName": user.get("displayName"),
        "Mail": user.get("mail"),
        "UserType": user.get("userType"),
        "SkillId": None,
        "SkillDisplayName": None,
        "Proficiency": None,
        "Categories": None,
        "CreatedDateTime": None,
        "LastModifiedDateTime": None,
    }


def skill_row(user: dict, skill: dict) -> dict:
    categories = skill.get("categories") or []
    return {
        "UserId": user.get("id"),
        "UserPrincipalName": user.get("userPrincipalName"),
        "DisplayName": user.get("displayName"),
        "Mail": user.get("mail"),
        "UserType": user.get("userType"),
        "SkillId": skill.get("id"),
        "SkillDisplayName": skill.get("displayName"),
        "Proficiency": skill.get("proficiency"),
        "Categories": "|".join(categories),
        "CreatedDateTime": skill.get("createdDateTime"),
        "LastModifiedDateTime": skill.get("lastModifiedDateTime"),
    }


def append_csv_rows(output_path: Path, rows: list[dict], write_header: bool) -> None:
    output_path.parent.mkdir(parents=True, exist_ok=True)
    fieldnames = [
        "UserId",
        "UserPrincipalName",
        "DisplayName",
        "Mail",
        "UserType",
        "SkillId",
        "SkillDisplayName",
        "Proficiency",
        "Categories",
        "CreatedDateTime",
        "LastModifiedDateTime",
    ]

    with output_path.open("a", encoding="utf-8", newline="") as handle:
        writer = csv.DictWriter(handle, fieldnames=fieldnames)
        if write_header:
            writer.writeheader()
        writer.writerows(rows)


def export_skill_rows(
    client: GraphClient,
    users: list[dict],
    skill_batch_size: int,
    skip_empty_skill_users: bool,
    output_csv_path: Path,
    json_output_rows: list[dict] | None,
):
    csv_header_written = False
    total_rows = 0
    users_with_skills = set()
    select_clause = ",".join(SKILL_FIELDS)

    for batch_index, batch in enumerate(chunked(users, skill_batch_size), start=1):
        requests_payload = []
        for request_id, user in enumerate(batch, start=1):
            requests_payload.append(
                {
                    "id": str(request_id),
                    "method": "GET",
                    "url": f"/users/{user['id']}/profile/skills?$select={select_clause}",
                }
            )

        batch_payload = {"requests": requests_payload}
        try:
            batch_response = client.request("POST", f"{GRAPH_ROOT}/beta/$batch", json_body=batch_payload)
        except RuntimeError as exc:
            print(f"Failed to process batch ending near user {batch_index * skill_batch_size}: {exc}", file=sys.stderr)
            continue

        batch_rows = []

        for response in batch_response.get("responses", []):
            user = batch[int(response["id"]) - 1]
            if response.get("status") != 200:
                print(
                    f"Failed to read skills for {user.get('userPrincipalName')}. "
                    f"Batch status: {response.get('status')}",
                    file=sys.stderr,
                )
                continue

            skills = (response.get("body") or {}).get("value", [])
            if not skills:
                if not skip_empty_skill_users:
                    batch_rows.append(empty_skill_row(user))
                continue

            print(
                f"Found {len(skills)} confirmed skills for "
                f"{user.get('displayName') or user.get('userPrincipalName')} "
                f"({user.get('userPrincipalName')})."
            )

            for skill in skills:
                batch_rows.append(skill_row(user, skill))
                users_with_skills.add(user.get("id"))

        if batch_rows:
            batch_rows.sort(key=lambda row: ((row["UserPrincipalName"] or ""), (row["SkillDisplayName"] or "")))
            append_csv_rows(output_csv_path, batch_rows, write_header=not csv_header_written)
            csv_header_written = True
            total_rows += len(batch_rows)
            if json_output_rows is not None:
                json_output_rows.extend(batch_rows)

        processed_count = min(batch_index * skill_batch_size, len(users))
        print(f"Processed skill batch ending at user {processed_count} of {len(users)}.")

    if not csv_header_written:
        append_csv_rows(output_csv_path, [], write_header=True)

    return total_rows, len(users_with_skills)


def write_json(output_path: Path, rows: list[dict]) -> None:
    output_path.parent.mkdir(parents=True, exist_ok=True)
    with output_path.open("w", encoding="utf-8") as handle:
        json.dump(rows, handle, indent=2)


def main() -> int:
    args = parse_args()
    token = acquire_access_token(args.auth_method, args.client_id, args.tenant_id)
    client = GraphClient(token, max_retries=args.max_retries)

    if args.users_file:
        user_identifiers = load_user_identifiers(args.users_file)
        print(f"Resolving {len(user_identifiers)} selected users from Microsoft Graph...")
        users = resolve_users(client, user_identifiers)
    else:
        print("Enumerating users from Microsoft Graph...")
        users = enumerate_users(
            client=client,
            user_page_size=args.user_page_size,
            user_filter=args.user_filter,
            include_guests=args.include_guests,
            max_users=args.max_users,
        )
    print(f"Discovered {len(users)} users to evaluate.")

    print("Reading People Skills from the beta profile endpoint...")
    output_csv = Path(args.output_csv)
    output_csv.parent.mkdir(parents=True, exist_ok=True)
    if output_csv.exists():
        output_csv.unlink()

    json_rows: list[dict] | None = [] if args.output_json else None
    total_rows, users_with_skills = export_skill_rows(
        client=client,
        users=users,
        skill_batch_size=SKILL_BATCH_SIZE,
        skip_empty_skill_users=args.skip_empty_skill_users,
        output_csv_path=output_csv,
        json_output_rows=json_rows,
    )
    print(f"Prepared {total_rows} export rows.")

    if args.output_json:
        write_json(Path(args.output_json), json_rows or [])

    print(f"Completed export for {users_with_skills} users with skills. CSV: {output_csv}")

    if args.output_json:
        print(f"JSON: {args.output_json}")

    return 0


if __name__ == "__main__":
    raise SystemExit(main())