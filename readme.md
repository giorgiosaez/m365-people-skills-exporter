# Microsoft 365 People Skills Export

Exports confirmed Microsoft 365 People Skills to CSV and JSON.

## Quick start for Windows

1. Install [Python 3](https://www.python.org/downloads/) and [Azure CLI](https://aka.ms/installazurecliwindows).
2. Optionally copy `users.sample.txt` to `users.txt` and add the users you want to export.
3. Double-click `run-export.cmd`.
4. Sign in with your Microsoft 365 work account if prompted.
5. Open `people-skills.csv` when the export completes.

The first run creates a private Python environment and installs the required components. Later runs reuse that setup.

Each run replaces `people-skills.csv` and `people-skills.json` with the latest results.

Your account needs delegated Microsoft Graph `User.Read.All` permission. If your organization requires administrator consent, ask your Microsoft 365 administrator to approve it.

When `users.txt` exists, double-clicking the launcher exports only users in that file. Otherwise, it exports all member users. Guest users and users without confirmed skills are omitted.

## Export selected users

Copy [users.sample.txt](users.sample.txt) to `users.txt`, then replace the fictional addresses with one email address, user principal name, or user object ID per line:

```text
alex@contoso.com
jamie@contoso.com
```

Then run:

```powershell
.\run-export.cmd --users-file .\users.txt
```

Blank lines, duplicate users, and lines beginning with `#` are ignored. When `--users-file` is supplied, only users from that file are queried; the default member filter and `--max-users` limit do not apply.

See [people-skills.sample.csv](people-skills.sample.csv) and [people-skills.sample.json](people-skills.sample.json) for examples of the exported formats. All sample names, addresses, and IDs are fictional.

## How it works

For People Skills export, the workable pattern is:

1. Enumerate users from Microsoft Graph with paging.
2. For each user, call the beta profile skills endpoint.
3. Keep only users that return confirmed skills.
4. Export the result to CSV or JSON.

## Important constraints

- Skills export uses the Microsoft Graph beta profile API: `GET /beta/users/{id}/profile/skills`.
- The skills endpoint is delegated only. Application permissions are not supported for this API.
- Listing users supports paging. Default page size is 100 and max page size is 999.
- If an individual skills request fails, the launcher reports that user and continues. Failed users are not included in the output.
- A direct Graph flag for "opted into People Skills" is not documented here. In practice, export jobs should either:
  - scope the user set with a filter you control, or
  - enumerate candidate users and keep only those with returned skills.

## Advanced usage

See [scripts/export_m365_people_skills.py](scripts/export_m365_people_skills.py).

Install dependencies:

```powershell
python -m pip install -r .\requirements.txt
```

Example usage:

```powershell
python .\scripts\export_m365_people_skills.py --auth-method azure-cli --output-csv .\people-skills.csv --output-json .\people-skills.json --max-users 50 --user-page-size 999 --skip-empty-skill-users
```

Use device-code auth when you do have an app registration:

```powershell
python .\scripts\export_m365_people_skills.py --auth-method device-code --client-id <app-client-id> --tenant-id <tenant-id-or-common> --output-csv .\people-skills.csv
```

Filter to only member users:

```powershell
python .\scripts\export_m365_people_skills.py --auth-method azure-cli --output-csv .\people-skills.csv --max-users 50 --user-filter "userType eq 'Member'"
```

Process all matching users:

```powershell
python .\scripts\export_m365_people_skills.py --auth-method azure-cli --output-csv .\people-skills.csv --max-users 0 --skip-empty-skill-users
```

## How this scales

- The script pages through all users by following the Graph response `@odata.nextLink`.
- The script caps the total processed users with `--max-users`, which defaults to 50. Set it to `0` to process all matching users.
- It requests only the user fields needed for export discovery.
- It retries transient Graph failures. Individual failed skill lookups are reported and skipped.

## Endpoint references

- Users list: `GET https://graph.microsoft.com/v1.0/users?$select=id,displayName,userPrincipalName,mail,userType&$top=999`
- Skills list: `GET https://graph.microsoft.com/beta/users/{id}/profile/skills?$select=id,displayName,proficiency,categories,createdDateTime,lastModifiedDateTime`

## Notes

- Only confirmed skills can be exported. AI-generated skills cannot be exported.
- Because this is a beta endpoint, production use should be validated regularly against Graph schema changes.
- The Python script supports Azure CLI auth with `az login`, which avoids the need for an app ID.
- The Python script also supports delegated device-code auth when you do want to use your own Entra app registration.
