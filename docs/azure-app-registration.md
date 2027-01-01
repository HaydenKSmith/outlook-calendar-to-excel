# Azure app registration

The Graph route needs an app registration in Microsoft Entra ID (Azure AD). No client secret belongs in source control.

## 1. Register the application

1. Open [Microsoft Entra admin center](https://entra.microsoft.com/) and go to **Identity > Applications > App registrations**.
2. Choose **New registration**.
3. Name the app something like `Outlook calendar to Excel`.
4. Supported account types: **Accounts in this organizational directory only**.
5. Leave the redirect URI blank for device-code flow.
6. Register, then copy **Application (client) ID** and **Directory (tenant) ID** into `.env`.

## 2. Allow public client flows (device-code)

1. Open the app registration, then **Authentication**.
2. Under **Advanced settings**, set **Allow public client flows** to **Yes**.
3. Save.

Device-code flow prints a URL and a short code. Sign in as a user who can open the shared calendar.

## 3. API permissions

Add Microsoft Graph **delegated** permissions:

| Permission | Why |
| --- | --- |
| `Calendars.Read` | Read the signed-in user's calendars, including a shared calendar that appears in that mailbox. |
| `Calendars.Read.Shared` | Read calendars that other people have shared with the signed-in user. |

Grant admin consent if your tenant requires it. These permissions are read-only.

### App-only alternative

For an unattended refresh, set `GRAPH_AUTH_MODE=client_credentials`, create a client secret, and add the Microsoft Graph **application** permission `Calendars.Read`. Application permissions can read any mailbox the tenant allows, so restrict the app with an Exchange application access policy that limits it to the shared mailbox. Store the secret only in `.env` or a secret store.

## 4. Share the calendar

The calendar owner shares the calendar with the account that will sign in (device-code) or confirms the shared mailbox address used as `CALENDAR_OWNER` (client credentials). In Outlook, the recipient must accept the share or add the calendar before Graph can see it.

Set:

```
CALENDAR_OWNER=planner@example.com
CALENDAR_NAME=Production Schedule
```

Leave `CALENDAR_NAME` blank to read the mailbox default calendar.

## 5. Configure the tool

Copy `.env.example` to `.env` and fill in the tenant ID, client ID, calendar owner, and calendar name. Then:

```
python -m outlook_schedule refresh --source graph --from 2027-01-01 --to 2027-01-31
```
