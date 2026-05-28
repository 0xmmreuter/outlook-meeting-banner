# Microsoft Entra Setup And Interactive Login

This app is a public desktop client. It uses MSAL Node, opens your normal browser for sign-in, listens for the Microsoft redirect on `http://localhost`, and then stores tokens in the local OS secret store. Do not create a client secret for this project.

> **No admin access? Use the ICS fallback instead.** If your organization blocks Entra app consent and admins won't approve `Calendars.ReadBasic`, you can skip Entra entirely and point the app at a published Outlook calendar feed. See [Alternative: published ICS feed](#alternative-published-ics-feed) below. The trade-off is that the feed refreshes only every ~3 hours.

## 1. Create The App Registration

1. Open the Microsoft Entra admin center: <https://entra.microsoft.com>.
2. Sign in with the work or school account whose calendar you want to use.
3. If you can access more than one tenant, switch to the tenant that owns your Microsoft 365 calendar.
4. Go to **Entra ID** > **App registrations**.
5. Select **New registration**.
6. Set **Name** to `Outlook Meeting Banner Local`.
7. Set **Supported account types** to **Accounts in this organizational directory only**.
8. Leave **Redirect URI** blank if the create form does not offer **Mobile and desktop applications**.
9. Select **Register**.

## 2. Copy The IDs

1. On the app registration **Overview** page, copy **Application (client) ID**.
2. Copy **Directory (tenant) ID**.
3. In the project, create your local env file:

```bash
cd path/to/outlook-meeting-banner
cp .env.example .env
```

4. Edit `.env`:

```bash
MS_CLIENT_ID=paste-application-client-id-here
MS_TENANT_ID=paste-directory-tenant-id-here
MS_AUTHORITY_HOST=https://login.microsoftonline.com
```

## 3. Add The Redirect URI

1. In the app registration, go to **Manage** > **Authentication**.
2. Under **Platform configurations**, select **Add a platform**.
3. Select **Mobile and desktop applications**.
4. Add this redirect URI exactly:

```text
http://localhost
```

5. Select **Configure**.
6. Under **Advanced settings**, set **Allow public client flows** to **Yes**.
7. Select **Save**.

Register `http://localhost` exactly, with no trailing slash and no custom `msal...://auth` scheme. MSAL Node opens a loopback server on a random port at sign-in time and uses `http://localhost:<port>` as the actual redirect; Entra treats any port on `http://localhost` as a match for this registration, so you do not need to register a specific port.

## 4. Add Microsoft Graph Permissions

1. In the app registration, go to **Manage** > **API permissions**.
2. Select **Add a permission**.
3. Select **Microsoft Graph**.
4. Select **Delegated permissions**.
5. Add these permissions:
   - `User.Read`
   - `Calendars.ReadBasic`
6. Confirm that both permissions appear under **Configured permissions**.
7. If you are an admin and your tenant requires admin approval, select **Grant admin consent**.

If you are not an admin, skip admin consent and try the login flow first. Some tenants allow users to consent to these delegated permissions; others block user consent and require an administrator.

## 5. Run The App

1. Install dependencies if you have not already:

```bash
bun install
```

2. Start the desktop app:

```bash
bun run dev
```

3. The settings window should open.
4. If it says **Setup required**, recheck `.env`, save it, and restart `bun run dev`.
5. Select **Sign in**.
6. Your browser opens to Microsoft sign-in.
7. Sign in with the work or school account in the same tenant as `MS_TENANT_ID`.
8. Review the consent prompt. It should ask for basic profile/calendar access, not mail or full calendar write access.
9. After success, the browser should show a small success page saying you can close the tab.
10. Return to the app. It should show **Online** and **Monitoring calendar**.

## 6. Test The Banner

1. Select **Preview banner** in the settings window to verify the overlay works.
2. Create a test Outlook calendar event:
   - Starts 2-3 minutes from now.
   - Availability is **Busy** or **Tentative**.
   - Not all-day.
   - Not cancelled.
3. Keep the app running.
4. Within the final minute before the meeting starts, the banner should fly across the top of the primary monitor once.

The app polls every 30 seconds and looks 10 minutes ahead, so the banner can appear a few seconds after the meeting enters the one-minute window.

## Troubleshooting

- **Setup required**: `.env` is missing `MS_CLIENT_ID` or `MS_TENANT_ID`, or the app was not restarted after editing `.env`.
- **AADSTS50011 / redirect URI mismatch**: add `http://localhost` under **Authentication** > **Mobile and desktop applications**. Check there is no trailing slash.
- **redirect_uri_not_supported**: MSAL Node v3 picks the redirect URI itself for the loopback flow. The app code must not pass `redirectUri` to `acquireTokenInteractive` or `acquireTokenSilent`. The Entra registration still needs `http://localhost` configured.
- **Need admin approval**: your organization blocks user consent. Ask an Entra admin to approve delegated `User.Read` and `Calendars.ReadBasic` for this app registration.
- **Wrong account or tenant**: use the **Directory (tenant) ID** from the tenant that owns your Microsoft 365 mailbox/calendar.
- **Sign-in works but calendar check fails**: confirm `Calendars.ReadBasic` is configured as a Microsoft Graph delegated permission.
- **Token cache or keyring error on Linux**: make sure your desktop session has a working Secret Service provider, such as GNOME Keyring or KWallet.

## Alternative: published ICS feed

Use this path when you cannot get admin consent for the Entra app registration. It requires no app registration, no MSAL, and no admin involvement. The trade-off is refresh lag: Microsoft only regenerates the published feed roughly every three hours, so meetings created or moved less than ~3 hours before they start may not appear in time for the banner.

### When this works

- Your tenant has calendar publishing enabled (the default unless your admin has set `OwaMailboxPolicy -PublishingEnabled $false`).
- You only need to read **your own** calendar.
- You can tolerate the feed being up to ~3 hours stale.

### Steps

1. Open Outlook on the Web: <https://outlook.office.com/calendar>.
2. Go to **Settings** (gear icon, top right) > **Calendar** > **Shared calendars**.
3. Under **Publish a calendar**, select your default **Calendar** and **Can view all details**, then click **Publish**.
4. Copy the **ICS** link (looks like `https://outlook.office365.com/owa/calendar/<long-token>/calendar.ics`).
5. In the project, create your local env file if you have not already:

    ```bash
    cd path/to/outlook-meeting-banner
    cp .env.example .env
    ```

6. Edit `.env`:

    ```bash
    MS_CALENDAR_ICS_URL=https://outlook.office365.com/owa/calendar/<token>/calendar.ics
    ```

7. Leave `MS_CLIENT_ID` and `MS_TENANT_ID` blank (or comment them out). When `MS_CALENDAR_ICS_URL` is set the app uses the ICS feed and ignores the Graph variables.
8. Restart `bun run dev`. The settings window should immediately show **Online**, the calendar name as the source, and skip the sign-in flow.

### Security notes

- The URL is a bearer credential: anyone who has it can read every event on the published calendar until you unpublish or rotate it.
- Never commit it. It belongs in `.env` (already in `.gitignore`).
- Rotate by unpublishing and republishing in OWA; the old URL stops working.
- Unpublish entirely if your laptop goes missing.

### Troubleshooting

- **No "Publish a calendar" section in OWA settings**: your admin has disabled publishing. Fall back to requesting admin consent for the Entra app registration.
- **Banner not firing for a just-created meeting**: the published feed is regenerated every ~3 hours. Wait, or use the Graph path for real-time data.
- **App shows "ICS feed request failed"**: confirm the URL is correct, still active in OWA, and reachable from your network.

## Microsoft References

- Electron + MSAL Node tutorial: <https://learn.microsoft.com/en-us/entra/identity-platform/tutorial-v2-nodejs-desktop>
- Desktop app registration and public client settings: <https://learn.microsoft.com/en-us/entra/identity-platform/scenario-desktop-app-configuration>
- Register an app in Microsoft Entra ID: <https://learn.microsoft.com/en-us/entra/identity-platform/quickstart-register-app>
- Microsoft Graph permissions reference: <https://learn.microsoft.com/en-us/graph/permissions-reference>
- Publish a calendar from Outlook on the Web: <https://support.microsoft.com/en-us/office/share-your-calendar-in-outlook-on-the-web-7ecef8ae-139c-40d9-bae2-a23977ee58d5>
