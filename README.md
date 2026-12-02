# swamp-outlook-mail

Lets an AI agent read a personal Outlook.com / Hotmail mailbox without reading
the whole mailbox into its context. A [swamp](https://swamp-club.com) behavior
fetches the mail through Microsoft Graph and stores it as data. The agent then
asks for only the fields it needs.

Microsoft turned off password sign-in for Outlook.com IMAP in September 2024
([announcement](https://support.microsoft.com/en-us/office/modern-authentication-methods-now-needed-to-continue-syncing-outlook-email-in-non-microsoft-email-apps-c5d65390-9676-4763-b41f-d7986499a90d)),
so this uses OAuth instead.

It is read-only: the app only asks for the `Mail.Read` permission.

## Methods

| Method         | What it does                                                           |
| -------------- | ---------------------------------------------------------------------- |
| `signIn`       | Device code sign-in. Stores the refresh token in the swamp vault.      |
| `listMessages` | Newest inbox headers: sender, subject, date, read flag, short preview. |
| `getMessage`   | One message, with its body as plain text.                              |

Microsoft gives a new refresh token on every use, and each one lasts 90 days.
Every run stores the newest one, so you only sign in again after 90 days without
a run.

## Setup

1. Create a [free Azure account](https://azure.microsoft.com/free) with your
   Hotmail address. Microsoft only lets you register an app inside a directory
   (a Microsoft Entra tenant), and a personal account has none until you sign up
   ([docs](https://learn.microsoft.com/en-us/entra/identity-platform/quickstart-create-new-tenant)).
   The sign-up may ask for a card to check who you are.
2. Register an app in the [Azure portal](https://portal.azure.com) under **App
   registrations → New registration**:
   - Supported account types: **Personal accounts only**
   - No redirect URI
   - Under **Authentication → Advanced settings**, set **Allow public client
     flows** to **Yes**
   - Under **API permissions**, add Microsoft Graph → Delegated → `Mail.Read`
3. Add this extension to a swamp repo and create an instance with the app's
   client ID:

   ```bash
   swamp extension source add <path-to-this-repo>
   swamp behavior create @steff/outlook-mail hotmail --global-arg clientId=<client-id>
   ```

4. Sign in once. The run prints a URL and a code to enter there:

   ```bash
   swamp behavior run @steff/outlook-mail signIn hotmail
   ```

## Usage

```bash
swamp behavior run @steff/outlook-mail listMessages hotmail --input unreadOnly=true
swamp data query 'behavior("hotmail") && name == "inbox"' --select content

swamp behavior run @steff/outlook-mail getMessage hotmail --input id=<message-id>
swamp data query 'behavior("hotmail") && name == "message"' --select content
```

Subjects and bodies are written by whoever sent the mail. Treat them as
untrusted text, especially when an agent reads them.

## Tests

```bash
~/.swamp/deno/deno test --node-modules-dir=none -A extensions/behaviors/
```
