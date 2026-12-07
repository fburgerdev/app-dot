# Connect Outlook to dot

Connect each Outlook.com or Microsoft 365 mailbox in **Settings → Connections**. Sign in again with **Connect another account** for each separate mailbox. An alias that already delivers to a connected mailbox uses that mailbox's connection. A work or school account may require approval from its Microsoft 365 administrator.

Open **Outlook** in Settings or **Outlook inbox** from quick select. Pick a mailbox to fetch its latest Inbox messages. Open a message to fetch its text, select **Load older mail** for earlier messages, or **Refresh** to check for new mail. Dot uses read-only mail access and displays message text without rendering HTML or loading remote images.

## Set up the Microsoft app

1. In [Microsoft Entra app registrations](https://entra.microsoft.com/), create an application. Select **Accounts in any organizational directory and personal Microsoft accounts**.
2. Under **Authentication**, add a **Web** redirect URI for the address where you use dot, followed by `/api/outlook/callback`. For example, use `http://localhost:4317/api/outlook/callback` if you open dot at `http://localhost:4317`. For a Pi, register the corresponding HTTPS URL if you sign in there directly. Use your actual port and hostname.
3. Under **API permissions**, add the Microsoft Graph **delegated** permissions `User.Read` and `Mail.Read`. Dot also requests `offline_access` at sign-in to renew the connection.
4. Create a client secret under **Certificates & secrets**. Copy its **Value** and the **Application (client) ID** into the app's local `config.json` under `outlook`.

   ```json
   {
     "outlook": {
       "clientId": "your application client ID",
       "clientSecret": "your client secret value"
     }
   }
   ```

5. Restart dot. Open **Settings → Connections → Connect Outlook**, then select a Microsoft account and approve access.

Set up the configuration and sign in on each computer that runs dot. The active computer handles API requests during a handover. Outlook tokens stay on the computer that completes sign-in.

This view covers the Inbox of each signed-in Microsoft mailbox. Shared or delegated mailboxes and accounts hosted outside Microsoft need their own integration.
