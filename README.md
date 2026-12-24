<img src="assets/branding/fromaware-icon-master.png" width="82" height="82" align="left" alt="">

# FromAware

**Recipient suggestions for the mailbox you’re sending from.** FromAware is a Windows desktop app for classic Outlook. Keep all your inboxes open. When you change **From**, the suggestions in **To** follow that account.

[Download the Windows beta](https://github.com/abyssrift/FromAware/releases/tag/v0.1.0-beta.1) · [Report a problem](https://github.com/abyssrift/FromAware/issues)

<br clear="left">

![FromAware showing three suggestions for a sample mailbox](docs/suggestions.png)

*Sample results using fictional addresses. Inbox-only entries are labeled separately.*

## Try it

1. Open classic Outlook for Windows with your usual profile.
2. Download the **x64 MSI** and `SHA256SUMS.txt` from [Releases](https://github.com/abyssrift/FromAware/releases). This beta is unsigned. Compare the checksum before running the installer. Setup installs for your Windows user. **Start at sign-in** is optional and off by default.
3. Open FromAware from the Start menu. Choose **Scan my mailboxes** and check which accounts are ready.
4. Open a **new pop-out email**. If the From field is hidden, choose **Options → From**. Select an account, then type a few letters in **To**.
5. Check the sender heading and the full recipient address before clicking a suggestion.

For example, if you emailed `sam@studio.example.invalid` only from your work mailbox, typing `studio` should bring up that address there. An address can appear in both accounts when both have their own history with it.

## What gets searched

- **Sent recipients** come first. Older display names can match even after the name changes.
- **Inbox only** marks people who have emailed that account but have no matching Sent entry in the scanned history. Display names may be chosen by the sender. Always check the address.
- Search by part of a name, part of an address, or a domain such as `@studio.example.invalid`. Use the page controls for longer lists.

FromAware discovers accounts in the active profile without a fixed account count. Each scan considers up to 1,000 Sent items with up to 200 recipients each, plus 5,000 Inbox entries per account. It keeps up to 2,000 suggestions per account. New conversations appear after the next scan. Use **Refresh history** to update sooner.

## Before you rely on it

This unsigned beta requires **classic Outlook on x64 Windows** and .NET Framework 4.8. It uses the active Outlook profile and works with the first recipient of a new pop-out message. Inline replies, additional recipients, Cc, Bcc, new Outlook, web and Mac are outside this beta.

FromAware reads locally available Sent and Inbox history. Missing, unsynced or inaccessible messages can leave gaps. An account must have a usable sender identity and delivery store. A shared store, a duplicate sender, a delegated mailbox or an alias may not be independently identifiable. Check account status before composing.

Outlook's built-in suggestions can still appear. FromAware leaves that setting alone. To hide Outlook’s list, open **File → Options → Mail → Send messages** and clear the Auto-Complete checkbox. That setting also affects Cc and Bcc. You can turn it back on at any time. **Do not choose Empty Auto-Complete List.**

## Privacy

Suggestions are built on the computer. FromAware uses account identifiers, sender and recipient names, email addresses, and message dates. It does not import or edit Outlook Contacts, send messages, upload history, or write a recipient database. A suggestion is never proof of a sender’s identity.

Windows stores a yes/no setting for scan permission. To clear it and stop suggestions, right-click the tray icon and choose **Pause and forget permission**. Closing the main window hides it. Use **Exit** in the tray menu to quit.

Please [report issues](https://github.com/abyssrift/FromAware/issues) with your Windows and classic Outlook versions, account type and steps using fictional addresses. Keep real recipient names, mailbox exports and unredacted screenshots out of public reports.

## Remove it

Exit FromAware from the notification area, then uninstall **FromAware** from **Windows Settings → Apps → Installed apps**. If you manually disabled Outlook’s own suggestions, you can re-enable them in Outlook.

## Build from source

Use Windows PowerShell with the .NET Framework 4.8 compiler on x64 Windows. The offline checks use fictional addresses and an in-memory Outlook substitute. They do not need an Outlook profile.

```powershell
.\build\Build.ps1
.\build\Test.ps1
```

To create the same type of installer, extract the [WiX 3.14.1 binaries](https://github.com/wixtoolset/wix3/releases/tag/wix3141rtm) outside the repository. The SHA-256 of `wix314-binaries.zip` used for this release was `6ac824e1642d6f7277d0ed7ea09411a508f6116ba6fae0aa5f2c7daa2ff43d31`. Point `-WixBin` at the folder containing `candle.exe` and `light.exe`. The MSI and checksum go into `artifacts`.

```powershell
.\build\Package.ps1 -AppPath .\dist\FromAware.exe -WixBin C:\Tools\WiX
```

## License

[MIT](LICENSE). FromAware is an independent project. Microsoft and Outlook are trademarks of Microsoft Corporation.
