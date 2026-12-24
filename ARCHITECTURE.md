# How FromAware selects recipients

The Windows installer deploys one x64 .NET Framework executable and the MIT license for the current user. The tray application and compose helper run the same executable with different arguments.

## Mailbox boundaries

After the user chooses **Scan my mailboxes**, a worker attaches to the running classic Outlook instance. It enumerates the active profile's accounts and their [delivery stores](https://learn.microsoft.com/en-us/office/vba/api/outlook.account.deliverystore). A sender address and store identifier together define the mailbox. Missing identities, a shared store, or a repeated sender address prevent independent selection.

Each account uses its own [default folders](https://learn.microsoft.com/en-us/office/vba/api/outlook.store.getdefaultfolder). If an IMAP store has no default Sent folder, the reader can inspect the Sent child of its Inbox. The fallback requires up to 25 sampled items to match the account and checks individual sender identities again. Other nonstandard folder layouts may yield only Inbox results.

Sent and Inbox data are kept in memory. The scan is bounded per mailbox and excludes the profile's own addresses. Display names from earlier messages can match a search. An Inbox-only address has a separate label because the sender may control its displayed name.

## Composing

The monitor checks the foreground Outlook window for the From and To controls. For a recognized sender, it feeds the matching history to a helper on standard input. The command line contains a window handle and opaque account key. Each record must use the expected key and the same sender, followed by a matching end marker.

The helper uses Windows UI Automation and a non-activating popup. A mouse click is accepted only after checking the active window, sender, original query and candidate again. The only intended write to Outlook is the selected address in the To control. The app has no send operation.

## Local state and limits

Setup creates a per-user Start menu shortcut. The optional sign-in shortcut passes `--background`. Scan consent uses a single user registry value under `Software\FromAware`. The application does not persist recipient history. It does not change Outlook's autocomplete settings.

The compose integration depends on classic Outlook's accessibility controls. Changes to their identifiers, behavior or availability can stop suggestions. Release tests exercise simulated mailboxes, the message stream and rendered controls. A real Outlook session is needed to verify end-to-end behavior on a specific Office version.
