CLARITY STYLE: Outlook add-in (demo)

What it does: adds a "Company style" button when you write an email.
No AI is connected. It rewrites one built-in sample in full; on your own drafts
it only tidies a simple greeting and sign-off.

It has been tested in a browser with a stand-in for Outlook, not in real Outlook.
Use new test emails only.

SET UP (for your IT person or developer)
1. Put all the files in this folder on a web host with an https address.
2. In manifest.xml, replace every "https://YOUR-HOST" with that address
   (include the folder path, without a trailing slash).
3. Signed in to your Microsoft 365 work account, open https://aka.ms/olksideload
4. Choose My add-ins > Custom add-ins > Add a custom add-in > Add from file,
   and pick manifest.xml. If the option is missing, your Microsoft 365 admin
   has turned it off.
5. Start a new email and open Clarity > Company style (it may be under
   the Apps button).

TRY IT
Click "Insert sample draft", then "Match company style".
