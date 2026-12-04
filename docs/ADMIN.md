# Running NOBS OSign: the admin's handbook

For whoever looks after NOBS OSign once it is set up ([SETUP.md](SETUP.md) is the first time). Each
part is short on purpose: what to do, where in the editor, and what to look at when it goes wrong.

## Every day: changing signatures

1. Change the signature in the editor. The draft is saved by itself; nothing reaches Outlook yet.
2. Look at it: the preview with *Sample values*, *All fields empty* (which lines go) and a real
   person (*User from Active Directory…*). **▦** next to *Signatures* shows all of them side by side.
3. **Publish…** lists what to look at first: images too large or without a text (alt), wider than
   600 pixels, `http://` links, unknown placeholders or building blocks, people who would get none.
4. Publish. Outlook uses it a minute or two later (the add-in reads `signatures.json` again with the
   next message).

Parts many signatures share (a disclaimer, a banner, the address) are **building blocks**
(*Building blocks* in the sidebar), put in as `{{name}}`: change them there, once.

A new address or phone number in all of them at once: **Replace in all signatures** (the ⇄ button
above the list, or Ctrl+H) shows where it is found, leaves fields and building blocks alone, and
is undone with one click. Phone numbers from AD written alike for everyone: *Fields* → the source
of the field → *Written as: phone number* (`079 123 45 67` → `+41 79 123 45 67`). Campaigns on a
timeline, with two for the same people at the same time marked: the calendar button above the list.

**Undo** for the whole draft: ↶ ↷ next to *Draft saved*, or Ctrl+Z / Ctrl+Y outside a text field
(in the signature editor, Ctrl+Z first undoes the typing there). Up to 100 steps in this tab: signatures,
fields, building blocks, options; it goes to where the change was. Publishing, photos and images are
not part of the draft (*History* brings back a published version).

Photos are named after a field (*Photos* → *Photos are named after*): changed there for all
signatures at once; photos uploaded already keep their names, so upload them again under the new ones.

## Releasing a change carefully

- **Try it on a few people first:** *Duplicate* the signature, give the copy *Who gets it → Specific
  groups* with a small AD group, make it their default and publish. When it is fine, change the
  original and remove the copy.
- **At a set time:** *Publish… → Later, at*: the draft as it is now goes out then, with its images
  as they are now. Changes made afterwards wait for the next publish. Cancel it in the same dialog.
- **Four eyes** (*Settings → Server → Four eyes*): one person asks for approval, another one
  publishes. A set time is not offered then.
- **Back to a version before:** *History* → *Load into the draft* → publish.

## Who may do what

| | Members of the sign-in group | … also in the publishing group | Local account `admin` |
|---|---|---|---|
| Edit signatures, fields, building blocks | ✓ | ✓ | ✓ |
| Publish, set time, write users, change photos | asks for approval | ✓ | ✓ |
| Approve someone else's publish | - | ✓ | ✓ |
| Server connections, add-in files, backups, audit log, four eyes | - | - | ✓ |

The **publishing group** is optional (*Settings → Server → Active Directory → Publishing
group*); empty, everyone in the sign-in group publishes.

**Giving someone the editor:** add them to the AD group under *Settings → Server → Active
Directory → Sign-in group* (nested groups count); they sign in with their Windows login. There is
no list of users in NOBS OSign itself: the AD groups decide.

**Taking it away:** membership is read when someone signs in.
- With a publishing group set, the server asks AD again, at most once a minute, before anything
  that publishes (and when the editor loads its info): taken out of the publishing group, someone
  no longer publishes; taken out of the sign-in group, or gone from AD, they are signed out.
  AD not reachable: as it was at sign-in.
- Without a publishing group, rights stay until the session ends: after two hours without using
  the editor, after 12 hours at most.
- At once, either way: *Settings → Server → Signed in now* → *Sign out* for that person.

**The campaign role** (optional, *Settings → Server → Active Directory → Campaign group*): its
members, when they are not in the sign-in group, sign in for the campaigns only. They see the
*Campaigns* page and nothing else, and the server enforces it:
- Their saves change the draft's campaigns and nothing else; what else they send is dropped.
- They upload images, and remove only images no signature or building block uses.
- *Publish* puts their campaigns on what is published (the signatures, fields and options as they
  went out last, with those images), never the editors' unpublished draft. History shows it as
  "<name> (campaigns)".
- With four eyes on they do not publish: an editor publishes the draft, their campaigns in it.
- Every other route of the API is refused to them (`tests/authz.test.js` checks each one).
Moved into the sign-in group, they are editors from their next request on (asked of AD at most
once a minute). For the people who make the banners: [CAMPAIGNS.md](CAMPAIGNS.md).

## Being told when something needs doing

*Settings → Server → Notifications*: a webhook (in Teams: the channel → *Workflows* → *Post to a
channel when a webhook request is received*; for an email, a Power Automate flow with such a
webhook). The server tells it, once a day at most while it lasts: an automatic backup that failed,
its sign-in to Microsoft 365 running out (from 14 days before), the daily AD export that failed, a
publish set for later that did not go out. Only outgoing, over HTTPS.

*Settings → Server → Signed in now* lists who is signed in, from where and since when; one session
is ended there (that person signs in again).

## Backups

*Settings → Server → Backup*:
- **Download a backup** now, locked with a passphrase (12 characters at least). Keep the file and
  the passphrase apart.
- **Automatically, every day:** a time, how many days to keep them, and a passphrase. The server
  keeps them in `backups/` of the data volume, or in `OSIGN_BACKUP_DIR` (another disk is better:
  set it in `.env`, outside the data volume). The newest always stays. *Download* fetches one.
- **Check it only:** the file and its passphrase: whether it opens, and what is in it (date,
  version, signatures, published versions). Nothing is changed; do it now and then with a backup
  from the automatic ones.
- **Bring a backup back:** the file and its passphrase. It replaces the draft, the settings, the
  connections and the history; the audit log and the automatic backups stay.

A backup holds the server's key, so a new server opens the passwords in it. Without the passphrase
nobody opens a backup, not even with the server.

## Updates

```bash
sudo ./scripts/update.sh
```

It takes the latest release; `sudo ./scripts/update.sh X.Y.Z` takes that one (to go back, say).

It checks the release's signature (attestation) before it installs. The editor says when a newer
version is out (status bar). When the add-in changed (the release notes say so): *Settings →
Outlook add-in → Create the add-in files* (and upload them); a new `manifest.xml` in the Microsoft
365 admin center only when the notes say so.

## When something is off

| What you see | Where to look |
|---|---|
| Someone gets no signature | *Users* → *Only without a signature* (with values from AD); *Who gets it* of the signature; the add-in's pane shows what the person is offered |
| A field is empty in Outlook | *Fields*: a Graph source (Entra ID) or an AD attribute; in AD mode, *Users* read and published |
| A photo is missing | *Photos*: named after the person's field (`mustera.jpg`); otherwise the placeholder photo |
| Publishing fails | *Settings → Server* (Status): SharePoint, the certificate, the connections; the audit log for the error |
| An old signature in Outlook | the add-in's pane (*OSign*) shows the version and when it was published; *Read my details again* |
| A signature for a group does not reach it | the group's name as in AD, and whether the add-in can read groups (`GroupMember.Read.All`) |

The **audit log** (*Settings → Server*, local `admin`) has every sign-in, publish, approval and
change of the connections, with who and from where. Filter it by kind and time, search it, and
download what is shown as **CSV**. *Users* (after *Read from AD*) downloads who gets which signature
the same way.

## Before a big change: try it in a test tenant

[TEST-TENANT.md](TEST-TENANT.md) is a list to go through once in a Microsoft 365 test tenant: the
parts the automatic tests stand in for (Graph, SharePoint, Outlook itself).
