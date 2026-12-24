# Changelog

What changed, in plain words, for whoever runs NOBS OSign. Update with
`sudo ./scripts/update.sh` (the latest release; with a version, that one). When a version says **add-in changed**, make the add-in files
again afterwards (status bar or Settings → Outlook add-in); a new `manifest.xml` is only needed
when it says so. The release notes on GitHub say the same for each version.

## 0.9.119 (add-in changed)
- **One look throughout:** the Outlook pane now uses the editor's blue, greys and corners (it had
  its own lighter blue and rounder corners); its second buttons are plain like the editor's, and
  its notes have the same tinted look with a bar on the left. No new `manifest.xml` is needed.
- **Editor:** one size scale for text (11, 12, 13, 14, 16, 20 px instead of 15 sizes with half pixels),
  one style for every field label (in the Backup and Replace windows, on Campaigns, Photos, the
  Add-in page and the sign-in), the wizard's section headings as those on the cards, and all
  corners on the three standard radii. The red "delete" button now follows dark mode.

## 0.9.118 (add-in changed, new manifest.xml when the phone option is on)
- **Outlook for iOS and Android:** the manifest's phone part is now exactly as in Microsoft's
  example (the launch event alone). If you use the phone option: make the add-in files again,
  upload the new `manifest.xml` (*Integrated apps* → OSign → *Update add-in*) and accept the
  update. The help (?) beside the option and the setup guide now say Microsoft's two conditions:
  only in Microsoft's Outlook app, and only when the add-in is deployed by an admin.
- Without the phone option nothing changes for Outlook.

## 0.9.117
- **Fixed alignment** (all views and windows checked): in *Settings*, the check box «Also in
  Outlook for iOS and Android» sat above the middle of its line; in the setup assistant, the round
  buttons sat a little above their titles; on a phone, the «?» of *Where the users' values come
  from* stood apart at the right of the wrapped title. Now each is on its line.
- The add-in's files stay as they were.

## 0.9.116 (add-in changed)
- **Add-in, for the user:** each card says where it goes («In your new mail», «In your replies»),
  and a new choice shows on its card at once. A signature that leaves out a line because a field is
  empty says so («Empty for you, so not in the signature: Mobile»).
- **Wrong details reported in one click:** under *Add-in → Behaviour* an address for IT (e.g. the
  service desk). The pane then offers «Details wrong? Write to IT»: a new mail with the person's
  details as their signature has them. Without an address, no link.
- **Several signatures at once:** with more than one selected, *Who gets them…* adds groups,
  departments or domains to each, or sets them all to the entire organization or to nobody (Undo
  in the message).
- **Users: an overview** above the table: how many get a signature by OSign, by signature and by
  group (good for a pilot group). Someone with several defaults gets a «+1» with which one wins
  and why; where two are just as specific and the order in the list decides, it is marked, and the
  publish check names the pairs.
- **Add-in changed**: make the add-in files again.

## 0.9.115
- **Fixed:** with several signatures selected, the check mark pushed the name onto a line of its
  own; now it stands before the name.
- **Windows:** on a phone the close button is in reach again; a window keeps a margin around it
  and leaves the screen's edges free. Pulled at its corner, a window now follows the pointer (it
  grew to both sides before). The pickers (image, field, template, what changed, compare) just
  close: what they put in goes where the editor is when they are used. A window its own code
  closes while it is minimised leaves no chip behind.
- **All signatures:** the previews at 80 % again, smaller when wider than the card; a very long
  one fades out at the bottom (a click opens it). No more console errors while the window is
  sized.
- Tidied: old styles and texts no longer used, comments, the update line in the setup guide.

## 0.9.114
- **Every window can be minimised, maximised and closed** at its top right (before, only the big
  ones could), moved by its title and sized at its bottom right corner; a question just closes.
- **All signatures:** each preview fits its card, made smaller when it is wider, as high as it is,
  without scrollbars; maximised, more of them side by side.

## 0.9.113
- **Updates:** Microsoft sign-in library (msal-browser 5.30.0) and the AD library (ldapts). The
  add-in's files stay as they were: no need to make them again.

## 0.9.112
- **Not assigned signatures, no longer folded away:** they stand below the others, after a thin
  line, in a lighter grey (the tooltip says *Not assigned*); a default for new mail or replies that
  nobody gets is still said, in orange.

## 0.9.111
- **Updating without a version**, as with NOBS Inventory and the Intune App Catalog:
  `sudo ./scripts/update.sh` takes the latest release (it always could); the editor, the release
  notes and the guides now say it that way. With a version it takes that one, to go back, say.

## 0.9.110
- **The signature list, calmer:** under each name one quiet line in words instead of a row of
  labels: its role (New, Reply), who gets it (the groups by name, or Everyone), a campaign with its
  days (1.12. - 31.12.), and whether it is changed or not published (also as a dot beside the name).
  In the group *Not assigned* the names stand alone; a default for new mail or replies that nobody
  gets is still said, in orange.

## 0.9.109
- **Fixed: an empty line left where a field's line went** (since 0.9.108): when the line break
  after an empty field stood inside the next element (`Tel @@phone<font><br>Mobile …</font>`, as
  Word writes it), the break stayed and showed as an empty line. Now it goes with the line, and a
  wrapper left empty goes too. Publish again so Outlook gets it.
- **Fewer false warnings about images in empty lines:** a logo in the cell beside the fields of a
  table row (the usual layout) is no longer named, nor an icon of small height or a `max-width`
  style.
- **Add-in sign-in check:** an answer that is not Entra ID's own (a proxy page, a server error)
  is now a warning, not "the app registration is there"; with no tenant ID it says so.
- **Cloudflare Pages:** with a Pages setup problem (no token), the publish checks no longer say the
  files are not uploaded: the problem itself is said. An image in another site's `assets/` address
  is not taken as one of ours.
- **Updates:** Microsoft sign-in library (msal-browser 5.29.1), hashing library (@noble/hashes 2),
  Node 26.13 in the image, the build actions. **Add-in changed**: make the add-in files again.

## 0.9.108
- **Fixed: a banner went with an empty field above it.** In HTML as Word and CI-Sign write it
  (`@@info<span><br><br><img banner></span>`), the line breaks inside the `<span>` were not taken
  as the end of the line: when the field was empty (an absence note, say), the banner went with
  it, in the preview and in Outlook. Now the line ends at that break. Publish again so Outlook gets
  it.
- **An image that goes with an empty line is said:** a banner or logo standing in the same line as
  a field (no line break between them, so it only looks like a line of its own) goes with that
  line whenever the field is empty, in the preview and in Outlook alike. The preview says so, and
  the publish checks, with what to do (Enter right after the field). A small icon beside its field
  (a phone icon) going with it is meant, and not said.

## 0.9.107
- **The bar shows the text at the cursor**, as a word processor does: its font, size and colour
  (and bold, italic, underlined, as before), also when the cursor is moved with the keys. A font
  or size not in the list is shown all the same. The same font or size can be chosen again for a
  selection.

## 0.9.106
- The note on classic Outlook in the preview only for a default someone gets (one for nobody
  never goes in anywhere), and, when there is nothing to do, one short grey line ("all of it goes
  in, the images sharp"; the rest on hover).

## 0.9.105
- *Add-in in Microsoft 365 → Check…*: an add-in not in the central deployment is no longer said to
  be "not deployed" (red): it can be deployed through Integrated apps, which that check cannot see.
  Said so (orange), with what to do when Outlook does not have it.

## 0.9.104 (add-in changed)
- **The add-in's app registration watched:** the server asks Entra ID every 6 hours (and when
  Status is opened) whether the add-in's client ID is still in the organisation, the way Microsoft
  answers anyone (nothing signed in, nothing changed). When it is gone (deleted while cleaning up,
  say), Settings → Status says so with what to do, the publish checks say it first, and the
  webhook is told.
- In Outlook, a sign-in refused for that reason is said plainly (in German, French and Italian
  too), not as Microsoft's AADSTS700016.

## 0.9.103 (add-in changed)
A check of what 0.9.102 changed. Make the add-in files again and upload them.
- Fixed: making the add-in files when it failed (a wrong tenant ID, say), then a publish, could
  upload an add-in without its files. Now nothing goes up without them.
- Fixed: classic Outlook took only the first of several images from next to the add-in's files
  (the others from the smaller copies), and kept only one of them.
- Images that come late are still taken; only the others from the copies kept before.
- Files made and not uploaded: the status bar and Status say so (*Upload the add-in*); a publish
  says it in German too.
- Making the add-in files waits for an upload that is running; two looks at once upload once.
- The campaign role's publish no longer takes a link to another site's /assets/ for an image.

## 0.9.102 (add-in changed)
A full check again (bugs, security, use). Make the add-in files again and upload them once: from
then on a publish uploads the images only with the files uploaded last.
- **Images next to the add-in's files (classic Outlook):**
  - only those of signatures someone gets (their building blocks put in) and of campaigns on
    their days, a day more at the end; a signature for nobody or a block no one uses is not
    there, nor named in the public list;
  - files made but not uploaded (to look at, or as a ZIP) never go up with a publish; the publish
    says so instead;
  - one upload at a time; compared by content too, so an image replaced under the same name goes
    up again; just after midnight, not up to 15 minutes later; after a failure tried again later
    each time (up to 4 hours), and a Pages project removed in Cloudflare is not made again by it;
  - only with Cloudflare Pages (another web server would keep them stale);
  - the add-in takes them only for the same publish as the signatures it has, checks they are
    images (and at most 1 MB), loads them together with one time limit, keeps at most 2 MB of them,
    and does not ask again for a minute when they cannot be had.
- **Security:** an SVG in signature HTML is no longer put into the pane (an SVG animation could
  make a script link there); X-Forwarded-For is taken from no one until the proxy is found
  (with OSIGN_PROXY_HOST set, as docker-compose does); the images get `nosniff`; an upload error
  shows no details of the server.
- The campaign role's publish takes images however the banner names them.
- **Editor:**
  - undo and redo wait while images are worked on (they would bring back files that are gone);
  - Publish stops when the draft could not be saved (a newer one elsewhere), instead of going out;
  - *Remove them* (unused images) asks first; what a check's button did is said in the dialog,
    and the note typed there is kept;
  - with no signature the one note is shown open, and "no folder to publish to" still stops it;
  - the dark-mode check is there the first time Publish is opened;
  - import: a file ticked moves up, the counts follow, a click on its name ticks it;
  - an image named xmas-2026.png keeps its name (only -2, -3 copies are taken off);
  - wording: *Make images lighter* on large images, *Use the draft's images instead*, one image
    in the singular, *Ask for approval with none* with four eyes.

## 0.9.101
- Fixed: with every signature deleted, the change could not be published ("There is no signature"
  stopped it), and "Unpublished changes" stayed. Now it can: the checks say the one thing to know
  (Outlook then gets none, from anyone), and *Publish* asks once more.
- Importing from CI-Sign: the list in parts. The photos per person first, then the templates
  ticked, the rest (copies, AutoBackups, CI-Sign's own files, text blocks) folded away below, with
  how many there are.

## 0.9.100
- **Publish checks, as best practice has it:** what a recipient would see (alt text, width,
  http://, dark mode, missing images, classic Outlook) is checked in the active signatures only,
  the ones someone gets now or on days still to come. Templates and tests nobody gets, and
  signatures whose days are over, are said in one grey line ("not checked"), with any images they
  lack.
- Who gets nothing for new mail: one note, not two, first in the list.
- Images missing in the draft: one of the same name in another form (the GIF made a PNG, a -2)
  is named, and *Use those in the draft* puts it in their place.
- "The users stay as published" is no longer a note (nothing to do): in the grey line.
- The notes come in the order they matter: who gets nothing, images missing, classic Outlook,
  then how it looks.

## 0.9.99
- A banner (or a signature with days of its own) goes next to the add-in's files on its first day
  and away after its last: a campaign published early cannot be seen there before it starts. The
  server looks every quarter of an hour, and tries again then when an upload failed.
- Setup: Cloudflare Pages marked as recommended, with why (sharp images in classic Outlook); the
  other web servers say what classic Outlook gets with them.

## 0.9.98 (add-in changed)
- **Classic Outlook: images sharp, also when the signature goes in by itself.** With the add-in's
  files on Cloudflare Pages, each publish also puts the signatures' and banners' images (not
  people's photos) next to them; classic Outlook loads them from there, as they are, and embeds them
  in the mail (the recipient sees them at once). The 30 KB in the mailbox are then for the text
  only; the smaller copies there are for when there is no network. The preview says so.
- Make the add-in files again once (they now know their own address); from then on every publish
  uploads the images by itself. A publish that cannot reach Cloudflare still publishes, and says so.
- Images no longer published go: from Cloudflare Pages with the next publish (only what is
  published is there), and from what each Outlook keeps of them.

## 0.9.97
- Housekeeping: the editor's image work in a file of its own (`10-images.js`: which images are
  used, made lighter, put in another's place), classic Outlook's room and the ways to fit it in
  another (`10-classic.js`); what was there twice or more (an image loaded and drawn, a file as
  base64, an image put in another's place) once.
- The actions in the preview's notes (*Prepare for classic Outlook*, *Add the photo*, *Open*, …)
  are buttons, not links: reached and named as buttons by a keyboard or a screen reader.
- Fixed: optimizing images while a building block was open left the old image names in it.

## 0.9.96
- The client's address (for the sign-in throttle and the audit log) is taken from X-Forwarded-For
  only when the request comes from the shared proxy (`nobs-proxy`, or `OSIGN_PROXY_HOST`); another
  container on its network can no longer give itself another address.
- Where the add-in is deployed: to whom only for the local admin; others see whether it is, which
  version, and when it was checked.

## 0.9.95 (add-in changed)
- **Images small enough to fit**, a further option for classic Outlook when preparing is not
  enough (in the note in the preview, and in the message after preparing): the images of the
  default signatures made as small in KB as it takes for all of it to fit (narrower, a JPEG at a
  lower quality, a PNG with fewer colours). They look less sharp, in every mail; it says when even
  that is not enough (then fewer images).
- Preparing makes smaller still only the images of the signatures that do not fit (not every
  image); an image without a width in the HTML keeps its size; a banner made of HTML is taken
  along. While the images are worked on, the editing waits and the message stays.
- From the publish checks, *Prepare for classic Outlook* closes the dialog, so that what it says
  (and offers next) can be seen. One name for it everywhere.
- Fixed: text typed in the HTML tab was written into a draft loaded afterwards (load published,
  history, a newer version), and ↶ did not undo it. Undo after preparing no longer brings back
  images that are gone. A size measured for classic Outlook was kept for a new file of the same
  name. Ctrl+S says "saved" only once it is.
- Texts: the server's messages in German, unused ones removed.
- **Add-in:** with SharePoint or the network gone, the logos come from the copy it kept (they
  were left out); a stalled answer no longer keeps a new mail waiting; a failed sign-in is not
  tried again for every mail; classic Outlook's copy measured as Outlook stores it, and kept
  without the largest image rather than not at all; the choice for new mail and replies goes into
  classic Outlook's copy at once, and says when Outlook did not save it; a banner in the user's
  language no longer takes room there with the others; the date is the local one; the add-in's
  name and description in de-CH, French and Italian too. Signature HTML shown in the pane for
  editing is made safe; a value from the directory goes into a link only as http(s), mailto or tel.
- **Server:** what publishing goes out with is checked against the signatures as shown, element by
  element (links swapped between two, or text hidden in a comment for Outlook only, are refused);
  a user disabled in AD or taken out of the sign-in group is signed out within 5 minutes; the
  campaign role cannot publish over an image the signatures use; at most 500 images and 200 MB in
  the draft; sign-in requests read 16 KB at most; unexpected errors no longer show their details.
- `update.sh`: the image's attestation checked as made by the release workflow; a release without
  its image digest refused when attestation is required.

## 0.9.94
- **One way to get a signature ready for classic Outlook:** *Prepare for classic Outlook*, in the
  note in the preview (and *Optimize for Outlook* in the publish checks). It makes the HTML
  lighter, optimizes the images (as small as shown, a still GIF as a PNG, a PNG with a palette, a
  photo as a JPEG), takes them smaller still when that is not enough, and says whether it fits now
  or which image still does not. The separate buttons (*Optimize* in the image bar, *Optimize for
  the web* and *Smaller still* in the image dialog, *Make lighter*) are gone.
- GIFs are optimized too (icons were left as they were).

## 0.9.93
- **Images: really smaller files.** A PNG (a logo, an icon) is saved with a palette, at most 256
  colours, as pngquant or TinyPNG do it, and keeps its transparency: *Optimize* only when nothing
  that shows changes, *Smaller still* (Shift+click) with the 256 most used colours. A logo of 7 KB
  is about 3 KB so.
- *Optimize* on one image says what it gained, or why there was nothing to gain.
- *Make lighter* is in the bar with *Design / HTML*, always in view.

## 0.9.92
- *Make lighter* in the HTML tab (and from the note on classic Outlook): what Word, Outlook and
  browsers leave in a signature and shows nothing (mso-… and other leftover styles, `lang`, empty
  spans, runs of spaces) taken out. Often the text, not the images, is what fills classic
  Outlook's room.
- The note on classic Outlook says what the room goes to: text, photo, images.
- An image optimized again keeps its name (no more -2-2-2).
- Fixed: optimizing images, or the HTML, with the HTML tab open put the old text back.

## 0.9.91 (add-in changed)
- *Optimize* in the image bar: the image clicked, for the web (Shift+click: smaller still). The
  note on classic Outlook in the preview and the publish check offer the same for all images.
- **Classic Outlook: what does not fit is made smaller for it**, step by step (narrower, a JPEG at
  a lower quality), only in the copy in the mailbox: every other Outlook, and *Insert* in the pane,
  gets the images as they are. The preview says when this happens, and warns only when even that
  is not enough.
- The note on classic Outlook says which images it goes without there (the add-in keeps the text
  and the smallest images first, as many as fit), not "without its images".

## 0.9.90
- *Optimize for the web* in the image dialog (and in the publish checks): every image shown as
  small as it is shown (twice that, for sharp screens), PNGs without transparency as JPEG; the
  originals no longer used go from the draft. *Smaller still*: as wide as shown and more
  compressed, for the lightest mails and the most room in classic Outlook.
- The preview shows a photo or placeholder changed under Photos at once (it was kept for five
  minutes by the browser).
- The bars above the design (image, link, table cell): every control on one middle line.

## 0.9.89
- Housekeeping: the stylesheet tidied (rules for one selector merged, the cascade kept, checked
  screen by screen in light and dark), unused rules, texts and code removed.
- Campaigns: the form split into its parts; typing redraws once it pauses, not at every key.
- The *Add-in* page in cards, like the campaigns.
- This changelog, and *Known limits* in the README.

## 0.9.88
- The campaign form laid out anew: a head with the name and its state, cards for when, banner,
  where and who, the preview beside. Fixed: a stray "null", and the page stretching below the
  status bar.
- Classic Outlook's room measured as the add-in makes the images; what takes it is named;
  *Save PNG photos as JPEG* for PNGs without transparency.

## 0.9.87 (add-in changed)
- **The campaign role**: an AD group (Settings → Server → Active Directory → Campaign group) whose
  members make and publish the campaigns only. The server keeps it so.
- *On a day → For a person*: one person's signatures and banners on a day.
- Publishing checks banners: alt text, dark mode, size.
- `docs/CAMPAIGNS.md`, a short guide for marketing.
- Image names that are paths once decoded are left out.

## 0.9.86 (add-in changed)
- Campaigns checked before publishing; banners in turns, on some weekdays; a new one from an
  earlier one; the ones over folded away.
- Classic Outlook's 30 KB said in the preview and before publishing; unused images removed.
- Fields and building blocks dragged in the design; four column layouts.
- The pane says when a banner goes in with a signature.

## 0.9.85 (add-in changed)
- **Banner campaigns**: a banner for some days put into the signatures there are (in
  `{{campaign}}` or below), made without HTML, in other languages, for some signatures or groups,
  in new mail only, with link tracking. A timeline, the preview on a day, a note when one ends with
  none after it (status bar and webhook), *Copy for next year*.

## 0.9.84 (add-in changed)
- House colours, spacing, a bar for a link and for a table cell, an image's corners and place.
- The preview with one field empty, and at phone width.

## 0.9.83
- Images sized by dragging their corner; *Original size*.

## 0.9.82
- A full security check (who may call what, paths, headers); the draft versioned (a save over a
  newer one asks).

## 0.9.67 - 0.9.81
- Full-width pages, tooltips, the setup assistant's steps to jump between, notifications to a
  webhook, replace in all signatures, the phone number format, the add-in in French and Italian,
  undo for the whole draft (↶ ↷), ⟳ without reloading, sessions list, CSV of users and the audit
  log, and many smaller fixes.
