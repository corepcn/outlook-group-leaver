# Outlook Group Leaver Add-on (Firefox)

Bulk leaves / un-joins your Outlook, Live, or Hotmail account from Outlook.com groups. 

Only the `Your family` group is un-selected by default (but you can un-select any group you don't want to be removed from).

## How does it work?

This add-on uses the existing page controls on Outlook.com. It does not change any system settings or Firefox settings. This plugin does not ask for any login information and won't gather any information about you or your computer. 

## Why does this exist

Microsoft's OneDrive, email, calendar and groups services are easy targets for spammers. In 2025 there was a wave of OneDrive spam that filled the "Shared with you" section with adult content and spam links in PDFs. There was no way to opt out or block these invitations, and OneDrive didn't have a way to multi-select or report these spam invitations. This situation was remediated some time in early 2026.

For much of 2025 and 2026 I also found my account had been added to spammer "Groups" with 50 users each. This not only leaves you vulnerable to even more spam (as 49 other people in each group now have your email address) but this "Groups" feature was further exploited to add calendars to your Outlook. Spammers could now add seemingly legitimate Teams meetings to your Outlook calendar.

Microsoft's Outlook REST API was decommissioned in 2024. The Microsoft Graph API for Outlook does not support editing or leaving groups in personal Outlook.com accounts. This Add-on is a stopgap for Outlook.com users until Microsoft patches the vulnerability on their end.

## Testing the plugin: temporary installation

GitHub Actions produces an unsigned `.xpi` and a source `.zip` for temporary testing. Mozilla signing is required for a normal, permanent Firefox installation.

The packaging workflow includes only extension runtime files and the license, so repository documentation and Git history are not part of the XPI. It preserves the project's public attribution and manifest metadata.

Pushing a version tag triggers a GitHub Release build with both `.xpi` and `.zip` attached. Pushes to `main` will build and upload an Actions artifact without creating a release.

1. Download and extract the ZIP file.

2. In Firefox, type `about:debugging` in the address bar
<img width="467" height="87" alt="image" src="https://github.com/user-attachments/assets/a9f64b2d-c42b-4b8f-a279-339a7771c89a" />

3. Select **This Firefox**, and click **Load Temporary Add-on**
<img width="970" height="251" alt="image" src="https://github.com/user-attachments/assets/c181bcd9-5e70-4b52-84f8-2ba01ae9f725" />

5. Select `manifest.json` from the extracted folder.
6. Open Outlook.com or refresh the Outlook.com page. Click the **Groups** section to view the groups you're a member of.
7. Click the extension toolbar button (looks like a puzzle piece) and click **Scan groups**. Inspect the list of groups the extension detected.
8. Check the acknowledgment, then click **Leave listed groups** and confirm. Keep the tab open.
9. Monitor the status box in the Outlook tab.

## Version 2.8 Dismissible on-page status notification

The lower-right Outlook page notification now includes a visible × button with an accessible label. Clicking it removes the notification for the rest of the current run without interrupting work or stopping progress persistence. A new run can show the notification again. No group selection or group-removal steps have changed.

## Version 2.7 Taller popup and larger group list

Increases the fixed popup from 550 to 590 CSS pixels, close to Firefox's 600 pixel toolbar-popup limit. It compacts header, button and status spacing, reserves at least 180 CSS pixels for the group selection area, and keeps footer/action controls visible. Only popup CSS changed; group logic and saved state are unchanged.

## Version 2.6.1 Popup viewport-size hotfix

Removed the `100vh`-based popup sizing that could cause Firefox's auto-sized extension panel to progressively collapse. The popup has explicit 350 x 550 CSS-pixel dimensions, while only the group list scrolls. Group-removal automation has not been modified. This fix requires live confirmation in Firefox.

## Version 2.6 Fixed footer

The extension popup is organized into a fixed header, independently scrollable group list, and a fixed actions/footer area. The `© 2026 CORE PCN` footer stays visible while scrolling long group lists, along with the Start/Stop controls and status. No group-processing logic changed.

## Version 2.5 Persistent popup selections and progress

Options, scan results, checkbox choices and acknowledgment are saved using Firefox `storage.local` and restored when the toolbar popup closes and reopens. A stored progress counter retains completed group count, names, errors and current step. The live process still runs in the Outlook tab when the popup is dismissed. A full tab reload interrupts automation and restores the previous counter as **saved history only**; it does not automatically resume removals. New runs reset the live counter. The storage data is not encrypted; it contains group names, not credentials. Temporary add-on removal/reinstallation may clear its storage, so long-term persistence requires a normally installed signed extension.

## Version 2.4 Confirmation wording

The confirmation prompt now reads: `Leave the (#) checked groups? "Your family" is still excluded from the removal list.` with the actual number substituted.

## Version 2.3 Sidebar control filtering

Excludes the `Less` (collapse group list) control and `More` from scanned group names. The filter also runs at the start of processing, so even stale selections cannot trigger leave automation on these control labels. Install v2.3 and refresh Outlook before scanning again. The prior success/OK timeout is a separate issue and has not been addressed by this control-label fix.

## Version 2.2 Reviewable checkbox selection

A scan displays each discovered group with a checkbox, **checked by default**. Uncheck any group you want to keep, or use **Select all groups** to toggle the whole list. The popup shows the selected total. Only checked, currently valid names are sent to the processing run; a stale scan requires re-scanning. `Your family` is excluded at the scan and execution levels. The acknowledgment and confirmation prompt remain in place.

## Version 2.1 Progress Counter and Copyright

The popup displays a live **Successfully processed** counter (refreshed while open), and the in-page status shows completed groups versus the total selected. A group is counted only after its success confirmation has been acknowledged. The popup footer displays `© 2026 CORE PCN`. Counts reset for each new run and are not persisted across full page reloads.

## Version 2.0 Expand More

Both Scan and Start now click the **More** link within the Groups sidebar repeatedly, gathering newly loaded group names before proceeding. They stop if More disappears, or if two clicks fail to reveal additional entries. The scan message reports whether More is still present. Only currently rendered names can be reliably collected; on virtualized lists, re-scanning or scrolling manually may still be necessary.

## Version 1.9 success popup race fix

Do not treat a disappeared sidebar entry as completion. Instead, require the visible success message to match the group and click its solitary `OK`, then wait for that button to disappear. If Outlook redirects to the Groups home and the next sidebar entry is unavailable, stop cleanly with instructions to return to the Groups list and re-scan. This does not yet automate navigating back to the list.

## Version 1.8 Leave button selection

After verifying that the confirmation names the intended group, select the **one visible button** whose text is exactly `Leave` anywhere in the document. This avoids a strict dialog bounding-box check that could be rejecting the correct button even while it is visibly present. If more than one button matches, the extension stops instead of guessing.

## Version 1.7 confirmation-button rendering fix

Uses the real HTML shown in Firefox Inspector (`button.ms-Button` with `span.ms-Button-label` = `Leave`). Crucially, waits up to 10 seconds for that button to render after the dialog title appears. Previously, the check happened only once and could run before the button was in the DOM.

## Version 1.6 Leave confirmation

Finds the `Leave` action by its visible text and location inside the matching confirmation dialog, rather than relying solely on buttons nested directly beneath an accessible dialog element. This addresses cases where the button is rendered outside the dialog element.

## Version 1.5 settings detection

Recognizes heading tags (`h1`-`h6`) for Outlook's `Group Settings` title; earlier versions could open the panel but not recognize its title. Also confines gear search to the selected group's header instead of the entire Outlook page.

## Version 1.4 sidebar row detection

Uses complete sidebar row containers instead of requiring text at one fixed horizontal coordinate. This restores discovery in layouts where the group-name text is nested inside a wrapper. Review scan results before any action.

## Version 1.3 sidebar scanning fix

The earlier scanner could mistake the colored **single-letter avatar** for the group's name (for example, `Y` next to `Your family`). v1.3 now scans the text-name column, not the letter-avatar column. Re-scan and carefully inspect the names before running.

## Version 1.2 diagnostics and popup fix

The on-page status now identifies exactly which stage timed out. The final OK control is detected even when outside a semantic dialog container or when the success text has nested HTML.

## Version 1.1 fix

Recognizes the Outlook.com success popup by its **You have successfully left** message and verified group name, then clicks **OK** even when the popup has no accessible dialog role. The previous release could leave the group successfully but report a timeout and zero processed.

## Important

- A **temporary** add-on is removed when Firefox restarts; install the signed add-on to keep it permanently.
- The DOM is not published as a stable API. This implementation uses text and geometry from the supplied screenshots and may need selector adjustments.
- The scan includes **only visible/rendered** groups. Scroll the group list and scan again for more. Re-check each scanned name before proceeding.
- If an expected button or dialog is missing or confirmation does not identify the selected group, the extension stops instead of guessing.
- The app may display a different final dialog or reload during leaving, either of which may require adjustment. Test with one disposable group first if possible.
- Leaving is a membership change, not just unsubscribing from email. Activity cannot be undone by the extension.
