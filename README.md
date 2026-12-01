# RKMC Shop Board

Interactive floor plans for RKMC1 and RKMC2: production lines, stations, skids, serial numbers and job access, plus a safety layout (fire extinguishers, eyewash stations, first aid kits, AEDs and their inspections) and an IT layout (routers, switches, wireless access points, clock-in stations). Everything saves to the RKMC Shop Board SharePoint site.

Live page: https://aaron-the-b.github.io/rkmc-shop-board/

## How it fits together

| File | What it does |
| --- | --- |
| `index.html` | Page layout and styles |
| `app.js` | The board itself: map, panels, editing |
| `layers.js` | Safety and IT item types: icons, inspection checklists, detail fields |
| `m365.js` | Microsoft sign-in, loading from SharePoint, saving changes back |
| `config.js` | Which Entra app and SharePoint site to use (no secrets) |

**No RK data lives in this repository.** Shop drawings, layouts, roles and job teams are in `ShopBoard/board-config.json` in the site's Documents library. Jobs, skids, serials, people, groups and access are in the SharePoint lists of the same names. The page shows nothing until someone signs in with an RK account.

## SharePoint setup

Lists (from `ShopBoard-List-Templates.xlsx`): Jobs, Skids, SerialRequirements, SerialRecords, ActivityLog, Groups, JobAccess, UsersRoles, SafetyItems, SafetyInspections, ITDevices. Document library: SkidPhotos (inspection and nameplate photos go in its `Safety/` and `IT/` folders).

Add one column by hand: **Skids → BoardData** (Multiple lines of text, plain text). It holds each skid's QC checklist answers and history. Without it, positions and serials still save but QC answers don't.

The first person to sign in while UsersRoles is empty becomes the administrator.

## Safety and IT layouts

The **Shop floor / Safety / IT** switch in the top bar changes what the map shows. Clock-in stations also show on the Shop floor layout (Layers → Clock-in stations).

| Who | Can do |
| --- | --- |
| Administrator | Place, move, retag and remove safety items and IT devices (Edit layout), plus everything below |
| Safety coordinator | Record inspections from a tablet, edit safety item details (model, serial, service and expiry dates) |
| IT | Edit device details (model, serial, asset tag, MAC, IP, firmware, nameplate photo) |
| Everyone else at RK | View both layouts; MAC and IP addresses are hidden. Customers see neither layout |

Give people the role in the UsersRoles list (`Safety coordinator` or `IT`). The board enforces these roles; to enforce them in SharePoint too, give the Safety group Contribute on SafetyItems and SafetyInspections, the IT group Contribute on ITDevices, and everyone else Read.

Each inspection adds a row to SafetyInspections and updates the item's LastInspected, LastResult and NextDue. A failed check saves the item as *Needs attention*. NextDue is a real column, so a Power Automate flow can email reminders for overdue items. Checklists and inspection intervals per type are in `layers.js`.

## Demo mode (no sign-in)

Open the live page with `?demo` (or use the link on the sign-in screen): https://aaron-the-b.github.io/rkmc-shop-board/?demo

It runs the same board on sample jobs, skids, people, safety items and IT devices, with no Microsoft sign-in, so it works before IT approves the app. Choose `board-config.json` when asked; it stays in your browser and is never uploaded. Changes are kept in that browser only (Settings → Reset demo data). Use **Viewing as** to try each role.

To make a single HTML file that opens offline (for demos or sharing), run:

    python3 tools/build_demo.py path/to/board-config.json RKMC-Shop-Board-demo.html

That file contains RK's floor plans, so share it only with people who should see them, and don't commit it here.

## Publishing

Every push to `main` publishes the page through GitHub Pages (Settings → Pages → Source: GitHub Actions).
