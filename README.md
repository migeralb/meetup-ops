# Meetup Ops

WhatsApp style operations for Meetup Coffee Shop branches: Kaslik, Dekwaneh, Jounieh.
Lebanese b a7rof English, technical words in English. Simple first.

## Shu fi
- Order: 88 real items, category, search, paste WhatsApp order, save draft, submit la George, repeat weekly
- Checklist: opening + closing, simplified
- Transfer: Kaslik la Dekwaneh / Jounieh, in transit, receiving confirm, far2 alert
- Omega costs 23 Dec 2026: food L.L. list Elias pasted + purchases landing cost USD (tobacco, retail, packaging, water, juice/soft drink, dairy, syrups). Transfer invoice b price la kel item w total, wastage b value. Item bala price byebayyen confirm ma3 George. George confirms Cedars Blue/Silver split, pack vs piece packaging, fresh juice price.
- Receiving: received quantity per item, far2 WhatsApp
- Closing el leil: net sales, ADT, average ticket, cash / credit / Toters / NokNok, petty cash paid,
  exchange USD to LBP and LBP to USD, opening float, expected drawer, cash on hand, far2 drawer,
  wastage food + drinks with reason and Omega value
- Correction (admin bass, George / Elie / Michel): closing submitted fina yet3addal el cash on hand men Closing > Correction aw Edit bel history, bass bel role George / Elie / Michel w bel Admin Code. Staff ma byshouf el correction card wala el Edit button, w el backend byerfod el staff code w ayya esm ghayr George / Elie / Michel. El admin code ma byensafaz 3al telephone w ma byrou7 offline queue. El sheet byet7addas 3a nafs el row bass ba3d ma el backend y2akked el code, w el Audit Log byesajjel el adim w el jdid w el sabab. Lazim Admin Code n7at bel Config tab la kel branch workbook (nafs el code la el 3 branches ahsan), w deploy jdid lal Code.gs.
- Dashboard (George / Elie / Michel): George summary by supplier, alerts, consolidation day / week / month. Closing sales el yom w Checklists el yom byet2aro men el 3 branch sheets (backend ?action=dashboard), fa el closing el nba3at men telephone el branch byebayyen 3a ayya screen admin, mish bass 3al telephone el nba3at menno. Kel closing bel dashboard 7addo button Adjustment / correction (admin) byefta7 el correction met3abbi bel branch, date, ref w cash on hand. Baddo redeploy lal Code.gs (New version, nafs el /exec link) ta el dashboard ye2ra men el sheets.

## Sheets, kel branch lahalo
Kel branch 3ando workbook: Kaslik Petty Cash 2027, Dekwaneh Petty Cash 2027, Jounieh Petty Cash 2027.
Tabs: ADT & Sales, Cash Flow, Petty Cash, Closing Drawer, Wastage, Orders, Transfers, Checklists, Analysis, Config, Audit Log.
El app byemla el sheets. George ma byerja3 byektoub manual.
Cash Flow nafs el flow el manual: REF, Date, Type, Supplier, Description, In/Out LBP, In/Out USD, Balance.
Test 24 to 31 Dec 2026, rows marked TEST. Live from 1 Jan 2027, rows marked LIVE.
Manual sheets byedallo la el moukarane bel test period, ma byetghayyar fiyon shi.

## Backend
backend/Code.gs is a Google Apps Script web app. Deploy it once, paste the /exec URL in config.js.
Staff codes live in each workbook Config tab, never in this repo.
Blank codes = test mode for normal staff submits. Correction is stricter:
blank Admin Code = correction closed. George sets the same Admin Code in all
3 branch Config tabs and shares it only with Elie and Michel.

## Hosting
GitHub Pages from this repo, main branch, root. Staff open the link from WhatsApp, no install.

## WhatsApp reminders (23 Dec 2026)
- Icon: real stacked Meetup logo + OPS pill (ops-icon.svg, manifest.webmanifest). Esm el icon 3al telephone: Meetup Ops.
  Ma fi Home Screen card bel app, Elias by2oul lal staff verbally kif yzeedo 3al Home Screen.
- Reminders card 3al Home, bayyen la el kel (staff w admin):
  opening checklist 08:00, order 16:00, closing checklist 21:30, closing sales 22:00.
  El aw2at byetghayyaro hon w byensafazo 3al telephone. Kel reminder 3ando WhatsApp button byeb3at
  message ma3 deep link la el branch + el task deghre. Done / due bayyen 7asab shu n3amal el yom.
- Automatic WhatsApp bala ma hada yekbos shi baddo WhatsApp Business number rasme + Meta approved
  templates + staff numbers + scheduler. El card el halla2 one tap la el branch group.
