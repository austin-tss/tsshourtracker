# TSS Hour Tracker v2 — API contract (index.html v100 ⇄ Code.gs v100)

One POST endpoint (the Apps Script /exec URL). Body is JSON `{action, code, dev, ...}`.
Every response is JSON. Failure = `{error:"message for the user"}` (HTTP 200).
`code` = the 4-digit employee code. `dev` = random device id the app keeps in localStorage (used for the wrong-code lockout).

Sheet tabs and their columns stay exactly as in v70 so existing data keeps working
(Punches, Masters, Expenses, Mileage, Support, Rooms, Room deletions, DeletedShifts,
HoursConfirmations, Alerts, TimeChanges, ReceiptEdits). New tabs: Employees, WeekLocks.
Room deletions gains a 7th column `folder_id` (older rows have none).

Action names are the same as v70 so the tss-push Worker (status, timechanges) and an
old app still work during rollout.

## Fixed gaps (what changed vs v70)
| Gap | Server change | App change |
|---|---|---|
| Master view routing | — | Master is its own screen; never falls into the Manager portal |
| Single checklist photo not queued | — | Every photo (1 or many) goes through the offline queue |
| Manager form validated in phone zone | Server validates in school zone (already) | App validates with school zone |
| Manager add ignores open shift | `mgrhours add/edit` overlap check includes open shifts (open shift = in → now) | — |
| No wrong-code limit | 5 wrong codes per `dev` → 15 min lock; >30 wrong codes per 10 min overall → each wrong attempt waits 3 s and the admin gets one email per hour | Sends `dev` |
| Code in AI text | APP_HELP rewritten, no codes, accurate limits | — |
| No permission on address / folder rename | `setaddr`, `findaddr`, `master` rename, `setaway` = manager/admin only | Address + rename only in Manager portal |
| Past weeks editable after payroll | WeekLocks tab. Employee edits (`manualIn`, `adjustStart`, `adjustPunch`, `adjustOpen`, `delMine`) refused when the old or new time is in a week that is locked, or that this employee confirmed. Managers can still edit; they get `lockedWarning:true` in the response | Locked weeks show 🔒 and hide Adjust/Delete |
| Codes and rates in code | Employees tab is the source (see below). `LEGACY_EMP` const seeds it once | — |
| Time-change review missing | — (actions existed) | List + "Mark reviewed" in Manager portal and Master dashboard |
| No restore deleted shift | `restoreshift` | Restore button |
| No restore deleted room | `restoreroom`; delroom logs folder_id | Restore button |
| No QB disconnect / refresh | (existed) | Buttons |
| Manager can't delete / edit open shift | `mgrhours` edit works on open shifts for managers (already for master) | Manager portal: Edit + Delete on every shift incl. open |
| Restore school master-only | `restorejob` allowed for manager/admin/master | Removed schools list in Manager portal |
| Two school-removal paths | `deljob` is an alias of `hidejob`; same rules for everyone | One button |
| Mileage only current week | `mileage` takes optional `week` (this or last) | Week picker on the Mileage card; removed from receipt editor |
| Receipts Today list lost on reload | — | Receipts tab lists this week from `myreceipts` |
| GA tax for everyone | Employees.tax_state: GA = GA formula, FL/TX/blank-none = no state tax line | — |
| Mock code shipped | — | Removed from index.html (test mock lives outside the app) |
| No server version check | `status` returns `apiVersion` | App needs apiVersion ≥ 100, else banner "Server is out of date. Tell Austin." |
| Manager load scans Drive | `manager` no longer scans Drive; new `photos` action does, cached 5 min | Photos section loads on tap |
| Masters read many times / write on read | One read per request (memo); header fixes only in `setup()` | — |
| Export lacks per diem / receipts | `manager` week rows include `receipts` total; `week.receipts` list for the selected week | Payroll summary adds Per diem + Receipts columns; new Expenses CSV |
| Per diem hidden from employees | `status.weeks[].perDiemDays/perDiem` for everyone paid | Shown on This week card |

## Employees tab
Header: `code | name | email | rate | ot_eligible | role | mileage | week_report | shift_pay | tax_state | active`
- code: text, 4 digits. role: `employee` | `manager` | `admin` | `master`.
  admin = manager + not on payroll (old `admin:true`). master = dashboard-only login.
- ot_eligible, mileage, week_report, shift_pay, active: `yes`/`no` (blank active = yes).
- tax_state: `GA`, `FL`, `TX`, … (blank = GA for compatibility).
- Edited by hand in the Sheet. Read once per request.

## Responses that changed or are new

### status (and every clock action, which returns the same shape)
```
{apiVersion:100, name, rate|null, admin, manager, master, mileage, otEligible, plan,
 jobs:[...], tz:{job:{tz,abbr}}, addrs:{}, away:{}, folders:{},
 open:{row,job,in,inIso,onBreak,breakStart,breakMin,breaks}|null,
 weeks:[{week,hours,regular,overtime,pay,perDiemDays,perDiem,locked,confirmed,shifts:[{row,job,in,out,inIso,outIso,hours,breakMin,manual,manualReason,note,originalIn,originalOut}]}],
 hoursConfirm:{week,status,note}, hoursConfirmPrev:{week,status,note},
 alerts:[{id,message,from,created}], weekMileage?:{week,start,end,total}}
```
`locked` = manager-locked week; `confirmed` = this employee confirmed it. Either one blocks the employee's own edits in that week.

### manager  {week?}
Same as v70 minus `photos` and `checklistRooms` (now in `photos`), plus:
```
locks:[week,...], removedJobs:[{job,note}], deletedShifts:[{id,name,job,in,out,hours,deletedAt,deletedBy,reason}],
roomDeletions:[{time,name,job,folder,photos,folderId}], timeChanges:[pending list],
week:{week, locked, list:[...same + receipts:<total $ for week>], receipts:[{row,name,date,vendor,category,amount,job,note}]}
```

### photos {job?}  (manager/admin/master)
`{ok, photos:[{job,room,name,url,time,checklist}], checklistRooms:[{job,room,items:[{label,done}],done,total}], partial}`

### weeklock {week, locked:true|false}  (manager/admin/master)
`{ok, locks:[week,...]}`

### restoreshift {id}  (manager/admin/master). id = DeletedShifts row number.
Puts the row back on Punches (refuses if it overlaps a current shift of that employee), marks the DeletedShifts row `restored_by/at` (cols V,W). `{ok}`

### restoreroom {job, folder, folderId?}  (manager/admin/master)
Untrashes the folder (by id, else trashed subfolder of the school with that name), clears its Rooms index "removed" mark. `{ok, rooms:[...]}`

### restorejob {job}  (manager/admin/master) → `{ok, restored, removedJobs, jobs}`

### hidejob / deljob {job, selected}  (anyone logged in) → `{ok, hidden, jobs, addrs, folders}`

### mileage {save?, week?, start?, end?}
week must be this week or last week (default this week). Get → `{ok,week,start,end,total,weeks:[thisW,prevW]}`.

### dash  (master)
Same as v70 plus `timeChanges`, `deletedShifts`, `locks`, `removedJobs`.

## Final notes (v100 as built)
- `dash` returns the same shape as `manager`; the Master screen builds its per-person view from `week.list`, `onNow` and `week.receipts` (no `dashperson`).
- Staff responses never include login codes (`noCodes_`). People are keyed by name: `mgrhours` and `sendalert` take `person` / `name`.
