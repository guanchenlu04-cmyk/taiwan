# Ship it: automated AB / GRC / EC invites (Power Automate, Randy's Tulane account)

Randy and Jeremy only ever edit the **Members** list. Build once (about 45 minutes), signed in as Randy.
Everyone below uses Randy's account so invites come from him.

## 1. Create two lists (office.com > Lists > New list > Blank list)

**Members** (the one they edit)
| Column | Type |
|---|---|
| Title | Name (default) |
| Email | Single line of text |
| Bodies | Choice, allow multiple: AB, GRC, EC |
| Active | Yes/No, default Yes |

**Meeting Rules** (set once; one row per body)
| Column | Type | Example |
|---|---|---|
| Title | Meeting name | GRC Monthly Meeting |
| Body | Choice AB/GRC/EC | GRC |
| WeekdayNum | Number | 3 (Sun=0, Mon=1, Tue=2, Wed=3, Thu=4, Fri=5, Sat=6) |
| WeekOfMonth | Number 1-4 | 3 |
| StartTime | Single line text, 24h | 10:00 |
| DurationMin | Number | 60 |
| TimeZone | Single line text | Central Standard Time |
| Agenda | Multiple lines of text | one agenda item per line |
| Active | Yes/No | Yes |

Rows: EC = Wed (3), week 1, 11:00, 60. GRC = Wed (3), week 3, 10:00, 60. AB = fill in when known.
("Last Friday" style rules are not supported; use week 1-4.)

## 2. Build the flow (make.powerautomate.com > Create > Scheduled cloud flow)

Name: Monthly meeting invites. Starts: any date, repeat every 1 Month, on day 1, at 6:00 AM.

1. **Get items** (SharePoint): Meeting Rules, Filter Query `Active eq 1`.
2. **Apply to each**: value from step 1. Inside it:
   1. **Compose** name `firstNext`: `startOfMonth(addToTime(utcNow(), 1, 'Month'))`
   2. **Compose** name `meetDate`:
      `addDays(outputs('firstNext'), add(mod(add(sub(items('Apply_to_each')?['WeekdayNum'], dayOfWeek(outputs('firstNext'))), 7), 7), mul(7, sub(items('Apply_to_each')?['WeekOfMonth'], 1))))`
   3. **Compose** name `startDT`:
      `concat(formatDateTime(outputs('meetDate'), 'yyyy-MM-dd'), 'T', items('Apply_to_each')?['StartTime'], ':00')`
   4. **Compose** name `endDT`: `addMinutes(outputs('startDT'), items('Apply_to_each')?['DurationMin'])`
   5. **Get items** (SharePoint): Members, Filter Query `Active eq 1`.
   6. **Filter array**: from step 5 value; condition (advanced mode):
      `@contains(string(item()?['Bodies']), items('Apply_to_each')?['Body']/Value)`
      (If Body shows as a plain value instead of an object, drop `/Value`.)
   7. **Select**: from Filter array output; map: Email = `item()?['Email']`
   8. **Create event (V4)** (Office 365 Outlook), Show advanced options:
      - Subject: Title, then ` - `, then `formatDateTime(outputs('meetDate'), 'MMM d, yyyy')`
      - Start time: `startDT`; End time: `endDT`; Time zone: TimeZone from the rule
      - Required attendees: `join(body('Select'), ';')`
      - Body: see template below
      - Is online meeting: Yes. Online meeting provider: Teams for Business
3. **Failure email**: add **Send an email (V2)** to Randy and Jeremy after Apply to each,
   click ... > Configure run after > tick "has failed" and "has timed out" only. Text: "Monthly invite flow failed."

### Body template (paste in the Body field; use dynamic content for the bracketed parts)
```
<p>[Title]:</p>
<p>Looking forward to seeing you at [StartTime] on [meeting date] ([TimeZone]).
Join with the Teams link in this invitation; no Tulane account is needed.</p>
<p><b>Agenda</b></p><p>[Agenda]</p>
<p>Many thanks,<br>Randy</p>
```

## 3. Guest lobby problem
Not fixable in Power Automate. Ask Tulane IT to set the default Teams meeting policy
"Who can bypass the lobby" = Everyone (or tell you the supported setting).

## 4. Test, then go live
- [ ] Put only your own two emails in Members (Bodies = EC), run the flow with Run > Run now.
- [ ] Check the invite date, agenda text and attendees. Delete the test events.
- [ ] Load the real members. Turn the flow on. It then runs on the 1st of every month.

## 5. Month to month
- Add/remove people: edit Members (untick Active to remove).
- Change the agenda: edit the Agenda cell of that body's row in Meeting Rules.
- Nothing else.

## Message to Tulane IT
Randy's account needs Power Automate with the standard Office 365 Outlook and SharePoint
connectors, and the default Teams meeting policy should let outside guests bypass the lobby
(Who can bypass the lobby = Everyone).
