# Meeting Automation Build Kit (AB, GRC, EC)

Goal: Randy and Jeremy only edit the **Members** list. Everything else (creating the Teams meeting, inviting people, reminders) runs on its own. Invites are sent from Randy's account.

---

## 1. Two Microsoft Lists (SharePoint, one-time setup)

Create both at office.com > Lists > New list > Blank list. Use a team site that Randy and Jeremy can both edit.

### List A: `Members` (the only list they touch)

| Column | Type | Notes |
|---|---|---|
| Name | Title (default) | |
| Email | Single line of text | Works for any domain, not just tulane.edu |
| Bodies | Choice, **allow multiple** | AB, GRC, EC |
| Active | Yes/No | Default Yes. Untick instead of deleting |

### List B: `Meeting Rules` (set once, rarely changed)

| Column | Type | Notes |
|---|---|---|
| Title | Title | Meeting name, e.g. "Advisory Board Meeting" |
| Body | Choice | AB, GRC, EC |
| Weekday | Choice | Sunday..Saturday |
| WeekOfMonth | Choice | 1, 2, 3, 4, Last |
| StartTime | Single line of text | 24h, e.g. 14:00 |
| DurationMin | Number | e.g. 60 |
| TimeZone | Single line of text | e.g. Central Standard Time |
| AgendaLink | Hyperlink | Optional |
| Active | Yes/No | |

Add one row per body (3 rows total).

---

## 2. Lobby fix (do this first, it may need no code)

Ask Tulane IT to set the organization's default Teams meeting policy so that
**"Who can bypass the lobby" = Everyone** (and "Who can present" = Organizer only).
If IT agrees, every meeting the flow creates inherits it and you can skip Section 4, step 5.

If IT will not change the default, use the Graph PATCH in Section 4, step 5.

---

## 3. Notice template (used as the invite body)

Subject: `[Body Title] - [Date], [Time] [TZ]`

```
Dear colleagues,

This is a reminder that the next meeting of the [Body Title] will be held:

  Date:  [Day, Month D, YYYY]
  Time:  [h:mm AM/PM] [TZ]
  Join:  [Teams link - added automatically]

[Agenda: link]

You do not need a Tulane account to join. Click the link above and
choose "Continue on this browser" or "Open Teams". If you have trouble,
reply to this email.

Thank you,
Randy
```

---

## 4. The flow (Power Automate)

Create at make.powerautomate.com > Create > **Scheduled cloud flow**.
Name: `Monthly meeting invites`. Run on day 1 of every month at 6:00 AM (Repeat every 1 Month).
Sign the connections in with **Randy's account** so invites come from him.

1. **Get items** (SharePoint): list `Meeting Rules`, Filter Query: `Active eq 1`.
2. **Apply to each** over the result (call each row `rule`):
   1. **Compose `firstOfNextMonth`**:
      `startOfMonth(addToTime(utcNow(), 1, 'Month'))`
   2. **Compose `offset`** (days from the 1st to the first matching weekday). Map weekday to a number first (Sunday=0 ... Saturday=6), e.g. store a small lookup in a Compose, then:
      `mod(add(sub(<weekdayNumber>, dayOfWeek(outputs('firstOfNextMonth'))), 7), 7)`
   3. **Compose `meetingDate`**:
      - For WeekOfMonth 1-4: `addDays(outputs('firstOfNextMonth'), add(outputs('offset'), mul(7, sub(<n>, 1))))`
      - For Last: compute the 5th occurrence; if its month differs from next month, subtract 7 days.
   4. **Compose `start`**: `formatDateTime(concat(formatDateTime(outputs('meetingDate'),'yyyy-MM-dd'),'T',item()?['StartTime'],':00'),'yyyy-MM-ddTHH:mm:ss')`
   5. **Compose `end`**: `addMinutes(outputs('start'), item()?['DurationMin'])`
   6. **Get items** (SharePoint): list `Members`, Filter Query:
      `Active eq 1 and substringof('<Body code>', Bodies)` (if the multi-choice filter is awkward, filter `Active eq 1` and use a **Filter array** with `contains(item()?['Bodies'], rule Body)`).
   7. **Select** emails, then **Compose** `join(body('Select'), ';')`.
   8. **Create event (V4)** (Office 365 Outlook):
      - Calendar: Calendar
      - Subject: `<Title> - <meetingDate>`
      - Start / End: from steps 4 and 5; Time zone from the rule
      - Required attendees: the joined emails
      - Body: the notice template (Section 3) with dynamic values
      - **Is online meeting: Yes**, Online meeting provider: **Teams for Business**
   9. *(Only if IT did not change the org default)* Lobby override, using **HTTP with Microsoft Entra ID** (premium) with a Graph app registration granted delegated `OnlineMeetings.ReadWrite`:
      - GET `https://graph.microsoft.com/v1.0/me/onlineMeetings?$filter=JoinWebUrl eq '<joinUrl from step 8>'`
      - PATCH `https://graph.microsoft.com/v1.0/me/onlineMeetings/<id>` with body:
        ```json
        {
          "lobbyBypassSettings": { "scope": "everyone", "isDialInBypassEnabled": true },
          "allowedPresenters": "organizer"
        }
        ```
3. **Failure alert:** wrap the Apply to each in a Scope, then add a parallel branch "Configure run after: has failed" that emails Randy and Jeremy.

### Reminder flow (optional, second flow)
Daily trigger. Get Outlook events in the next 3 days whose subject starts with the meeting titles. Send a short reminder to attendees on day -3 and day -1 (reuse the notice template).

---

## 5. Request to send to Tulane IT

> We want to automate the monthly Advisory Board, Global Research Council and Executive Committee Teams meetings. Could you please:
> 1. Confirm Power Automate (standard Office 365 Outlook and SharePoint connectors) is available for Randy's account.
> 2. Set the default Teams meeting policy so that "Who can bypass the lobby" is "Everyone" for our meetings (or tell us the supported alternative). Many attendees are external and are currently stuck in the lobby.
> 3. If a Graph connection is needed, approve an app registration with delegated `OnlineMeetings.ReadWrite`.
> 4. Confirm external guests can receive and accept invites sent from Randy's calendar.

---

## 6. Test checklist
- [ ] Add yourself plus one personal (non-tulane.edu) email to `Members` for one body.
- [ ] Run the flow manually. Confirm the meeting date matches the rule.
- [ ] Join with the personal email in a private browser window. Confirm no lobby wait.
- [ ] Untick Active for a member, rerun, confirm they are not invited.
- [ ] Break the flow on purpose and confirm the failure email arrives.
