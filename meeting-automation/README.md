# Meeting invite automation

1. Install once: `pip install -r requirements.txt` (needs Python 3.9+)
2. Edit `members.csv` (open in Excel). Bodies = AB, GRC, EC (comma-separated). Active = yes/no.
3. Check `rules.csv` (weekday, which week, time, time zone).
4. Preview: `python run.py`
5. Send: `python run.py --send` (sign in at the link it prints, using the account that should send the invites)

Already-sent meetings are remembered in `sent_log.json`, so rerunning won't duplicate invites.
If sign-in says admin approval is needed, ask IT to approve the Microsoft Graph CLI app, or set GRAPH_CLIENT_ID to your own app registration.
