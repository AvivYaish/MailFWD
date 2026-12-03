# Mail Tools

## MailFWD

Forward unread mail and recently sent emails while retaining original subject, content, and all reply-to and cc addresses.

Usage: `python MailFWD.py --from from@example.com --to to@example.com`

- Compatible with a variety of services, including any Outlook account that supports Thunderbird, ***even if forwarding is disabled at the organization level!***
- Can also optionally pass a starting time to forward all messages received later, even if already read.
- Only requires logging-in to the `from` account, and supports securely storing the password locally.
- Set `provider` in `MailDAT.json` to `google`, `microsoft`, or `password` for custom IMAP/SMTP servers.
- Password and Google sign-in require `keyring`, and Google's OAuth also requires `google-auth-oauthlib`.
- Custom IMAP servers need UIDPLUS for archive cleanup.
- Use `--sent NAME` if MailFWD cannot find the Sent folder.

## MailSND

Allow an email to relay messages on behalf of authorized users with the relay email's address in the `From` field.

Usage:
- `python MailSND.py --relay relay@example.com --from sender@example.com`
- Then, create a `MailSND` folder in the relay's mailbox.
- Then, send an email from sender@example.com to relay+MailSND@example.com with `[nonce, "To addresses", "Cc addresses", "Bcc addresses"]` as the first line, followed by a blank line and content.
- All addresses are comma-separated, and `nonce` should be incremented by 1 for each new MailSND message starting from 0, to prevent replay attacks.
- Example:
  > From: sender@example.com  
  > To: relay+MailSND@example.com  
  > Subject: Friday meeting  
  > [7, "one@example.com, two@example.com", "alpha@example.com, beta@example.com", "unum@example.com, duo@example.com"]  
  >   
  > Can't wait for our meeting!
  
  Sending the above will result in the relay address sending the following:
  > From: relay@example.com  
  > To: one@example.com, two@example.com  
  > Cc: alpha@example.com, beta@example.com  
  > Subject: Friday meeting  
  > Can't wait for our meeting!
- If useful, here's an espanso match to automate writing the first line with the latest nonce:
  ```yaml
    - trigger: ":SND"
      replace: "{{output}}\n\n"
      vars:
        - name: output
          type: script
          params:
            args: [python, -c,'import json, subprocess, sys; print("\n".join(json.dumps([nonce, "", "", email]) for email, nonce in json.loads(subprocess.check_output([sys.executable, *sys.argv[1:]]))["next_nonces"].items()))', 'MailSND.py', --verbose, --relay, relay@example.com, --from, sender@example.com]
  ```

## MailICS

Usage: `python MailICS.py --from you@example.com --output cal.ics`

- Maintain a local .ics calendar from calendar data and attachments embedded in incoming and outgoing emails.
- Thunderbird auto-sync: in `New Calendar` > `On the Network`, set `file:///path/cal.ics` and `Read Only`.
- Allows synchronizing Proton Calendars!
