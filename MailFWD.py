"""Forward unread Inbox messages and new messages sent from --from to each --to address.
Sent mail includes messages from aliases mapped to --from in MailDAT.json.
Sent messages keep their Subject, To and Cc, and destinations already in To, Cc or Bcc are skipped.
Saves sent forwards in MailFWD or in a folder set via: --folder NAME
To select read messages sent after some time, use unnamed last argument: YYYYMMDDHHMM
Configure Google OAuth or password-based IMAP/SMTP accounts under "accounts" in MailDAT.json.
Use --login to sign in again, or --login AUTHORITY to choose a Microsoft authority."""
import _winapi, argparse, base64, collections, contextlib, copy, functools, hashlib, json, os, re, smtplib, ssl, sys, time
from datetime import datetime, timedelta, timezone
from email import parser as email_parser, policy, utils
from getpass import getpass
from itertools import chain, takewhile
from pathlib import Path
import msal
from imapclient import IMAPClient, util as imap_util
from msal_extensions import windows

CLIENT_ID = "9e5f94bc-e8a4-4e73-b8be-63364c29d753"  # Thunderbird ID
ROOT = Path.home() / ".local" / "state" / "MailFWDSNDICS"
STATE = ROOT / "MailDAT.json"
SENT_START = datetime.fromtimestamp(int(Path(__file__).stat().st_mtime), timezone.utc)
FORWARD_ID = re.compile(r"<[0-9]+\.[0-9]+\.[0-9]+\.MailFWD\.[0-9a-f]{16}@[^@<>\s]+>", re.I)
SCOPE = ["https://outlook.office.com/IMAP.AccessAsUser.All", "https://outlook.office.com/SMTP.Send"]
PROVIDER_HOSTS = {"microsoft": ("outlook.office365.com", "smtp.office365.com"), "google": ("imap.gmail.com", "smtp.gmail.com"), "password": (None, None)}
_PROTOCOL_DEFAULTS = {"imap": ("ssl", 993, 143), "smtp": ("starttls", 465, 587)}

def _reject_if(condition, message="Invalid mail request.", error=ValueError):
  if condition: raise error(message)

def run_cli(main, errors=(RuntimeError, ValueError, IMAPClient.Error, OSError), format_error=str):
  try:
    main()
  except KeyboardInterrupt:
    print("Stopped.", file=sys.stderr)
  except errors as error:
    raise SystemExit(format_error(error))

def _sync_lock():
  # No sharing: exclude concurrent forwarding/relay runs.
  path = ROOT / "tmp" / ".sync.lock"
  path.parent.mkdir(parents=True, exist_ok=True)
  stack = contextlib.ExitStack()
  stack.callback(_winapi.CloseHandle, _winapi.CreateFile(str(path), 0xC0000000, 0, 0, 4, 0x80, 0))
  return stack

def valid_address(value):
  _reject_if(not isinstance(value, str))
  _reject_if(not value.isascii() or not value.isprintable() or not re.fullmatch(r"[^\s@<>,;]+@[^\s@<>,;]+", value), f"Invalid email address: {value!r}")
  return value

def _address_key(value, fold_local=False):
  local, domain = value.rsplit("@", 1)
  return f"{local.lower() if fold_local else local}@{domain.lower()}"

def read_config(path):
  return json.loads(path.read_bytes()) if path.exists() else {}

def write_atomic(target, data):
  temporary = target.with_name(target.name + ".tmp")
  with temporary.open("wb") as stream:
    stream.write(data)
    stream.flush()
    os.fsync(stream.fileno())
  temporary.replace(target)

def _save_state(state, target):
  target.parent.mkdir(parents=True, exist_ok=True)
  write_atomic(target, json.dumps(state).encode("utf-8"))

def configured_account(account, state, forwarding=False):
  account = _address_key(account)
  _reject_if(not isinstance(profiles := state.get("accounts", {}), dict), "Config accounts must be an object.")
  profile = profiles.get(account, profiles.get(account.lower(), {}))
  provider = profile.get("provider", "microsoft") if isinstance(profile, dict) else None
  _reject_if(not isinstance(provider, str) or provider not in PROVIDER_HOSTS)
  _reject_if(account not in profiles if provider == "password" else any(key.startswith(("imap_", "smtp_")) for key in profile))
  account = account if provider == "password" else account.lower()
  _reject_if(not isinstance(aliases := state.get("aliases", {}), dict) or any(not isinstance(value, str) for value in aliases.values()))
  # MailFWD historically uses aliases to recognize sent messages and signs in as --from.
  user = profile.get("user", aliases.get(account, account) if provider == "microsoft" and not forwarding else account)
  _reject_if(not isinstance(user, str) or not user or not user.isascii() or not user.isprintable())
  settings = dict(profile, provider=provider, user=user if provider == "password" else valid_address(user).lower(), account=account)
  for (protocol, (transport, ssl_port, starttls_port)), host in zip(_PROTOCOL_DEFAULTS.items(), PROVIDER_HOSTS[provider]):
    host, transport = settings.setdefault(f"{protocol}_host", host), settings.setdefault(f"{protocol}_tls", transport)
    port = settings.setdefault(f"{protocol}_port", ssl_port if transport == "ssl" else starttls_port)
    _reject_if(not isinstance(host, str) or not re.fullmatch(r"[A-Za-z0-9.-]+", host) or transport not in ("ssl", "starttls") or
      type(port) is not int or not 1 <= port <= 65535)
  if not forwarding:
    settings["request_address"] = valid_address(profile.get("request_address", account.replace("@", "+MailSND@")))
  return settings

def account_credentials(settings, state, login=None, config_path=None):
  provider, user = settings["provider"], settings["user"]
  if provider == "microsoft":
    authority = state.get("authorities", {}).get(user.lower()) if login is True or not login else login
    _reject_if(not authority, f"Use --login AUTHORITY for {user}.")
    cache, protection = msal.SerializableTokenCache(), windows.WindowsDataProtectionAgent()
    if "login" in state:
      serialized = protection.unprotect(base64.b64decode(state["login"], validate=True))
      _reject_if(not isinstance(json.loads(serialized), dict), "Invalid cache object.")
      cache.deserialize(serialized)
    try:
      app = msal.PublicClientApplication(CLIENT_ID, token_cache=cache, authority=authority)
      accounts = app.get_accounts(username=user)
      result = app.acquire_token_silent(SCOPE, account=accounts[0]) if accounts and not login and login != "" else None
      if not result or "access_token" not in result:
        flow = app.initiate_device_flow(scopes=SCOPE)
        _reject_if("user_code" not in flow, "Device sign-in unavailable.", RuntimeError)
        print(flow["message"], file=sys.stderr, flush=True)
        result = app.acquire_token_by_device_flow(flow)
        _reject_if("access_token" not in result or result.get("id_token_claims", {}).get("preferred_username", "").lower() != user.lower(),
                   "Sign-in failed or used another account.", RuntimeError)
      state.setdefault("authorities", {})[user.lower()] = authority
      return result["access_token"]
    finally:
      # Persist refresh/revocation changes after sign-in failure.
      if cache.has_state_changed:
        state["login"] = base64.b64encode(protection.protect(cache.serialize())).decode("ascii")
      _save_state(state, STATE if config_path is None else Path(config_path))
  from keyring.backends.Windows import WinVaultKeyring
  vault, service = WinVaultKeyring(), f"MailSND/{provider}"
  if provider == "password":
    name = json.dumps([user, *(settings[f"{protocol}_{field}"] for protocol in _PROTOCOL_DEFAULTS for field in ("host", "port", "tls"))])
    if login is not None or not (password := vault.get_password(service, name)):
      password = getpass(f"Mail password for {user} ({settings['imap_host']}, {settings['smtp_host']}): ")
      _reject_if(not password, "A mail password is required.")
      vault.set_password(service, name, password)
    return password
  from google.auth.transport.requests import Request
  from google.oauth2.credentials import Credentials
  from google_auth_oauthlib.flow import InstalledAppFlow
  client_path = Path(config_path or STATE).parent / settings.get("client_file", "google-client.json")
  registration = json.loads(client_path.read_text(encoding="utf-8")).get("installed", {})
  _reject_if(registration.get("auth_uri") != "https://accounts.google.com/o/oauth2/auth" or registration.get("token_uri") != "https://oauth2.googleapis.com/token" or
    not registration.get("client_id") or not registration.get("client_secret"), "Use a downloaded Google Desktop app client file.")
  name, scopes = json.dumps([user, registration["client_id"]]), ["https://mail.google.com/"]
  google_credentials = Credentials.from_authorized_user_info(json.loads(saved), scopes) if login is None and (saved := vault.get_password(service, name)) else None
  _reject_if(google_credentials and google_credentials.client_id != registration["client_id"], "The saved Google token belongs to another client.")
  if google_credentials and google_credentials.expired and google_credentials.refresh_token:
    google_credentials.refresh(Request())
  if not google_credentials or not google_credentials.valid:
    flow = InstalledAppFlow.from_client_config({"installed": registration}, scopes, autogenerate_code_verifier=True)
    flow.fetch_token = functools.partial(flow.fetch_token, timeout=60)
    google_credentials = flow.run_local_server(host="127.0.0.1", port=0, timeout_seconds=180, login_hint=user, prompt="consent")
  _reject_if(not google_credentials.refresh_token, "Google did not provide a refresh token.")
  vault.set_password(service, name, google_credentials.to_json())
  return google_credentials.token

@contextlib.contextmanager
def imap_session(settings, secret, cafile=None, profile_ca=False, timeout=60):
  tls = ssl.create_default_context(cafile=cafile, cadata=settings.get("imap_ca_pem") if profile_ca and cafile is None else None)
  implicit = settings["imap_tls"] == "ssl"
  with IMAPClient(settings["imap_host"], port=settings["imap_port"], ssl=implicit, ssl_context=tls, timeout=timeout) as source:
    if not implicit: source.starttls(tls)
    login = source.login if settings["provider"] == "password" else source.oauth2_login
    login(settings["user"], secret)
    yield source

def resolve_sent(source, folder=None):
  _reject_if(not (sent := folder or source.find_special_folder(br"\Sent")) or sent.casefold() == "inbox", "Specify the Sent folder with --sent.")
  return sent

@contextlib.contextmanager
def smtp_session(settings, secret):
  tls, implicit = ssl.create_default_context(), settings["smtp_tls"] == "ssl"
  connect = functools.partial(smtplib.SMTP_SSL, context=tls) if implicit else smtplib.SMTP
  with connect(settings["smtp_host"], settings["smtp_port"], timeout=60) as smtp:
    if not implicit: smtp.starttls(context=tls)
    smtp.ehlo()
    user = settings["user"]
    if settings["provider"] == "password":
      smtp.login(user, secret)
    else:
      smtp.auth("XOAUTH2", lambda challenge=None: f"user={user}\x01auth=Bearer {secret}\x01\x01" if challenge is None else "")
    yield smtp

def _id_tag(folder):
  return "MailFWD." + hashlib.sha256(folder.encode("utf-8")).hexdigest()[:16]

def _addresses(message, *fields):
  values = chain.from_iterable(message.get_all(field, ()) for field in fields)
  return [(name, address) for name, address in utils.getaddresses(values) if address]

parse_message = email_parser.BytesParser(policy=policy.default).parsebytes

def fetch_messages(source, uids, *fields):
  return source.fetch(uids, ["BODY.PEEK[]", *fields])

def fetch_message(source, uid, *fields):
  return fetch_messages(source, [uid], *fields).get(uid, {})

def mime_parts(message):
  yield message
  if message.get_content_maintype() == "multipart":  # Keep message/rfc822 attachments opaque.
    yield from chain.from_iterable(map(mime_parts, message.iter_parts()))

def prepare_forward(message, account, recipient, folder="MailFWD", *, outgoing=False):
  message = copy.deepcopy(message)
  authors = _addresses(message, "From") or _addresses(message, "Sender")
  author = ", ".join(f"{name} ({address})" if name else address for name, address in authors) or "Source mail"
  reply = _addresses(message, "Reply-To") or authors
  keep = {"mime-version", "subject", "to", "cc"} if outgoing else {"mime-version", "subject"}
  headers = {"From": utils.formataddr((" ".join(author.splitlines()) + " via MailFWD", account))}
  if not outgoing:
    cc = dict.fromkeys([account.lower(), recipient.lower(), *(address.lower() for _, address in reply)])
    for name, address in _addresses(message, "To", "Cc"):
      if cc.get(key := address.lower(), "") is not None:  # None marks an excluded address.
        cc.setdefault(key, utils.formataddr((name, address)))
    headers.update(To=recipient, Cc=", ".join(filter(None, cc.values())))
  message_id = " ".join(str(message.get("Message-ID", "")).splitlines())
  headers["Date"] = utils.formatdate(localtime=True)
  headers["Message-ID"] = utils.make_msgid(_id_tag(folder), domain=account.rsplit("@", 1)[1].lower())
  headers["Reply-To"], headers["In-Reply-To"] = ", ".join(map(utils.formataddr, reply)), message_id
  headers["References"] = " ".join(f"{message.get('References', message.get('In-Reply-To', ''))} {message_id}".splitlines()).strip()
  for name in {name for name in map(str.lower, message) if not name.startswith("content-")} - keep:
    del message[name]
  for name in filter(headers.get, headers):
    message[name] = headers[name]
  for part in message.walk():
    if part.is_multipart() or part.get("Content-Transfer-Encoding", "").lower() in ("base64", "quoted-printable"):
      continue
    if (body := part.get_payload(decode=True)) and (not body.isascii() or b"\x00" in body):
      del part["Content-Transfer-Encoding"]
      part.set_payload(base64.encodebytes(body).decode("ascii"))
      part["Content-Transfer-Encoding"] = "base64"
  message.policy = policy.SMTP.clone(cte_type="7bit")
  return message

def _select_valid(source, folder, validity, message):
  _reject_if((status := source.select_folder(folder))[b"UIDVALIDITY"] != validity, message, RuntimeError)
  return status

def _matching_copies(source, criteria, accept_id, sender=None):
  for batch in imap_util.chunk(source.search(criteria), 250):
    for uid, data in source.fetch(batch, ["ENVELOPE", "FLAGS"]).items():
      if (envelope := data.get(b"ENVELOPE")) and envelope.message_id and accept_id(message_id := envelope.message_id.strip()):
        if sender is None or len(authors := envelope.from_ or ()) == 1 and b"@".join((authors[0].mailbox or b"", authors[0].host or b"")).lower() == sender:
          yield uid, message_id, _deleted(data)

def _deleted(data):
  return any(flag.lower() == br"\deleted" for flag in data.get(b"FLAGS", ()))

def _move_sent(source, uids, folder=None, gmail=False, *, duplicates=()):
  """File Sent copies before expunging duplicates on ordinary IMAP servers."""
  for target, group in ((folder, uids), (None, () if gmail else duplicates)):
    for batch in imap_util.chunk(group, 250):
      if target is not None and gmail:
        source.add_gmail_labels(batch, [target], silent=True)
      elif target is not None and source.has_capability("MOVE"):
        source.move(batch, target)
      else:
        if target is not None:
          source.copy(batch, target)
        source.delete_messages(batch, silent=True)
        source.uid_expunge(batch)

def _file_previous(source, sent, folder, account, gmail=False):
  """File late copies and select Sent again for a fresh UID snapshot."""
  suffix = f".{_id_tag(folder)}@{account.rsplit('@', 1)[1].lower()}>"
  stamp = re.compile(rb"<\d+\.\d+\.\d+" + re.escape(suffix.encode("ascii")))
  criteria = ["FROM", account, "HEADER", "Message-ID", suffix]
  copies = functools.partial(_matching_copies, source, sender=account.lower().encode("ascii"))
  validity = source.select_folder(sent)[b"UIDVALIDITY"]
  if candidates := list(copies(criteria, stamp.fullmatch)):
    source.select_folder(folder, readonly=True)
    missing = {message_id for _, message_id, _ in candidates}
    missing.difference_update(message_id for _, message_id, _ in copies(["UNDELETED", *criteria], missing.__contains__))
    _select_valid(source, sent, validity, "Sent folder changed during filing. Run MailFWD again.")
    moves, duplicates = {}, []
    for uid, message_id, deleted in candidates:
      if message_id not in missing or message_id in moves:
        duplicates.append(uid)
      elif not deleted:
        moves[message_id] = uid
    _move_sent(source, list(moves.values()), folder, gmail, duplicates=duplicates)
  return source.select_folder(sent)

def _file_recent(source, first_uid, message_ids, folder, gmail, *, keep_one=False):
  copies = {uid: mid for uid, mid, _ in _matching_copies(source, ["UID", f"{first_uid}:*"], message_ids.__contains__)}
  uids = list(copies)
  _move_sent(source, uids[:1] if keep_one else uids, folder, gmail, duplicates=uids[1:] if keep_one else ())
  return copies.values()

def _delivery_windows(recipients, author, sent, validity, after, settings, state):
  # Keep existing Outlook cursors. UIDs on other servers or logins identify different messages.
  primary = settings["provider"] == "microsoft" and settings["user"].lower() == author
  mailbox = author if primary else json.dumps([author, settings["provider"], settings["imap_host"].lower(), settings["imap_port"], settings["user"]])
  progress = state.setdefault("sent_progress", {}).setdefault(mailbox, {})
  cursors, deliveries = progress.setdefault("cursors", {}).setdefault(sent, {}), progress.setdefault("deliveries", {})
  # A newly added destination starts with the next batch, without replaying prior batches.
  if new_addresses := recipients.keys() - cursors.keys():
    last_poll = max((uid for _, epoch, uid in cursors.values() if epoch == validity and uid is not None), default=None)
    started = (SENT_START if last_poll is None else datetime.now(timezone.utc)).timestamp()
    cursors.update(dict.fromkeys(new_addresses, (started, validity, last_poll)))
    _save_state(state, STATE)
  active_cursors = ((target, cursors[target[0]]) for target in recipients.items())
  return {target: (first, None) if after is None and saved_validity == validity and first is not None else
                  (1, after or datetime.fromtimestamp(started, timezone.utc))
          for target, (started, saved_validity, first) in active_cursors}, cursors, deliveries

def _mail_records(source, batches, after):
  for mailbox, validity, uids in batches:
    _select_valid(source, mailbox, validity, f"{mailbox} changed during forwarding.")
    for uid in uids:
      data = fetch_message(source, uid, "INTERNALDATE", "FLAGS")
      if (raw := data.get(b"BODY[]")) is None or _deleted(data):
        continue
      _reject_if(not isinstance(received := data.get(b"INTERNALDATE"), datetime) or received.utcoffset() is None, "Missing received time.", RuntimeError)
      if after is None or received > after:
        yield mailbox != "INBOX", validity, uid, raw, parse_message(raw), received

def _since(after):
  return ["SINCE", (after.astimezone(timezone.utc) - timedelta(days=1)).date()] if after is not None else []

def _forward_mail(account, recipients, token, after, verbose, folder, settings, state, *, sent_folder=None):
  _reject_if(folder is not None and (not folder or any(ord(char) < 32 or ord(char) == 127 for char in folder)), "Invalid folder name.")
  with imap_session(settings, token, profile_ca=True) as source, contextlib.ExitStack() as sessions:
    source.normalise_times = False
    sent = resolve_sent(source, sent_folder)
    folder = folder or "MailFWD"
    _reject_if(folder.casefold() in {"inbox", sent.casefold()}, "Choose an archive folder outside Inbox and Sent Items.")
    gmail = source.has_capability("X-GM-EXT-1")
    gmail_saves_sent = gmail and not sent_folder and settings["smtp_host"].lower().rstrip(".") == "smtp.gmail.com"
    _reject_if(not gmail and not source.has_capability("UIDPLUS"), "Safe removal of archived sent copies requires IMAP UIDPLUS.", RuntimeError)
    if folder == "MailFWD" and not source.folder_exists(folder):
      source.create_folder(folder)
    source.folder_status(folder, ["UIDVALIDITY"])
    status = _file_previous(source, sent, folder, account, gmail)
    stop = status[b"UIDNEXT"] if b"UIDNEXT" in status else max(source.search(["ALL"]), default=0) + 1
    validity = status[b"UIDVALIDITY"]
    author_key = _address_key if settings["provider"] == "password" else str.lower
    author = author_key(account)
    recipients = {_address_key(recipient): recipient for recipient in recipients}
    spellings = collections.Counter(map(str.lower, recipients))
    folded_destinations = {address.lower(): address for address in recipients if spellings[address.lower()] == 1}
    authors = {author} | {author_key(alias) for alias, login in state.get("aliases", {}).items()
                              if isinstance(login, str) and "@" in login and "@" in alias and author_key(login) == author}
    windows, cursors, deliveries = _delivery_windows(recipients, author, sent, validity, after, settings, state)
    searches = ((first, ["UID", f"{first}:{stop - 1}", "UNDELETED", *_since(since)]) for first, since in set(windows.values()) if first < stop)
    uids = {uid for first, criteria in searches for sender in authors
            for uid in source.search([*criteria, "FROM", sender]) if first <= uid < stop}
    inbox = ("INBOX", source.select_folder("INBOX")[b"UIDVALIDITY"], source.search(["UNDELETED", *(_since(after) or ["UNSEEN"])]))
    batches = [(name, epoch, sorted(ids)) for name, epoch, ids in ((sent, validity, uids), inbox) if ids]

    def record(key, address):
      deliveries.setdefault(address, {})[key] = True
      _save_state(state, STATE)

    count, pending, smtp = 0, {}, None
    try:
      for from_sent, folder_validity, uid, raw, original, received in _mail_records(source, batches, after):
        senders = _addresses(original, "From")
        targets, key = (() if from_sent else windows), None
        if len(senders) == 1 and "@" in senders[0][1] and author_key(senders[0][1]) in authors:
          message_id = str(original.get("Message-ID", "")).strip()
          if FORWARD_ID.fullmatch(message_id):
            continue
          key = hashlib.sha256(b"id:" + message_id.encode() if message_id else b"raw:" + raw).hexdigest()
          recipients_in_headers = _addresses(original, "To", "Cc", "Bcc")
          addressed = {folded_destinations.get(addr.lower()) or _address_key(addr) for _, addr in recipients_in_headers if "@" in addr}
          targets = []
          for (address, recipient), (first, since) in windows.items():
            if not from_sent and since is None:
              since = datetime.fromtimestamp(cursors[address][0], timezone.utc)
            if (from_sent and uid < first) or (since is not None and received < since) or key in deliveries.get(address, {}):
              continue
            if address not in addressed:
              targets.append((address, recipient))
            elif from_sent:  # Its Inbox twin can omit Bcc recipients.
              record(key, address)
        if targets:
          label = f"{sent} {uid}" if from_sent else uid
          if smtp is None:
            smtp = sessions.enter_context(smtp_session(settings, token))
          sent_start = _select_valid(source, sent, validity, "Sent folder changed during forwarding.").get(b"UIDNEXT", 1)
          for address, recipient in targets:
            forward = prepare_forward(original, account, recipient, folder, outgoing=key is not None)
            raw = forward.as_bytes()
            smtp.sendmail(account, [recipient], raw)
            if key is not None:
              record(key, address)
            message_id = str(forward["Message-ID"]).encode("ascii")
            if not _file_recent(source, sent_start, {message_id}, folder, gmail, keep_one=True):
              # Gmail's own SMTP service saves in its standard Sent folder.
              if not gmail_saves_sent:
                source.append(folder, raw, flags=[r"\Seen"])
              if not gmail or gmail_saves_sent:
                pending.setdefault(message_id, sent_start)
            count += 1
            if verbose:
              sender = " ".join(str(original.get("From", "(unknown sender)")).split())
              print(f"Forwarded {label}\n  Flow: {account} -> {recipient}"
                    f"\n  Received: {received.astimezone().isoformat(' ', timespec='seconds')}"
                    f"\n  From: {sender!r}\n  Subject: {str(forward['Subject'])!r}\n", flush=True)
        if not from_sent:
          _select_valid(source, "INBOX", folder_validity, "Inbox changed during forwarding.")
          source.add_flags([uid], [r"\Seen"], silent=True)
    except Exception:
      raise RuntimeError("Forwarding failed. Check delivery before retrying to avoid duplicates.") from None
    first_uid = next(iter(pending.values())) if pending and source.select_folder(sent)[b"UIDVALIDITY"] == validity else 1
    for delay in takewhile(lambda _: pending, (0, 1, 2)):
      if delay:
        time.sleep(delay)
      for message_id in _file_recent(source, first_uid, pending, folder if gmail else None, gmail):
        pending.pop(message_id, None)
    if after is None:
      cursors.update({address: (cursors[address][0], validity, stop) for address, _ in windows})
      _save_state(state, STATE)
  return count

def main(argv=None):
  parser = argparse.ArgumentParser(description=__doc__)
  parser.add_argument("--from", dest="account", required=True, type=valid_address, metavar="ADDRESS")
  parser.add_argument("--to", nargs="+", required=True, metavar="ADDRESS")
  parser.add_argument("--login", nargs="?", const=True, metavar="AUTHORITY")
  parser.add_argument("--sent", metavar="NAME", help="Sent folder if automatic discovery fails")
  parser.add_argument("--folder", metavar="NAME")
  parser.add_argument("--verbose", action="store_true")
  args = parser.parse_args(argv)
  after = args.to.pop() if "@" not in args.to[-1] else None
  if after is not None:
    after = datetime.strptime(after if re.fullmatch(r"[0-9]{12}", after) else "", "%Y%m%d%H%M").astimezone()
  _reject_if(not (recipients := list(map(valid_address, args.to))), "--to requires a recipient before the time.")
  with _sync_lock():
    try:
      state = read_config(STATE)
      settings = configured_account(args.account, state, forwarding=True)
      secret = account_credentials(settings, state, args.login)
    except Exception:
      raise RuntimeError("Sign-in/cache failed. Check --login and credentials.") from None
    print(_forward_mail(args.account, recipients, secret, after, args.verbose, args.folder, settings, state, sent_folder=args.sent), flush=True)

if __name__ == "__main__":
  run_cli(main, Exception, lambda exc: str(exc) if isinstance(exc, (RuntimeError, ValueError)) else f"Stopped ({type(exc).__name__}). Check settings.")
