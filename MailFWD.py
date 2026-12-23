"""Forward unread Inbox messages and new messages sent from --from to each --to address.
Sent mail includes messages from aliases mapped to --from in MailDAT.json.
Sent messages keep their Subject, To and Cc, and destinations already in To, Cc or Bcc are skipped.
Saves sent forwards in MailFWD or in a folder set via: --folder NAME
To select read messages sent/received after some time, use unnamed last argument: YYYYMMDDHHMM.
Install: python -m pip install --user imapclient msal-extensions keyring google-auth-oauthlib
Configure Google OAuth or password-based IMAP/SMTP accounts under "accounts" in MailDAT.json, including imap_ca_pem or smtp_ca_pem if needed."""
import _winapi, argparse, base64, contextlib, copy, functools, hashlib, json, os, re, smtplib, ssl, sys, time
from datetime import datetime, timedelta, timezone
from email import parser as email_parser, policy, utils
from getpass import getpass
from itertools import chain
from pathlib import Path
import msal
from imapclient import IMAPClient, util as imap_util
from msal_extensions.windows import WindowsDataProtectionAgent

CLIENT_ID = "9e5f94bc-e8a4-4e73-b8be-63364c29d753"  # Thunderbird ID
ROOT = Path.home() / ".local" / "state" / "MailFWDSNDICS"
STATE = ROOT / "MailDAT.json"
SENT_START = datetime.fromtimestamp(int(Path(__file__).stat().st_mtime), timezone.utc)
FORWARD_ID = re.compile(r"<[0-9]+\.[0-9]+\.[0-9]+\.MailFWD\.[0-9a-f]{16}@[^@<>\s]+>", re.I)
SCOPE = ["https://outlook.office.com/IMAP.AccessAsUser.All", "https://outlook.office.com/SMTP.Send"]
PROVIDER_HOSTS = {"microsoft": ("outlook.office365.com", "smtp.office365.com"), "google": ("imap.gmail.com", "smtp.gmail.com"), "password": (None, None)}
PROTOCOL_DEFAULTS = {"imap": ("ssl", 993, 143), "smtp": ("starttls", 465, 587)}
BAD_DATA = (ArithmeticError, AssertionError, AttributeError, LookupError, RecursionError, TypeError, ValueError)  # Raised by parsers on malformed mail.

# Shared by MailFWD, MailSND and MailICS

def reject(condition, message="Invalid mail request.", error=ValueError):
  if condition: raise error(message)

@contextlib.contextmanager
def skip_invalid(label):
  try:
    yield
  except BAD_DATA as error:
    print(f"Skipped {label}: {error}", file=sys.stderr, flush=True)

def run_cli(main):
  try:
    main()
  except KeyboardInterrupt:
    raise SystemExit("Stopped.")
  except Exception as error:
    raise SystemExit(str(error) if type(error) in (RuntimeError, ValueError) else f"{type(error).__name__}: {error}")

def cli_parser(description, mailbox=True, folder=None):
  """Build the shared options. folder is (default name, purpose) for scripts that archive what they send."""
  parser = argparse.ArgumentParser(description=description, formatter_class=argparse.RawDescriptionHelpFormatter)
  parser.add_argument("--config", type=Path, default=STATE, metavar="FILE", help="account settings and state (default: %(default)s)")
  parser.add_argument("--login", nargs="?", const=True, metavar="AUTHORITY", help="sign in again, optionally using this Microsoft authority")
  if mailbox:
    parser.add_argument("--from", dest="account", required=True, type=valid_address, metavar="ADDRESS")
    parser.add_argument("--sent", metavar="NAME", help="Sent folder if automatic discovery fails")
  if folder:
    parser.add_argument("--folder", default=folder[0], metavar="NAME", help=f"{folder[1]} (default: %(default)s)")
    parser.add_argument("--verbose", action="store_true")
  return parser

@contextlib.contextmanager
def sync_lock():
  """Exclude concurrent runs by opening the lock file without sharing."""
  path = ROOT / "tmp" / ".sync.lock"
  path.parent.mkdir(parents=True, exist_ok=True)
  try:
    handle = _winapi.CreateFile(str(path), 0xC0000000, 0, 0, 4, 0x80, 0)
  except PermissionError:
    raise RuntimeError(f"Another mail script is running, or {path} is not writable.") from None
  try:
    yield
  finally:
    _winapi.CloseHandle(handle)

def write_atomic(target, data):
  target.parent.mkdir(parents=True, exist_ok=True)
  temporary = target.with_name(target.name + ".tmp")
  with temporary.open("wb") as stream:
    stream.write(data)
    stream.flush()
    os.fsync(stream.fileno())
  temporary.replace(target)

class State(dict):
  """MailDAT.json: account settings, saved sign-ins and forwarding progress."""
  def __init__(self, path):
    self.path = path.resolve()
    data = json.loads(self.path.read_bytes()) if self.path.exists() else {}
    reject(not isinstance(data, dict), "The config must be a JSON object.")
    super().__init__(data)
    self.saved = json.dumps(self)

  def save(self):
    if (data := json.dumps(self)) != self.saved:
      write_atomic(self.path, data.encode())
      self.saved = data

def valid_address(value):
  reject(not isinstance(value, str) or not value.isascii() or not value.isprintable() or not re.fullmatch(r"[^\s@<>,;]+@[^\s@<>,;]+", value),
         f"Invalid email address: {value!r}")
  return value

def address_key(value, fold_local=False):
  local, domain = value.rsplit("@", 1)
  return f"{local.lower() if fold_local else local}@{domain.lower()}"

def account_key(settings):
  """Return the address comparison of this account's provider. Only custom servers may distinguish local-part case."""
  return functools.partial(address_key, fold_local=settings["provider"] != "password")

def configured_account(account, state, forwarding=False):
  account, invalid = address_key(account), f"Invalid config for {account}."
  reject(not isinstance(profiles := state.get("accounts", {}), dict), "Config accounts must be an object.")
  reject(not isinstance(aliases := state.get("aliases", {}), dict) or any(not isinstance(value, str) for value in aliases.values()), "Config aliases must map addresses to addresses.")
  profile = profiles.get(account, profiles.get(account.lower(), {}))
  provider = profile.get("provider", "microsoft") if isinstance(profile, dict) else None
  reject(not isinstance(provider, str) or provider not in PROVIDER_HOSTS, invalid)
  custom = provider == "password"
  reject(account not in profiles if custom else any(key.startswith(("imap_", "smtp_")) for key in profile), invalid)
  account = address_key(account, not custom)
  # MailFWD uses aliases to recognize sent messages and signs in as --from.
  user = profile.get("user", aliases.get(account, account) if provider == "microsoft" and not forwarding else account)
  reject(not isinstance(user, str) or not user or not user.isascii() or not user.isprintable(), invalid)
  settings = {**profile, "provider": provider, "user": user if custom else valid_address(user).lower(), "account": account,
              "request_address": valid_address(profile.get("request_address", account.replace("@", "+MailSND@")))}
  for (protocol, (tls, ssl_port, starttls_port)), host in zip(PROTOCOL_DEFAULTS.items(), PROVIDER_HOSTS[provider]):
    host, tls = settings.setdefault(f"{protocol}_host", host), settings.setdefault(f"{protocol}_tls", tls)
    port = settings.setdefault(f"{protocol}_port", ssl_port if tls == "ssl" else starttls_port)
    reject(not isinstance(host, str) or not re.fullmatch(r"[A-Za-z0-9.-]+", host) or tls not in ("ssl", "starttls") or type(port) is not int or not 1 <= port <= 65535, invalid)
  return settings

def _microsoft_token(settings, state, login):
  user = settings["user"]
  authority = login if login and login is not True else state.get("authorities", {}).get(user)
  reject(not authority, "Use --login AUTHORITY.")
  cache, protection = msal.SerializableTokenCache(), WindowsDataProtectionAgent()
  if "login" in state:
    cache.deserialize(protection.unprotect(base64.b64decode(state["login"], validate=True)))
  try:
    app = msal.PublicClientApplication(CLIENT_ID, token_cache=cache, authority=authority)
    accounts = app.get_accounts(username=user) if login is None else ()
    result = accounts and app.acquire_token_silent(SCOPE, account=accounts[0]) or {}
    if "access_token" not in result:
      reject("user_code" not in (flow := app.initiate_device_flow(scopes=SCOPE)), "Device sign-in unavailable.")
      print(flow["message"], file=sys.stderr, flush=True)
      result = app.acquire_token_by_device_flow(flow)
      reject("access_token" not in result or result.get("id_token_claims", {}).get("preferred_username", "").lower() != user, "Sign-in was refused or used another account.")
    state.setdefault("authorities", {})[user] = authority
    return result["access_token"]
  finally:
    if cache.has_state_changed:  # Persist refreshed or revoked tokens even after a failure.
      state["login"] = base64.b64encode(protection.protect(cache.serialize())).decode("ascii")
    state.save()

def _google_token(settings, state, login, vault):
  from google.auth.transport.requests import Request
  from google.oauth2.credentials import Credentials
  from google_auth_oauthlib.flow import InstalledAppFlow
  user, service = settings["user"], "MailSND/google"
  client = json.loads((state.path.parent / settings.get("client_file", "google-client.json")).read_text(encoding="utf-8")).get("installed", {})
  reject(client.get("auth_uri") != "https://accounts.google.com/o/oauth2/auth" or client.get("token_uri") != "https://oauth2.googleapis.com/token" or
         not client.get("client_id") or not client.get("client_secret"), "Use a downloaded Google Desktop app client file.")
  name, scopes = json.dumps([user, client["client_id"]]), ["https://mail.google.com/"]
  saved = vault.get_password(service, name) if login is None else None
  credentials = Credentials.from_authorized_user_info(json.loads(saved), scopes) if saved else None
  reject(credentials and credentials.client_id != client["client_id"], "The saved Google token belongs to another client.")
  if credentials and credentials.expired and credentials.refresh_token:
    credentials.refresh(Request())
  if not credentials or not credentials.valid:
    flow = InstalledAppFlow.from_client_config({"installed": client}, scopes, autogenerate_code_verifier=True)
    flow.fetch_token = functools.partial(flow.fetch_token, timeout=60)
    credentials = flow.run_local_server(host="127.0.0.1", port=0, timeout_seconds=180, login_hint=user, prompt="consent")
  reject(not credentials.refresh_token, "Google did not provide a refresh token.")
  vault.set_password(service, name, credentials.to_json())
  return credentials.token

def _mail_password(settings, login, vault):
  user, service = settings["user"], "MailSND/password"
  name = json.dumps([user, *(settings[f"{protocol}_{field}"] for protocol in PROTOCOL_DEFAULTS for field in ("host", "port", "tls"))])
  if login is not None or not (password := vault.get_password(service, name)):
    password = getpass(f"Mail password for {user} ({settings['imap_host']}, {settings['smtp_host']}): ")
    reject(not password, "A mail password is required.")
    vault.set_password(service, name, password)
  return password

def account_credentials(settings, state, login=None):
  """Return an access token or password. Library errors may quote secrets, so show only their type."""
  try:
    if settings["provider"] == "microsoft": return _microsoft_token(settings, state, login)
    from keyring.backends.Windows import WinVaultKeyring
    if settings["provider"] == "google": return _google_token(settings, state, login, WinVaultKeyring())
    return _mail_password(settings, login, WinVaultKeyring())
  except Exception as error:
    reason = error if type(error) is ValueError else f"{type(error).__name__}. Check the config or use --login."
    raise RuntimeError(f"Sign-in failed for {settings['user']}: {reason}") from None

def _tls(settings, protocol, cafile=None):
  """Verify against the system store, or only against cafile or the account's pinned <protocol>_ca_pem."""
  return ssl.create_default_context(cafile=cafile, cadata=None if cafile else settings.get(f"{protocol}_ca_pem"))

@contextlib.contextmanager
def imap_session(settings, secret, cafile=None):
  tls = _tls(settings, "imap", cafile)
  implicit = settings["imap_tls"] == "ssl"
  with IMAPClient(settings["imap_host"], port=settings["imap_port"], ssl=implicit, ssl_context=tls, timeout=60) as source:
    if not implicit: source.starttls(tls)
    (source.login if settings["provider"] == "password" else source.oauth2_login)(settings["user"], secret)
    yield source

@contextlib.contextmanager
def smtp_session(settings, secret):
  tls, implicit, user = _tls(settings, "smtp"), settings["smtp_tls"] == "ssl", settings["user"]
  connect = functools.partial(smtplib.SMTP_SSL, context=tls) if implicit else smtplib.SMTP
  with connect(settings["smtp_host"], settings["smtp_port"], timeout=60) as smtp:
    if not implicit: smtp.starttls(context=tls)
    smtp.ehlo()
    if settings["provider"] == "password":
      smtp.login(user, secret)
    else:
      smtp.auth("XOAUTH2", lambda challenge=None: f"user={user}\x01auth=Bearer {secret}\x01\x01" if challenge is None else "")
    yield smtp

def resolve_sent(source, folder=None):
  sent = folder or source.find_special_folder(br"\Sent")
  reject(not sent or sent.casefold() == "inbox", "Specify the Sent folder with --sent.")
  return sent

def fetch_message(source, uid, *fields):
  return source.fetch([uid], ["BODY.PEEK[]", *fields]).get(uid, {})

parse_message = email_parser.BytesParser(policy=policy.default).parsebytes

def addresses(message, *fields):
  values = chain.from_iterable(message.get_all(field, ()) for field in fields)
  return [(name, address) for name, address in utils.getaddresses(values) if address]

def mime_parts(message):
  yield message
  if message.get_content_maintype() == "multipart":  # Keep message/rfc822 attachments opaque.
    yield from chain.from_iterable(map(mime_parts, message.iter_parts()))

# Forwarding

def _id_tag(folder):
  return "MailFWD." + hashlib.sha256(folder.encode("utf-8")).hexdigest()[:16]

def prepare_forward(message, account, recipient, folder="MailFWD", *, outgoing=False):
  message = copy.deepcopy(message)
  one_line = lambda value: " ".join(str(value).splitlines())
  authors = addresses(message, "From") or addresses(message, "Sender")
  author = ", ".join(f"{name} ({address})" if name else address for name, address in authors) or "Source mail"
  reply = addresses(message, "Reply-To") or authors
  message_id, keep = one_line(message.get("Message-ID", "")), {"mime-version", "subject"}
  headers = {"From": utils.formataddr((f"{one_line(author)} via MailFWD", account))}
  if outgoing:
    keep |= {"to", "cc"}
  else:
    excluded, cc = {account.lower(), recipient.lower(), *(address.lower() for _, address in reply)}, {}
    for name, address in addresses(message, "To", "Cc"):
      if address.lower() not in excluded: cc.setdefault(address.lower(), utils.formataddr((name, address)))
    headers |= {"To": recipient, "Cc": ", ".join(cc.values())}
  headers |= {"Date": utils.formatdate(localtime=True), "Message-ID": utils.make_msgid(_id_tag(folder), domain=account.rsplit("@", 1)[1].lower()),
              "Reply-To": ", ".join(map(utils.formataddr, reply)), "In-Reply-To": message_id,
              "References": one_line(f"{message.get('References', message.get('In-Reply-To', ''))} {message_id}").strip()}
  for name in {name.lower() for name in message.keys()} - keep:
    if not name.startswith("content-"): del message[name]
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

def _select_valid(source, folder, validity):
  reject((status := source.select_folder(folder))[b"UIDVALIDITY"] != validity, f"{folder} changed during forwarding. Run MailFWD again.", RuntimeError)
  return status

def _find_copies(source, criteria, accept_id):
  """Map UIDs to accepted Message-IDs in the selected folder."""
  return {uid: message_id for batch in imap_util.chunk(source.search(["UNDELETED", *criteria]), 250)
          for uid, data in source.fetch(batch, ["ENVELOPE"]).items()
          if (envelope := data.get(b"ENVELOPE")) and accept_id(message_id := (envelope.message_id or b"").strip())}

def _file_copies(source, copies, folder, gmail, archived=()):
  """File one Sent copy of each unarchived message, then remove the others. Gmail only needs a label."""
  unique = {message_id: uid for uid, message_id in reversed(copies.items()) if message_id not in archived}
  moves, can_move = sorted(unique.values()), source.has_capability("MOVE")
  for batch in imap_util.chunk(moves, 250):
    if gmail: source.add_gmail_labels(batch, [folder], silent=True)
    elif can_move: source.move(batch, folder)
    else: source.copy(batch, folder)
  extra = [] if gmail else sorted(copies.keys() - moves if can_move else copies)
  for batch in imap_util.chunk(extra, 250):
    source.delete_messages(batch, silent=True)
    source.uid_expunge(batch)

def _file_previous(source, sent, folder, account, gmail):
  """File late copies from earlier runs and select Sent again for a fresh UID snapshot."""
  suffix = f".{_id_tag(folder)}@{account.rsplit('@', 1)[1].lower()}>"
  find = functools.partial(_find_copies, source, ["FROM", account, "HEADER", "Message-ID", suffix], lambda value: value.endswith(suffix.encode("ascii")))
  validity = source.select_folder(sent)[b"UIDVALIDITY"]
  if copies := find():
    source.select_folder(folder, readonly=True)
    archived = set(find().values())
    _select_valid(source, sent, validity)
    _file_copies(source, copies, folder, gmail, archived)
  return source.select_folder(sent)

def _sent_windows(recipients, author, sent, validity, after, settings, state):
  """Return {(key, recipient): (first Sent UID, earliest time)}, either of which may be None, and the saved cursors."""
  # Keep existing Outlook cursors. UIDs on other servers or logins identify different messages.
  primary = settings["provider"] == "microsoft" and settings["user"] == author
  mailbox = author if primary else json.dumps([author, settings["provider"], settings["imap_host"].lower(), settings["imap_port"], settings["user"]])
  progress = state.setdefault("sent_progress", {}).setdefault(mailbox, {})
  progress.pop("deliveries", None)  # Per-message records from earlier versions, replaced by the cursors.
  # Each cursor is [time of the latest handled message, UIDVALIDITY, next UID]. The time takes over if the server renumbers Sent.
  cursors = progress.setdefault("cursors", {}).setdefault(sent, {})
  # A newly added destination starts with the next batch, without replaying prior batches.
  if new := recipients.keys() - cursors.keys():
    last_poll = max((uid for _, epoch, uid in cursors.values() if epoch == validity and uid is not None), default=None)
    started = SENT_START if last_poll is None else datetime.now(timezone.utc)
    cursors.update(dict.fromkeys(new, (started.timestamp(), validity, last_poll)))
  state.save()
  windows = {}
  for target in recipients.items():
    latest, epoch, first = cursors[target[0]]
    latest = datetime.fromtimestamp(latest, timezone.utc)
    windows[target] = (first, after) if epoch == validity and first is not None else (None, min(after or latest, latest))
  return windows, cursors

def _since(after):
  return ["SINCE", (after.astimezone(timezone.utc) - timedelta(days=1)).date()] if after else []

def _mail_records(source, batches):
  """Yield each batch's messages. A batch is (folder, UIDVALIDITY, UIDs, time its messages must be received after or None)."""
  for mailbox, validity, uids, after in batches:
    _select_valid(source, mailbox, validity)
    for uid in uids:
      data = fetch_message(source, uid, "INTERNALDATE", "FLAGS")
      if (raw := data.get(b"BODY[]")) is None or br"\Deleted" in data.get(b"FLAGS", ()):
        continue
      reject(not isinstance(received := data.get(b"INTERNALDATE"), datetime) or received.utcoffset() is None, "Missing received time.", RuntimeError)
      if after is not None and received <= after: continue
      message = parse_message(raw)
      with skip_invalid(f"{mailbox} {uid}"):  # One malformed header must not block all later mail.
        addresses(message, "Message-ID", "From", "Sender", "Reply-To", "To", "Cc", "Bcc")
        yield mailbox, validity, uid, raw, message, received

def _forward_mail(args, recipients, after, settings, secret, state):
  account, folder = args.account, args.folder
  reject(not folder or re.search(r"[\x00-\x1f\x7f]", folder), "Invalid folder name.")
  with imap_session(settings, secret) as source, contextlib.ExitStack() as sessions:
    source.normalise_times = False
    sent = resolve_sent(source, args.sent)
    reject(folder.casefold() in {"inbox", sent.casefold()}, "Choose an archive folder outside Inbox and Sent Items.")
    gmail = source.has_capability("X-GM-EXT-1")
    # Gmail's own SMTP service saves in its standard Sent folder.
    gmail_saves_sent = gmail and not args.sent and settings["smtp_host"].lower().rstrip(".") == "smtp.gmail.com"
    reject(not gmail and not source.has_capability("UIDPLUS"), "Safe removal of archived sent copies requires IMAP UIDPLUS.", RuntimeError)
    if folder == "MailFWD" and not source.folder_exists(folder):
      source.create_folder(folder)
    source.folder_status(folder, ["UIDVALIDITY"])  # Fail before sending if the archive is missing.
    status = _file_previous(source, sent, folder, account, gmail)
    validity, stop = status[b"UIDVALIDITY"], status.get(b"UIDNEXT") or max(source.search(["ALL"]), default=0) + 1
    author_key = account_key(settings)
    author = author_key(account)
    authors = {author} | {author_key(alias) for alias, login in state.get("aliases", {}).items() if "@" in login and "@" in alias and author_key(login) == author}
    recipients = {address_key(recipient): recipient for recipient in recipients}
    header_key = functools.partial(address_key, fold_local=len({address.lower() for address in recipients}) == len(recipients))
    windows, cursors = _sent_windows(recipients, author, sent, validity, after, settings, state)
    spans = {(first, None) for first, _ in windows.values() if first} | {(1, since) for _, since in windows.values() if since}
    uids = {uid for first, since in spans if first < stop for sender in authors
            for uid in source.search(["UID", f"{first}:{stop - 1}", "UNDELETED", *_since(since), "FROM", sender]) if first <= uid < stop}
    inbox = source.select_folder("INBOX")[b"UIDVALIDITY"], source.search(["UNDELETED", *(_since(after) or ["UNSEEN"])])
    batches = [(name, epoch, sorted(found), floor) for name, epoch, found, floor in ((sent, validity, uids, None), ("INBOX", *inbox, after)) if found]

    def advance(address, uid, received):
      latest, epoch, first = cursors[address]
      cursors[address] = max(latest, received.timestamp()), validity, max(uid + 1, first if epoch == validity and first else 0)
      state.save()

    count, pending, smtp = 0, {}, None
    try:
      for mailbox, epoch, uid, raw, original, received in _mail_records(source, batches):
        from_sent, senders = mailbox == sent, addresses(original, "From")
        own = len(senders) == 1 and "@" in senders[0][1] and author_key(senders[0][1]) in authors
        if own and FORWARD_ID.fullmatch(str(original.get("Message-ID", "")).strip()):
          continue
        targets = [] if own else list(windows)  # Own messages are forwarded from Sent, where Bcc is visible.
        if from_sent:
          addressed = {header_key(address) for _, address in addresses(original, "To", "Cc", "Bcc") if "@" in address}
          targets = [target for target, (first, since) in windows.items() if own and header_key(target[0]) not in addressed and
                     (first is not None and uid >= first or since is not None and received >= since)]
        if targets:
          smtp = smtp or sessions.enter_context(smtp_session(settings, secret))
          sent_start = _select_valid(source, sent, validity).get(b"UIDNEXT", 1)
          for address, recipient in targets:
            forward = prepare_forward(original, account, recipient, folder, outgoing=from_sent)
            smtp.sendmail(account, [recipient], data := forward.as_bytes())
            if from_sent: advance(address, uid, received)
            message_id = str(forward["Message-ID"]).encode("ascii")
            if copies := _find_copies(source, ["UID", f"{sent_start}:*"], message_id.__eq__):
              _file_copies(source, copies, folder, gmail)
            else:
              if not gmail_saves_sent: source.append(folder, data, flags=[r"\Seen"])
              if not gmail or gmail_saves_sent: pending[message_id] = sent_start
            count += 1
            if args.verbose:
              sender = " ".join(str(original.get("From", "(unknown sender)")).split())
              print(f"Forwarded {f'{sent} {uid}' if from_sent else uid}\n  Flow: {account} -> {recipient}"
                    f"\n  Received: {received.astimezone().isoformat(' ', timespec='seconds')}"
                    f"\n  From: {sender!r}\n  Subject: {str(forward['Subject'])!r}\n", flush=True)
        if from_sent:
          for address in recipients: advance(address, uid, received)
        else:
          if targets: _select_valid(source, mailbox, epoch)
          source.add_flags([uid], [r"\Seen"], silent=True)
    except Exception as error:
      raise RuntimeError(f"Forwarding failed ({type(error).__name__}). Check delivery before retrying to avoid duplicates.") from None
    first = min(pending.values()) if pending and source.select_folder(sent)[b"UIDVALIDITY"] == validity else 1
    for delay in (0, 1, 2):
      if not pending: break
      time.sleep(delay)
      copies = _find_copies(source, ["UID", f"{first}:*"], pending.__contains__)
      _file_copies(source, copies, folder, gmail, () if gmail else pending)  # Elsewhere, pending messages were archived by APPEND.
      for message_id in set(copies.values()): del pending[message_id]
    cursors.update({address: (cursors[address][0], validity, stop) for address in recipients})
    state.save()
  return count

def main(argv=None):
  parser = cli_parser(__doc__, folder=("MailFWD", "folder for sent forwards, created if missing unless renamed"))
  parser.add_argument("--to", nargs="+", required=True, metavar="ADDRESS")
  args = parser.parse_args(argv)
  after = None
  if "@" not in args.to[-1]:
    reject(not re.fullmatch(r"[0-9]{12}", value := args.to.pop()), "Use YYYYMMDDHHMM for the time.")
    after = datetime.strptime(value, "%Y%m%d%H%M").astimezone()
  reject(not (recipients := list(map(valid_address, args.to))), "--to requires a recipient before the time.")
  with sync_lock():
    settings = configured_account(args.account, state := State(args.config), forwarding=True)
    print(_forward_mail(args, recipients, after, settings, account_credentials(settings, state, args.login), state), flush=True)

if __name__ == "__main__": run_cli(main)
