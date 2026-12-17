"""Relay [nonce, To, Cc, Bcc] JSON requests through IMAP/SMTP accounts in MailDAT.json.
Create a MailSND folder in the relay mailbox and keep MailFWD.py beside this script."""
import argparse, codecs, copy, functools, itertools, json, pathlib, re, sys
from email import message as mail, policy
from email.utils import formatdate, make_msgid
from bs4 import BeautifulSoup, Comment, Doctype
import dkim
import MailFWD as base
from MailFWD import _reject_if as reject

_valid_id = re.compile(r"<[^<>\s]+>").fullmatch
_TEXT = {"text/plain", "text/html"}
_MESSAGE_HEADERS = {"from", "to", "date", "message-id", "subject"}
_tag_list = re.compile(br"\s*:\s*").split

def _headers(message, extra=()):
  headers = {}
  for field, value in message.raw_items():
    if (name := field.lower()) in extra or name == "mime-version" or name.startswith("content-"):
      reject(name in headers or (header := message.policy.header_fetch_parse(field, value)).defects)
      headers[name] = header
  return headers

def _canonical_mime(body):
  """Infer alternative -> related -> mixed, preserving the first body."""
  boundary, = re.findall(br"\A--([0-9A-Za-z'()+_,./:=?-]{1,70})[ \t]*\r?(?:\n|\Z)", body)
  parsed = base.parse_message(b'Content-Type: multipart/mixed; boundary="' + boundary + b'"\r\nMIME-Version: 1.0\r\n\r\n' + body)
  bodies, resources, files = [], [], []
  for index, part in enumerate(parsed.iter_parts()):
    kind, filename, inline = part.get_content_type(), part.get_filename(), part.get_content_disposition() != "attachment"
    if inline and filename is None and (kind in _TEXT or kind == "multipart/related" or index == 0 and kind in {"multipart/alternative", "multipart/mixed"}):
      bodies.append(part)
    elif inline and "Content-ID" in part and kind not in _TEXT and not kind.startswith(("multipart/", "message/")):
      resources.append(part)
    else:
      reject(inline and filename is None, "A later MIME child must identify an alternative, CID resource, or file.")
      files.append(part)
  ids = {str(part["Content-ID"]).strip() for part in resources}
  reject(parsed.defects or not bodies or bodies[0] is not parsed.get_payload(0) or len(ids) != len(resources) or not all(map(_valid_id, ids)))
  reject(ids and not ids.isdisjoint(str(part.get("Content-ID", "")).strip() for body in bodies for part in base.mime_parts(body)))
  root = None
  for content_type, group in (("multipart/alternative", bodies), ('multipart/related; type="multipart/alternative"', resources), ("multipart/mixed", files)):
    if group:
      child, root = root, mail.EmailMessage()
      root["MIME-Version"], root["Content-Type"] = "1.0", content_type
      root.set_payload(group if child is None else [child, *group])
  return root

_HTML_BLOCKS = {"div", "p"}
_HTML_INLINE = {"a", "b", "strong", "i", "em", "u", "s", "span", "font", "small", "code", "sub", "sup"}

def _html_nodes(nodes, *, spaces=False):
  return (node for node in nodes if (spaces or node.name is not None or isinstance(node, Comment) or node.strip()) and
          not (isinstance(node, Doctype) or node.name in {"head", "meta"} and node.parent.name in {"html", "[document]"}))

def _html_leading(node):
  while (first := next(_html_nodes(node), None)) and first.name in _HTML_BLOCKS:
    node = first
  return node, node if first is None else first

def _html_remove(node, *, required=True):
  if node.name not in _HTML_BLOCKS and node.name != "br":
    return reject(required)
  while node.parent.name in _HTML_BLOCKS and all(child is node for child in _html_nodes(node.parent)):
    node = node.parent
  node.decompose()

def _html_prefix(text, prefix=None):
  """Return (JSON text, HTML body), optionally matching a plain-text JSON line."""
  wrappers = (soup := BeautifulSoup(text, "html.parser")).find_all(("html", "head", "body"), limit=4)
  sections = {tag.name: tag for tag in wrappers}
  reject(len(sections) != len(wrappers) or prefix is not None and (not prefix.strip() or len(prefix.splitlines()) != 1))
  if head := sections.get("head"):
    reject(head.find(lambda tag: tag.name not in {"meta", "link", "title", "style"} or tag.find(True), recursive=False))
    reject(any(re.match(r"\s*\[if\b", child, re.I) if isinstance(child, Comment) else child.strip() for child in head if not child.name))
  body = sections.get("body", sections.get("html", soup))
  for child, parent in itertools.pairwise(itertools.chain((body,), body.parents)):
    reject(parent.name not in {"html", "[document]"} or any(node.name or node.strip() for node in _html_nodes(parent) if node is not child))
  node, first = _html_leading(body)
  separator = node.find(_HTML_BLOCKS | {"br"}, recursive=False)
  isolated = node.name in _HTML_BLOCKS and (not separator or separator.name == "br" and not any(_html_nodes(separator.next_siblings)))
  reject(node.has_attr("hidden") or node.find_parent(hidden=True) or not isolated and (node.name == "p" or separator is first or not separator))
  (control := soup.new_tag("span")).extend(_html_nodes(node.contents[:node.index(separator) if separator else None], spaces=True))
  text = control.get_text().strip()
  reject(len(text.splitlines()) != 1 if prefix is None else text.split() != prefix.split())
  reject(any(isinstance(tag, Comment) or tag.name and (tag.name not in _HTML_INLINE or tag.has_attr("hidden") or not tag.get_text(strip=True)) for tag in control.descendants))
  if isolated or separator.name == "br":
    _html_remove(node if isolated else separator)
  _html_remove(_html_leading(body)[1], required=not isolated)
  return text, str(soup)

def _body_parts(message):
  reject(message.get_content_disposition() == "attachment")
  del message["Content-Length"], message["Content-MD5"]
  if (kind := message.get_content_type()) in _TEXT: return ((kind, message),)
  parts = message.get_payload() if message.is_multipart() else ()
  if kind == "multipart/mixed":
    parts = [part for part in parts if part.get_content_disposition() != "attachment" and not part.get_filename()]
    reject(len(parts) != 1)
  elif kind != "multipart/alternative":
    reject(kind != "multipart/related" or not parts, "Unsupported MIME body structure.")
    parts = parts[:1] if (start := message.get_param("start")) is None else [part for part in parts if part.get("Content-ID") == start.strip()]
    reject(len(parts) != 1 or (declared := message.get_param("type")) is not None and declared.lower() != parts[0].get_content_type())
    if start is not None: message.set_param("start", start.strip())
  return itertools.chain.from_iterable(map(_body_parts, parts))

def _split_body(kind, part, body_count, prefix=None):
  reject(not re.fullmatch(r"ascii|utf-8|iso8859-\d+|cp125[0-8]", charset := codecs.lookup(part.get_content_charset("ascii")).name), "Unsupported charset. Use UTF-8.")
  content = part.get_payload(decode=True).decode(charset)
  reject(part.defects, "Malformed body encoding.")
  if kind == "text/html": return _html_prefix(content, prefix)
  line, content = content.replace("\r\n", "\n").split("\n", 1)
  # Matching HTML confirms paragraph separation if Exchange removes the plain blank.
  reject("\r" in line or not content.startswith("\n") and body_count == 1)
  return line, content.removeprefix("\n")

def compose(original, account, nonce=0, *, subject=None):
  original = copy.deepcopy(original)
  for part in base.mime_parts(original):
    reject(part.defects or len(headers := _headers(part)) != len(part) and part is not original or re.search(r"\s", part.get_boundary() or ""))
    if "content-id" in headers:
      reject(not _valid_id(content_id := str(headers["content-id"]).strip()))
      part.replace_header("Content-ID", content_id)
    if not part.is_multipart() and getattr(headers.get("content-transfer-encoding"), "cte", None) == "quoted-printable":
      part.set_payload(re.sub(r"[ \t]+(?=\r?$)", "", part.get_payload(), flags=re.MULTILINE))  # Strip RFC 2045 transport padding before decoding.
  bodies = list(_body_parts(original))
  (kind, primary), = [body for body in bodies if body[0] == "text/plain"] or bodies[:1]
  prefix, primary_content = _split_body(kind, primary, len(bodies))
  subject = original.get("Subject", "") if subject is None else subject
  reject(not isinstance(fields := json.loads(prefix), list) or len(fields) != 4, "Use [nonce, To, Cc, Bcc].")
  reject(type(fields[0]) is not int or fields[0] < 0 or nonce is not None and fields[0] != nonce, f"Expected nonce {nonce}.")
  message, recipients = mail.EmailMessage(policy=policy.SMTPUTF8.clone(refold_source="none")), {}
  for name, value in zip(("To", "Cc", "Bcc"), fields[1:]):
    reject(not isinstance(value, str) or "\r" in value or "\n" in value, "Recipients must be single-line strings.")
    reject((header := policy.default.header_factory(name, value)).defects, f"Malformed {name} field.")
    recipients.update((base.valid_address(address.addr_spec), None) for address in header.addresses)
    if name != "Bcc" and header.addresses: message[name] = str(header)
  reject(not recipients, "At least one recipient is required.")
  message["From"], message["Subject"] = account, str(subject)
  message["Date"], message["Message-ID"], message["MIME-Version"] = formatdate(localtime=True), make_msgid(), "1.0"
  alternatives = ((part, _split_body(kind, part, len(bodies), prefix)[1]) for kind, part in bodies if part is not primary)
  for part, content in itertools.chain(((primary, primary_content),), alternatives):
    del part["Content-Transfer-Encoding"]
    part.set_payload(re.sub(r"\r\n?", "\n", content).removesuffix("\n") + "\n", charset="utf-8")  # Base64 protects MIME boundaries.
  for name, value in original.items():
    if name.lower().startswith("content-"): message[name] = value
  message.set_payload(original.get_payload())
  return message, list(recipients), fields[0]

def _dkim_key(sig, name, timeout=5):
  from dns import exception, resolver as dns_resolver
  try:
    (resolver := dns_resolver.Resolver(configure=False)).nameservers = ["https://cloudflare-dns.com/dns-query"]
    answer, = resolver.resolve(name.decode("ascii"), "TXT", lifetime=timeout, search=False)
    record = b"".join(answer.strings)
  except (exception.DNSException, ValueError):
    record = b""
  reject(not record or len(record) > 8192)
  key, domain = dkim.parse_tag_value(record), sig[b"d"]
  reject(key.get(b"k", b"rsa") != b"rsa" or b"sha256" not in _tag_list(key.get(b"h", b"sha256")))
  reject({b"*", b"email"}.isdisjoint(_tag_list(key.get(b"s", b"*"))))
  reject(b"s" in _tag_list(key.get(b"t", b"")) and sig.get(b"i", b"@" + domain).rsplit(b"@", 1)[-1].lower() != domain.lower())
  key[b"s"] = b"email"  # dkimpy expects one service, after the list check above.
  return b"; ".join(name + b"=" + value for name, value in key.items())

def authenticate(raw, message, allowed, relay_address, *, provider="microsoft"):
  reject(provider not in base.PROVIDER_HOSTS, "Unknown relay account provider.")
  fold_relay = provider != "password"
  reject(len(signatures := message.get_all("DKIM-Signature", [])) > 8 or re.search(br"\r(?!\n)", raw) or any(len(str(value)) > 8192 for value in signatures))
  reject(not (_MESSAGE_HEADERS - {"subject"}).issubset(headers := _headers(message, _MESSAGE_HEADERS)))
  [sender], [recipient] = headers["from"].addresses, headers["to"].addresses
  reject(allowed is not None and base._address_key(sender.addr_spec) not in allowed)
  reject(relay_address is not None and base._address_key(recipient.addr_spec, fold_relay) != base._address_key(relay_address, fold_relay))
  reject("Cc" in message or "Bcc" in message or not _valid_id(message_id := str(headers["message-id"]).strip()))
  domain = sender.domain.lower()
  if provider == "microsoft":
    reject(len(results := message.get_all("Authentication-Results", [])) != 1 or results[0].defects or len(str(results[0])) > 8192)
    verdict = re.sub(r"\([^()\\]*\)", " ", str(results[0]))
    clauses = [" ".join(clause.lower().split()) for clause in verdict.split(";") if re.match(r"\s*dkim\b", clause, re.I)]
    reject(re.search(r'[()"\\]', verdict) or clauses != [f"dkim=pass header.d={domain}"] or not re.fullmatch(r"[a-z0-9.-]+", domain))
  try:
    verifier = dkim.DKIM(raw, minkey=1024)
    fields = [(header, dkim.parse_tag_value(header[1])) for header in verifier.headers if header[0].lower() == b"dkim-signature"]
    reject(len(fields) != len(signatures))
    (sig_header, sig), = ((header, sig) for header, sig in fields if sig.get(b"d", b"").lower() == domain.encode("ascii"))
    included = _tag_list(sig.get(b"h", b"").lower())
    unsigned = headers.keys() - {name.decode("ascii") for name in included}
    reject((unsigned if b"content-type" in included else unsigned & _MESSAGE_HEADERS) or sig.get(b"a") != b"rsa-sha256" or b"l" in sig)
    # Archived originals were verified before MOVE, so old DNS keys need not remain available.
    if provider != "microsoft" and allowed is not None:
      dkim.validate_signature_fields({k: v for k, v in sig.items() if k not in {b"t", b"x"}})
      reject(not verifier.verify_sig(sig, included, sig_header, functools.partial(_dkim_key, sig)))
  except (dkim.DKIMException, dkim.InvalidTagValueList, AssertionError, IndexError, KeyError, TypeError, UnicodeError) as error:
    raise ValueError("Malformed DKIM signature.") from error
  return message_id, message if b"content-type" in included else _canonical_mime(verifier.body)

def _next_nonce(source, folder, provider):
  reject(b"\\Answered" not in (selected := source.select_folder(folder)).get(b"PERMANENTFLAGS", ()), "The nonce folder must preserve Answered flags.")
  if (uid := max(source.search(["ANSWERED"]), default=None)) is None:
    reject(selected.get(b"EXISTS") != 0, "The nonce archive is nonempty but has no Answered request.")
    return 0
  record = base.fetch_message(source, uid, "FLAGS")
  reject((raw := record.get(b"BODY[]")) is None or b"\\Answered" not in record.get(b"FLAGS", ()), "The latest nonce record or Answered flag is missing.")
  _, mime = authenticate(raw, saved := base.parse_message(raw), None, None, provider=provider)
  return compose(mime, str(saved["To"]), None)[2] + 1

def run(settings, allowed, secret, folder="MailSND", verbose=False, *, logs=None):
  account, relay_address, provider = (settings[key] for key in ("account", "request_address", "provider"))
  with base.imap_session(settings, secret) as source:
    reject(folder.casefold() == "inbox" or not source.has_capability("MOVE"), "Require MOVE and a folder outside Inbox.")
    first_nonce = nonce = _next_nonce(source, folder, provider)
    reject(b"\\Answered" not in source.select_folder("INBOX").get(b"PERMANENTFLAGS", ()), "Inbox must preserve Answered flags.")
    if not (uids := sorted(source.search(["UNSEEN", "UNDELETED", "HEADER", "To", relay_address]))):
      return 0, nonce
    with base.smtp_session(settings, secret) as smtp:
      relay_key = base._address_key(relay_address, provider != "password")
      for uid in uids:
        if (raw := base.fetch_message(source, uid).get(b"BODY[]")) is None: continue
        try:
          headers = base.parse_message(raw)
          if all(base._address_key(address.addr_spec, provider != "password") != relay_key for field in headers.get_all("To", []) for address in field.addresses):
            continue
          source.add_flags([uid], (r"\Seen",), silent=True)
          message_id, mime = authenticate(raw, headers, allowed, None, provider=provider)
          message, recipients, _ = compose(mime, account, nonce, subject=headers.get("Subject", ""))
          body = message.as_bytes().split(b"\r\n\r\n", 1)[1]
          wire = b"".join(policy.SMTP.fold_binary(*header) for header in message.items()) + b"\r\n" + body
        except (ValueError, LookupError, RecursionError, OverflowError) as error:
          print(f"Skipped {uid}: {error}", file=sys.stderr, flush=True)
          continue
        options = ("SMTPUTF8", "BODY=8BITMIME") if not wire.isascii() else ()
        reject(options and not all(smtp.has_extn(name) for name in ("smtputf8", "8bitmime")), "SMTPUTF8 and 8BITMIME are required.", RuntimeError)
        # Reserve and verify the nonce before SMTP can accept the message.
        source.add_flags([uid], (r"\Answered",), silent=True)
        source.move([uid], folder)
        reject(_next_nonce(source, folder, provider) != nonce + 1, "Nonce was not recorded. Nothing was sent.")
        source.select_folder("INBOX")
        nonce += 1
        try:
          refused = smtp.sendmail(account, recipients, wire, mail_options=options)
        except OSError as error:
          raise RuntimeError(f"Request {message_id} failed or delivery is uncertain. Check receipt before resubmitting.") from error
        reject(refused, f"Request {message_id}: recipients refused: {', '.join(refused)}. No automatic retry.", RuntimeError)
        if verbose:
          line = f"Sent {message_id}: {message['Subject']!r}"
          if logs is None: print(line, flush=True)
          else: logs.append(line)
  return nonce - first_nonce, nonce

def main(argv=None):
  parser = argparse.ArgumentParser(description=__doc__)
  parser.add_argument("--relay", nargs="+", required=True, type=base.valid_address, metavar="ADDRESS")
  parser.add_argument("--from", dest="allowed", nargs="+", required=True, type=base.valid_address, metavar="ADDRESS", help="authorized request sender addresses")
  parser.add_argument("--login", nargs="?", const=True, metavar="AUTHORITY", help="sign in again, optionally using this Microsoft authority")
  parser.add_argument("--config", type=pathlib.Path, default=base.STATE)
  parser.add_argument("--folder", default="MailSND", help="existing verified-request/nonce folder (default: MailSND)")
  parser.add_argument("--verbose", action="store_true")
  allowed = set(map(base._address_key, (args := parser.parse_args(argv)).allowed))
  if any(not re.match(r"[^+@]{1,56}@", account) for account in args.relay):
    parser.error("--relay must be untagged, with at most 56 characters before @")
  with base._sync_lock():
    reject(not isinstance(state := base.read_config(args.config), dict), "Config accounts must be an object.")
    accounts = {(settings := base.configured_account(value, state))["account"]: settings for value in args.relay}
    count, next_nonces, logs = 0, {}, []
    try:
      for account, settings in accounts.items():
        try:
          secret = base.account_credentials(settings, state, args.login, args.config.resolve())
        except Exception:
          raise RuntimeError(f"Sign-in or secure storage failed for {account}. Check config and use --login.") from None
        sent, next_nonces[account] = run(settings, allowed, secret, args.folder, args.verbose, logs=logs)
        count += sent
    except BaseException:
      for line in logs:
        print(line, flush=True)
      raise
    if args.verbose:
      print(json.dumps({"count": count, "next_nonces": next_nonces, "logs": logs}), flush=True)
    else:
      print(count, flush=True)

if __name__ == "__main__": base.run_cli(main)
