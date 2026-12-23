"""Build a read-only .ics calendar from the invitations in Inbox and Sent.
Install: python -m pip install --user "icalendar>=7,<8"
Keep MailFWD.py beside this script.
Run: python MailICS.py --from you@example.com --output cal.ics
In Thunderbird, use New Calendar > On the Network with file:///C:/path/to/cal.ics and Read Only."""
import base64, collections, contextlib, datetime as dt, itertools, json, operator, pathlib, sys, uuid, zlib
from dateutil.rrule import rruleset, rrulestr
from icalendar import Calendar, Event, vDDDTypes as date_field
import MailFWD as base
from MailFWD import reject

RID, SYNC, LIMIT = "RECURRENCE-ID", "X-MAILICS-STATE", 100_000
Item = collections.namedtuple("Item", "rev rid future method event disinvite sender owner")  # rev is (sequence, stamp, cancelled).
in_order = operator.attrgetter("rev", "rid")

def address(value): return str(value).strip().casefold().removeprefix("mailto:")
def utc(day): return day.astimezone(dt.timezone.utc) if getattr(day, "tzinfo", None) else day
def slot(day): return utc(day).isoformat()
def latest(history, rid, future=False):
  return next((value for key, span, value in reversed(history) if not key or span and key <= rid or not future and key == rid), None)

def bounded(days):
  """Refuse a recurrence that would stall the rebuild, such as FREQ=SECONDLY in a hostile invitation."""
  for count, day in enumerate(days):
    reject(count == LIMIT, f"More than {LIMIT} recurrences.")
    yield day

def recurrence(rule, start):
  """Parse an RRULE. dateutil needs UNTIL to be zoned exactly when the start is, which not every sender honours."""
  rule, ends = rule.copy(), []
  for end in rule.get("UNTIL", ()):
    whole = end if isinstance(end, dt.datetime) else dt.datetime.combine(end, dt.time(23, 59, 59))
    if bool(whole.tzinfo) != bool(start.tzinfo): end = utc(whole.replace(tzinfo=start.tzinfo)) if start.tzinfo else utc(whole).replace(tzinfo=None)
    ends.append(end)
  if ends: rule["UNTIL"] = ends
  return rrulestr(rule.to_ical().decode(), dtstart=start)

def collect(raw):
  """Yield (sender, calendar text) for each calendar part of a message."""
  mail = base.parse_message(raw)
  sender = next((address(value) for _, value in base.addresses(mail, "From")), "")
  for part in base.mime_parts(mail):
    if part.get_content_type() in ("text/calendar", "application/ics") or (part.get_filename() or "").lower().endswith(".ics"):
      if payload := part.get_payload(decode=True): yield sender, payload.decode("utf-8-sig", "replace")

def view(points, ranges, added):
  """Resolve the master, single edits and THISANDFUTURE ranges into {recurrence slot: event}."""
  master_revision, event = points.pop("", (None, None))
  if event is None:
    detached = ranges | {rid: entry for rid, entry in points.items() if rid not in added}
    return {rid: value for rid, (rev, value) in detached.items() if not rev[2]}
  if master_revision[2]: return {}
  for day in added.values(): event.add("RDATE", day)
  overlay = {slot(day): day for day in event.exdates}  # Exclusions are dates and edits are events.
  overlay.update((rid, edit[RID].dt if rev[2] else edit) for rid, (rev, edit) in points.items() if rev[2] or rev >= master_revision or rid not in overlay)
  if ranges:
    start, rule, dates = event.start, event.get("RRULE"), event.rdates
    if isinstance(start, dt.datetime): clock = typed = lambda value: value
    else: clock, typed = lambda day: dt.datetime.combine(day, dt.time.min), dt.datetime.date
    original = rruleset()
    if rule: original.rrule(repeat := recurrence(rule, clock(start)))
    for day in (start, *(day for day, _ in dates)): original.rdate(clock(day))
    for (rid, (rev, edit)), stop in itertools.zip_longest(ranges.items(), list(ranges)[1:]):
      anchor, truncate_tail = edit[RID].dt, rev[2] and stop is None
      if not rev[2] and (rid not in overlay or rev >= master_revision and rid not in points):
        overlay[rid] = edit
      elif not truncate_tail:
        skipped = lambda day, first=clock(anchor), cancelled=rev[2]: day < first or day == first and not cancelled
        slots = ((slot(day), day) for day in map(typed, itertools.dropwhile(skipped, bounded(original))))
        available = (item for item in itertools.takewhile(lambda item: stop is None or item[0] < stop, slots) if item[0] not in overlay)
        for key, day in itertools.islice(available, None if rev[2] else 1):
          if not rev[2]:
            zone = getattr(anchor, "tzinfo", None)
            shift = (day.astimezone(zone) if zone else day) - anchor
            for field in (edit[name] for name in edit.keys() & {RID, "DTSTART", "DTEND"}):
              value = field.dt
              field.dt = (value.astimezone(zone) + shift).astimezone(value.tzinfo) if zone and value.tzinfo else value + shift
          overlay[key] = day if rev[2] else edit
  children = dict(sorted((key, value) for key, value in overlay.items() if isinstance(value, Event)))
  if ranges and truncate_tail:
    kept = [date_field((day, end) if end else day) for day, end in dates if slot(day) < rid]
    kept.extend(date_field(point[RID].dt) for key, point in children.items() if key >= rid)
    if (first := slot(start)) >= rid:
      if not kept: return children
      overlay.setdefault(first, start)
    event["RDATE"] = kept
    if (rule := event.pop("RRULE", None)) and (last := max(itertools.takewhile(lambda day: day < clock(anchor), bounded(repeat)), default=None)):
      event.add("RRULE", {key: value for key, value in rule.items() if key != "COUNT"} | {"UNTIL": [typed(utc(last))]})
  event["EXDATE"] = [date_field(day) for day in overlay.values() if not isinstance(day, Event)]
  return {"": event, **children}

def replay(uid, updates, notices, identities):
  """Apply one event's updates in order, then yield it with its attendance and proposed times."""
  opening = min((item for item in updates if item.method), key=lambda item: (bool(item.rid), item.method not in ("REQUEST", "PUBLISH"), item.rev), default=None)
  relay, owner = (opening.sender, opening.owner) if opening else ("", "")
  points, ranges, added = {}, {}, {}
  requests, permissions = [], collections.defaultdict(list)
  for item in sorted(updates, key=in_order):
    rev, rid, future, method, event, disinvite, sender, declared = item
    if owner and not method: continue
    organizer = sender == owner or declared == owner and sender in ("", relay)
    if method and not organizer and not latest(permissions.get(sender, ()), rid, future): continue
    if organizer and (disinvite or method not in ("", "CANCEL")):
      for person in set(map(address, event.attendees)): permissions[person].append((rid, future, not disinvite))
    if disinvite and (owner in identities or identities.isdisjoint(map(address, event.attendees))): continue
    if method in ("REQUEST", "CANCEL"): requests.append((rid, future, rev))
    if not rid and (rev[2] or (master := points.get("")) and any(event.get(key) != master[1].get(key) for key in ("DTSTART", "RRULE", "RDATE"))):
      points, ranges, added = {}, {}, {}
    elif future:
      ranges = {key: entry for key, entry in ranges.items() if key < rid}  # The new range follows these anchors.
      points = {key: entry for key, entry in points.items() if key < rid or key > rid and not rev[2]}
    (ranges if future else points)[rid] = rev, event
    if method == "ADD": added[rid] = event[RID].dt
  events = view(points, ranges, added)
  yield from events.values()
  notes, descriptions = {}, collections.defaultdict(dict)
  for rev, rid, _, method, event, _, sender, declared in sorted(notices, key=in_order):
    if declared != owner or (target := events.get(rid, events.get(""))) is None: continue
    seq, stamp, removed = latest(requests, rid) or (0, "", False)
    if removed or seq > rev[0]: continue
    people = {address(person): person.params for person in event.attendees}
    if method == "REPLY":
      notes.update({("Attendance", rid, person): (None, target, f"{data.get('CN', person)} - {status.replace('-', ' ').capitalize()}")
                    for person, data in people.items() if (status := data.get("PARTSTAT"))})
    elif method == "DECLINECOUNTER":
      for person in (*people, "") if len(people) == 1 else people:
        key = "Proposed times", rid, person
        if key in notes and ("DTSTART" not in event or event.start in (notes[key][0].start, target.start)): del notes[key]
    elif stamp <= rev[1] or rid not in events or target.start != event.start:
      person = sender or (next(iter(people)) if len(people) == 1 else "")
      notes["Proposed times", rid, person] = event, target, f"{people.get(person, {}).get('CN', person) or 'Attendee'} - {event.start}"
  for (heading, rid, person), (event, target, label) in sorted(notes.items(), key=operator.itemgetter(0)):
    if event is not None:
      draft = Event({field: event[field] for field in event.keys() & {"DTSTAMP", "DTSTART", "DTEND", "DURATION", "LOCATION"}})
      draft.update({"UID": f"{uuid.uuid5(uuid.NAMESPACE_URL, repr((uid, rid, person)))}@mailics", "RELATED-TO": uid, "SUMMARY": f"PROPOSED: {target.get('SUMMARY', 'Event')}",
                    "STATUS": "TENTATIVE", "TRANSP": "TRANSPARENT", "DESCRIPTION": label})
      if not {"DTEND", "DURATION"} & draft.keys() and target.duration: draft.add("DURATION", target.duration)
      yield draft
    key = rid if rid in events else ""
    descriptions[key].setdefault(heading, [heading]).append(label if key == rid else f"{rid} - {label}")
  for key, sections in descriptions.items():
    events[key].description = "\n\n".join(filter(None, [*map("\n".join, sections.values()), str(events[key].get("DESCRIPTION", ""))]))

def render(mirror, identities):
  groups, zones, identities = collections.defaultdict(lambda: ([], [])), {}, set(map(address, identities))
  for sender, raw in mirror["mail"]:
    with contextlib.suppress(*base.BAD_DATA):
      packet = Calendar.from_ical(raw)
      notice = (method := str(packet.get("METHOD", "")).upper()) in {"REPLY", "COUNTER", "DECLINECOUNTER"}
      if not notice and method not in {"", "REQUEST", "CANCEL", "PUBLISH", "ADD"}: continue
      zones.update((str(zone["TZID"]), zone) for zone in packet.walk("VTIMEZONE") if zone.get("TZID"))
      for event in packet.walk("VEVENT"):
        with contextlib.suppress(*base.BAD_DATA):
          stamp, cancelled = event.decoded("DTSTAMP", None if method else dt.datetime.min), str(event.get("STATUS", "")).upper() == "CANCELLED"
          rev = event.sequence, slot(stamp.replace(tzinfo=stamp.tzinfo or dt.timezone.utc)), method == "CANCEL" or cancelled
          if (method == "COUNTER" or not rev[2] and not notice) and not isinstance(event.start, dt.date): continue
          if method == "ADD": event[RID] = event["DTSTART"]
          instance = event.get(RID)
          uid, span = str(event["UID"]), instance.params.get("RANGE", "").upper() if instance else ""
          if uid and 0 <= rev[0] < 2**31 and span in ("", "THISANDFUTURE"):
            groups[uid][notice].append(Item(rev, slot(instance.dt) if instance else "", bool(span), method, event, method == "CANCEL" and not cancelled,
                                            sender, address(event["ORGANIZER"]) if method else ""))
  packed = base64.b64encode(zlib.compress(json.dumps(mirror, separators=(",", ":")).encode()))
  calendar = Calendar({"VERSION": "2.0", "PRODID": "-//MailICS//EN", SYNC: packed})
  calendar.subcomponents = list(zones.values())
  for uid, group in groups.items():
    with base.skip_invalid(f"event {uid}"): calendar.subcomponents.extend(replay(uid, *group, identities))
  return calendar.to_ical()

def run(args):
  output = args.output.resolve()
  if not args.output.is_absolute() and (args.output.parent == pathlib.Path() or output.parent == pathlib.Path(__file__).resolve().parent):
    output = base.ROOT / output.name
  reject(output.suffix.lower() != ".ics", "Use an .ics output path.")
  print(f"Checking Inbox and Sent for {args.account}...", flush=True)
  with base.sync_lock():
    settings = base.configured_account(args.account, state := base.State(args.config))
    account = [settings[name] for name in ("imap_host", "imap_port", "user")]
    previous, mirror = output.read_bytes() if output.exists() else None, {"account": account, "folders": {}, "mail": []}
    if previous is not None:  # Calendar properties precede the components, so the state is read without parsing them.
      lines = previous.partition(b"\r\nBEGIN:")[0].replace(b"\r\n ", b"").split(b"\r\n")
      reject((packed := next((line[len(SYNC) + 1:] for line in lines if line.startswith(SYNC.encode() + b":")), None)) is None,
             "This .ics has no MailICS sync state. Use a new --output path.")
      mirror = json.loads(zlib.decompress(base64.b64decode(packed, validate=True)))
    reject(mirror["account"] != account, "This .ics path is already assigned to another IMAP account.")
    mail, before = dict.fromkeys(map(tuple, mirror["mail"])), dict(mirror["folders"])
    cached, complete = len(mail), False
    try:
      with base.imap_session(settings, base.account_credentials(settings, state, args.login), args.cafile) as imap:
        for folder in "INBOX", base.resolve_sent(imap, args.sent):
          valid = imap.select_folder(folder, readonly=True)[b"UIDVALIDITY"]
          saved, last = mirror["folders"].get(folder, (None, 0))
          if saved != valid: last = 0
          total = len(uids := sorted(uid for uid in imap.search(["UID", f"{last + 1}:*"]) if uid > last))
          print(f"{folder}: {total} new message{'s' if total != 1 else ''}", flush=True)
          mirror["folders"][folder] = [valid, last]
          for start in range(0, total, 25):
            fetched, done = imap.fetch(batch := uids[start:start + 25], ["BODY.PEEK[]"]), start + len(batch)
            for uid in filter(fetched.__contains__, batch):
              with base.skip_invalid(f"{folder} {uid}"): mail.update(dict.fromkeys(collect(fetched[uid][b"BODY[]"])))
            mirror["folders"][folder] = [valid, batch[-1]]
            print(f"{folder}: {100 * done // total}% ({done}/{total})", end="\r" if done < total and sys.stdout and sys.stdout.isatty() else "\n", flush=True)
      complete = True
    finally:  # An interrupted run keeps the batches it fetched.
      if complete or len(mail) != cached or mirror["folders"] != before:
        print(f"New calendar parts: {len(mail) - cached}. Rebuilding calendar...", flush=True)
        mirror["mail"] = list(mail)
        data = render(mirror, (args.account, settings["user"], *args.identity))
        if changed := previous != data: base.write_atomic(output, data)
        print(f"{'Updated' if changed else 'Up to date'}: {output}")

def main(argv=None):
  parser = base.cli_parser(__doc__)
  parser.add_argument("--identity", action="append", default=[], metavar="ADDRESS", help="additional address for attendee cancellations")
  parser.add_argument("--cafile", metavar="FILE", help="CA file to trust instead of imap_ca_pem")
  parser.add_argument("--output", type=pathlib.Path, default=base.ROOT / "MailICS.ics", metavar="FILE",
                      help=f"bare filenames and relative paths resolving beside this script go in {base.ROOT} (default: %(default)s)")
  run(parser.parse_args(argv))

if __name__ == "__main__": base.run_cli(main)
