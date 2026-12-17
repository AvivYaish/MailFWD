"""Install: python -m pip install --user "icalendar>=7,<8" imapclient msal-extensions keyring google-auth-oauthlib
Configure accounts in MailDAT.json, including imap_ca_pem if needed.
Run: python MailICS.py --from you@example.com --output cal.ics (add --login to sign in again).
In Thunderbird, use New Calendar > On the Network with file:///C:/path/to/cal.ics and Read Only."""
import argparse, base64, collections, contextlib, datetime as dt, itertools, json, operator, pathlib, sys, uuid, zlib
from dateutil.rrule import rruleset, rrulestr
from icalendar import Calendar, Event, vDDDTypes as date_field
import MailFWD as base

RID, SYNC = 'RECURRENCE-ID', 'X-MAILICS-STATE'

def address(value): return str(value).strip().casefold().removeprefix('mailto:')
def utc(day): return day.astimezone(dt.timezone.utc) if getattr(day, 'tzinfo', None) else day
def slot(day): return utc(day).isoformat()
def latest(history, rid, future=False):
  return next((value for key, span, value in reversed(history) if not key or span and key <= rid or not future and key == rid), None)

def collect(raw, parts=base.mime_parts):
  sender = address((base._addresses(mail := base.parse_message(raw), 'From') or [('', '')])[0][1])
  calendars = (p for p in parts(mail) if p.get_content_type() in ('text/calendar', 'application/ics') or (p.get_filename() or '').lower().endswith('.ics'))
  yield from ((sender, payload.decode('utf-8-sig', 'replace')) for part in calendars if (payload := part.get_payload(decode=True)))

def view(points, ranges, added):
  master_revision, event = points.pop('', (None, None))
  if event is None:
    detached = ranges | {rid: entry for rid, entry in points.items() if rid not in added}
    return {rid: value for rid, (rev, value) in detached.items() if not rev[2]}
  if master_revision[2]: return {}
  for day in added.values(): event.add('RDATE', day)
  overlay = {slot(day): day for day in event.exdates}
  overlay.update((rid, edit[RID].dt if rev[2] else edit) for rid, (rev, edit) in points.items() if rev[2] or rev >= master_revision or rid not in overlay)
  if ranges:
    start, rule, dates = event.start, event.get('RRULE'), event.rdates
    identity = lambda value: value
    clock, typed = (identity, identity) if isinstance(start, dt.datetime) else (lambda day: dt.datetime.combine(day, dt.time.min), dt.datetime.date)
    original = rruleset()
    if rule: original.rrule(repeat := rrulestr(rule.to_ical().decode(), dtstart=clock(start)))
    for day, _ in itertools.chain(((start, None),), dates): original.rdate(clock(day))
    for (rid, (rev, edit)), (stop, _) in itertools.pairwise(itertools.chain(ranges.items(), [(None, None)])):
      anchor, truncate_tail = edit[RID].dt, rev[2] and stop is None
      if not rev[2] and (rid not in overlay or rev >= master_revision and rid not in points):
        overlay[rid] = edit
      elif not truncate_tail:
        slots = ((slot(day), day) for day in map(typed, original.xafter(clock(anchor), inc=rev[2])))
        available = (item for item in itertools.takewhile(lambda item: stop is None or item[0] < stop, slots) if item[0] not in overlay)
        for key, day in itertools.islice(available, None if rev[2] else 1):
          if not rev[2]:
            shift = (day.astimezone(zone) if (zone := getattr(anchor, 'tzinfo', None)) else day) - anchor
            for field in (edit[name] for name in edit.keys() & {RID, 'DTSTART', 'DTEND'}):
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
    event['RDATE'] = kept
    if (rule := event.pop('RRULE', None)) and (last := repeat.before(clock(anchor))):
      event.add('RRULE', {key: val for key, val in rule.items() if key != 'COUNT'} | {'UNTIL': [typed(utc(last))]})
  event['EXDATE'] = [date_field(day) for day in overlay.values() if not isinstance(day, Event)]
  return {'': event, **children}

def replay(uid, updates, notices, identities):
  opening_rank = lambda row: (bool(row[1]), row[3] not in ('REQUEST', 'PUBLISH'), row[0])
  relay, owner = min(filter(action_of := operator.itemgetter(3), updates), key=opening_rank, default=('', ''))[-2:]
  points, ranges, added = {}, {}, {}
  requests, permissions = [], collections.defaultdict(list)
  for rev, rid, future, action, event, disinvite, sender, declared in sorted(filter(action_of, updates) if owner else updates, key=operator.itemgetter(0, 1)):
    organizer = sender == owner or declared == owner and sender in ('', relay)
    if action and not organizer and not latest(permissions.get(sender, ()), rid, future): continue
    if organizer and (disinvite or action not in ('', 'CANCEL')):
      for person in set(map(address, event.attendees)): permissions[person].append((rid, future, not disinvite))
    if disinvite and (owner in identities or identities.isdisjoint(map(address, event.attendees))): continue
    if action in ('REQUEST', 'CANCEL'): requests.append((rid, future, rev))
    if not rid and (rev[2] or (master := points.get('')) and any(event.get(k) != master[1].get(k) for k in ('DTSTART', 'RRULE', 'RDATE'))):
      points, ranges, added = {}, {}, {}
    elif future:
      ranges = {key: entry for key, entry in ranges.items() if key < rid}  # The new range follows these anchors.
      points = {key: entry for key, entry in points.items() if key < rid or key > rid and not rev[2]}
    (ranges if future else points)[rid] = rev, event
    if action == 'ADD': added[rid] = event[RID].dt
  yield from (events := view(points, ranges, added)).values()
  notes, descriptions = {}, collections.defaultdict(dict)
  for rev, rid, _, method, event, _, sender, declared in sorted(notices, key=operator.itemgetter(0, 1)):
    if declared != owner or (target := events.get(rid, events.get(''))) is None: continue
    seq, stamp, removed = latest(requests, rid) or (0, '', False)
    if removed or seq > rev[0]: continue
    people = {address(person): person.params for person in event.attendees}
    if method == 'REPLY':
      notes.update({('Attendance', rid, person): (None, target, f'{data.get("CN", person)} - {status.replace("-", " ").capitalize()}')
                      for person, data in people.items() if (status := data.get('PARTSTAT'))})
    elif method == 'DECLINECOUNTER':
      for person in (*people, '') if len(people) == 1 else people:
        key = 'Proposed times', rid, person
        if key in notes and ('DTSTART' not in event or event.start in (notes[key][0].start, target.start)): del notes[key]
    elif stamp <= rev[1] or rid not in events or target.start != event.start:
      person = sender or (next(iter(people)) if len(people) == 1 else '')
      notes['Proposed times', rid, person] = event, target, f'{people.get(person, {}).get("CN", person) or "Attendee"} - {event.start}'
  for (heading, rid, person), (event, target, label) in sorted(notes.items()):
    key = rid if rid in events else ''
    if event is not None:
      draft = Event({field: event[field] for field in event.keys() & {'DTSTAMP', 'DTSTART', 'DTEND', 'DURATION', 'LOCATION'}})
      draft.update({'UID': f'{uuid.uuid5(uuid.NAMESPACE_URL, repr((uid, rid, person)))}@mailics', 'RELATED-TO': uid,
                    'SUMMARY': f'PROPOSED: {target.get("SUMMARY", "Event")}', 'STATUS': 'TENTATIVE', 'TRANSP': 'TRANSPARENT', 'DESCRIPTION': label})
      if not {'DTEND', 'DURATION'} & draft.keys() and target.duration: draft.add('DURATION', target.duration)
      yield draft
    descriptions[key].setdefault(heading, [heading]).append(label if key == rid else f'{rid} - {label}')
  for key, sections in descriptions.items():
    events[key].description = '\n\n'.join(filter(None, [*map('\n'.join, sections.values()), str(events[key].get('DESCRIPTION', ''))]))

def render(mail, identities=(), mirror=None):
  groups, zones, identities = collections.defaultdict(lambda: ([], [])), {}, set(map(address, identities))
  for sender, raw in mail:
    with contextlib.suppress(TypeError, ValueError):
      packet = Calendar.from_ical(raw)
      notice = (method := str(packet.get('METHOD', '')).upper()) in {'REPLY', 'COUNTER', 'DECLINECOUNTER'}
      if not notice and method not in {'', 'REQUEST', 'CANCEL', 'PUBLISH', 'ADD'}: continue
      zones.update((str(zone['TZID']), zone) for zone in packet.walk('VTIMEZONE') if zone.get('TZID'))
      for event in packet.walk('VEVENT'):
        with contextlib.suppress(AttributeError, KeyError, OverflowError, TypeError, ValueError):
          stamp, cancelled = event.decoded('DTSTAMP', None if method else dt.datetime.min), str(event.get('STATUS', '')).upper() == 'CANCELLED'
          revision = event.sequence, slot(stamp.replace(tzinfo=stamp.tzinfo or dt.timezone.utc)), method == 'CANCEL' or cancelled
          if (method == 'COUNTER' or not revision[2] and not notice) and not isinstance(event.start, dt.date): continue
          if method == 'ADD': event[RID] = event['DTSTART']
          uid, span = str(event['UID']), instance.params.get('RANGE', '').upper() if (instance := event.get(RID)) else ''
          if uid and 0 <= revision[0] < 2**31 and span in ('', 'THISANDFUTURE'):
            groups[uid][notice].append((revision, slot(instance.dt) if instance else '', bool(span), method, event,
                                        method == 'CANCEL' and not cancelled, sender, address(event['ORGANIZER']) if method else ''))
  state = {} if mirror is None else {SYNC: base64.b64encode(zlib.compress(json.dumps(mirror, separators=(',', ':')).encode()))}
  calendar = Calendar({'VERSION': '2.0', 'PRODID': '-//MailICS//EN', **state})
  calendar.subcomponents = [*zones.values(), *itertools.chain.from_iterable(replay(uid, *group, identities) for uid, group in groups.items())]
  return calendar.to_ical()

def run(args):
  output = base.ROOT / args.output if args.output.parent == pathlib.Path('.') else args.output.resolve()
  if not args.output.is_absolute() and output.parent == pathlib.Path(__file__).resolve().parent:
    output = base.ROOT / output.name
  config = (args.config or base.STATE).resolve()
  base._reject_if(output.suffix.lower() != '.ics', 'Use an .ics output path.')
  print(f'Checking Inbox and Sent for {args.account}...', flush=True)
  with base._sync_lock():
    settings = base.configured_account(args.account, state := base.read_config(config))
    account = [settings[name] for name in ('imap_host', 'imap_port', 'user')]
    previous = output.read_bytes() if output.exists() else None
    base._reject_if(previous is not None and (cache := Calendar.from_ical(previous).get(SYNC)) is None, 'This .ics has no MailICS sync state. Use a new --output path.')
    mirror = dict(account=account, folders={}, mail=[]) if previous is None else json.loads(zlib.decompress(base64.b64decode(str(cache), validate=True)))
    base._reject_if(mirror['account'] != account, 'This .ics path is already assigned to another IMAP account.')
    secret = base.account_credentials(settings, state, args.login, config)
    mail = mirror['mail'] = dict.fromkeys(map(tuple, mirror['mail']))
    cached = len(mail)
    with base.imap_session(settings, secret, cafile=args.cafile, profile_ca=True, timeout=30) as imap:
      for folder in 'INBOX', base.resolve_sent(imap, args.sent):
        valid = imap.select_folder(folder, readonly=True)[b'UIDVALIDITY']
        saved, last = mirror['folders'].get(folder, (None, 0))
        if saved != valid: last = 0
        total = len(uids := sorted(uid for uid in imap.search(['UID', f'{last + 1}:*']) if uid > last))
        print(f'{folder}: {total} new message{"s" if total != 1 else ""}', flush=True)
        for start, done in itertools.pairwise(itertools.chain(range(0, total, 25), (total,))):
          fetched = base.fetch_messages(imap, batch := uids[start:done])
          mail.update((packet, None) for uid in batch if uid in fetched for packet in collect(fetched[uid][b'BODY[]']))
          print(f'{folder}: {100 * done // total}% ({done}/{total})', end='\r' if done < total and sys.stdout.isatty() else '\n', flush=True)
        mirror['folders'][folder] = [valid, uids[-1] if uids else last]
    print(f'New calendar parts: {len(mail) - cached}. Rebuilding calendar...', flush=True)
    data = render(mail, (args.account, settings['user'], *args.identity), mirror | {'mail': list(mail)})
    if changed := previous != data: base.write_atomic(output, data)
    print(f'{"Updated" if changed else "Up to date"}: {output}')

def main(argv=None):
  parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
  parser.add_argument('--from', dest='account', required=True, type=base.valid_address)
  parser.add_argument('--config', type=pathlib.Path)
  parser.add_argument('--login', nargs='?', const=True, metavar='AUTHORITY')
  parser.add_argument('--sent')
  parser.add_argument('--identity', action='append', default=[])  # Additional address for attendee cancellations.
  parser.add_argument('--cafile')
  parser.add_argument('--output', type=pathlib.Path, default=base.ROOT / 'MailICS.ics', help=f'Bare filenames and relative paths resolving beside this script go in {base.ROOT}, while the default is %(default)s.')
  run(parser.parse_args(argv))


if __name__ == '__main__':
  main()
