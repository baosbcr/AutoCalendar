"""Tests: python -m unittest discover -s tests

Stdlib only, so they run anywhere the tool itself runs.
"""

from __future__ import annotations

import datetime as dt
import sys
import tempfile
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from autocalendar.ics import build_calendar, escape, fold  # noqa: E402
from autocalendar.model import Event  # noqa: E402
from autocalendar.parsing import (  # noqa: E402
    parse_date,
    parse_duration,
    parse_time,
    split_time_range,
)
from autocalendar.outlook import (  # noqa: E402
    TEST_CATEGORY,
    TEST_MARKER,
    shift_to_test_window,
)
from autocalendar.sync import (  # noqa: E402
    NEW,
    ORPHANED,
    UNCHANGED,
    UPDATED,
    Change,
    Plan,
    compare,
)
from autocalendar.reader import (  # noqa: E402
    default_sheet,
    find_header_row,
    list_sheets,
    normalise,
    read_events,
    split_people,
)


def write_csv(text: str) -> Path:
    handle = tempfile.NamedTemporaryFile(
        "w", suffix=".csv", delete=False, encoding="utf-8", newline=""
    )
    handle.write(text)
    handle.close()
    return Path(handle.name)


class TestParseDate(unittest.TestCase):
    def test_formats_all_land_on_the_same_day(self):
        expected = dt.date(2026, 9, 3)
        for text in [
            "2026-09-03",
            "03/09/2026",
            "3-9-2026",
            "3.9.26",
            "3 Sep 2026",
            "3. september 2026",
            "Sep 3, 2026",
            "Thu 3 Sep 2026",
            "torsdag d. 3. september 2026",
        ]:
            with self.subTest(text=text):
                self.assertEqual(parse_date(text), expected)

    def test_native_and_excel_serial_values(self):
        self.assertEqual(parse_date(dt.datetime(2026, 9, 3, 10, 0)), dt.date(2026, 9, 3))
        self.assertEqual(parse_date(dt.date(2026, 9, 3)), dt.date(2026, 9, 3))
        self.assertEqual(parse_date(46268), dt.date(2026, 9, 3))

    def test_us_style_month_first_is_tolerated(self):
        self.assertEqual(parse_date("09/25/2026"), dt.date(2026, 9, 25))

    def test_unreadable_date_raises(self):
        for text in ["TBD", "", "week 38", None]:
            with self.subTest(text=text), self.assertRaises(ValueError):
                parse_date(text)


class TestParseTime(unittest.TestCase):
    def test_formats(self):
        cases = {
            "9": dt.time(9, 0),
            "09:00": dt.time(9, 0),
            "9.30": dt.time(9, 30),
            "0900": dt.time(9, 0),
            "930": dt.time(9, 30),
            "13:45": dt.time(13, 45),
            "1:30 pm": dt.time(13, 30),
            "12:00 am": dt.time(0, 0),
            dt.time(8, 15): dt.time(8, 15),
            dt.datetime(2026, 1, 1, 8, 15): dt.time(8, 15),
            0.5: dt.time(12, 0),  # Excel time fraction
        }
        for value, expected in cases.items():
            with self.subTest(value=value):
                self.assertEqual(parse_time(value), expected)

    def test_invalid_time_raises(self):
        for value in ["25:00", "noon", ""]:
            with self.subTest(value=value), self.assertRaises(ValueError):
                parse_time(value)


class TestRangesAndDurations(unittest.TestCase):
    def test_split_time_range(self):
        self.assertEqual(split_time_range("09:00-12:00"), ("09:00", "12:00"))
        self.assertEqual(split_time_range("9 – 12"), ("9", "12"))
        self.assertEqual(split_time_range("13:00 til 16:00"), ("13:00", "16:00"))
        self.assertEqual(split_time_range("09:00"), ("09:00", None))
        self.assertEqual(split_time_range(None), ("", None))

    def test_durations(self):
        cases = {
            "90": dt.timedelta(minutes=90),
            90: dt.timedelta(minutes=90),
            "1.5h": dt.timedelta(minutes=90),
            "1h30": dt.timedelta(minutes=90),
            "1:30": dt.timedelta(minutes=90),
            "2 timer": dt.timedelta(hours=2),
            "45 min": dt.timedelta(minutes=45),
        }
        for value, expected in cases.items():
            with self.subTest(value=value):
                self.assertEqual(parse_duration(value), expected)


class TestIcsFormatting(unittest.TestCase):
    def test_escape(self):
        self.assertEqual(escape("a, b; c\\d\ne"), r"a\, b\; c\\d\ne")

    def test_fold_keeps_lines_within_75_octets(self):
        line = "DESCRIPTION:" + "æ" * 200  # two octets per character
        folded = fold(line)
        self.assertGreater(len(folded), 1)
        for part in folded:
            self.assertLessEqual(len(part.encode("utf-8")), 75)
        for part in folded[1:]:
            self.assertTrue(part.startswith(" "))
        unfolded = folded[0] + "".join(p[1:] for p in folded[1:])
        self.assertEqual(unfolded, line)

    def test_short_line_is_untouched(self):
        self.assertEqual(fold("SUMMARY:Kick-off"), ["SUMMARY:Kick-off"])


class TestCalendar(unittest.TestCase):
    def setUp(self):
        self.timed = Event(
            title="Pitch training",
            start=dt.datetime(2026, 9, 14, 16, 0),
            end=dt.datetime(2026, 9, 14, 19, 0),
            location="Skylab",
        )
        self.all_day = Event(
            title="Supervision",
            start=dt.date(2026, 9, 10),
            end=dt.date(2026, 9, 10),
        )

    def test_structure_and_crlf(self):
        text = build_calendar([self.timed])
        self.assertTrue(text.startswith("BEGIN:VCALENDAR\r\n"))
        self.assertTrue(text.endswith("END:VCALENDAR\r\n"))
        self.assertIn("BEGIN:VTIMEZONE\r\nTZID:Europe/Copenhagen", text)
        self.assertIn("DTSTART;TZID=Europe/Copenhagen:20260914T160000", text)
        self.assertIn("DTEND;TZID=Europe/Copenhagen:20260914T190000", text)
        self.assertEqual(text.count("BEGIN:VEVENT"), 1)

    def test_all_day_end_is_exclusive(self):
        text = build_calendar([self.all_day])
        self.assertIn("DTSTART;VALUE=DATE:20260910", text)
        self.assertIn("DTEND;VALUE=DATE:20260911", text)
        self.assertNotIn("VTIMEZONE", text)  # nothing timed, so none is needed

    def test_alarm_is_optional(self):
        self.assertNotIn("VALARM", build_calendar([self.timed]))
        self.assertIn("TRIGGER:-PT15M", build_calendar([self.timed], alarm_minutes=15))

    def test_uid_is_stable_for_the_same_event(self):
        again = Event(
            title="Pitch training",
            start=dt.datetime(2026, 9, 14, 16, 0),
            end=dt.datetime(2026, 9, 14, 19, 0),
            location="Skylab",
        )
        self.assertEqual(self.timed.uid(), again.uid())
        self.timed.location = "Building 101"
        self.assertNotEqual(self.timed.uid(), again.uid())

    def test_unknown_timezone_is_refused(self):
        with self.assertRaises(ValueError):
            build_calendar([self.timed], tzid="Mars/Olympus")


class TestReader(unittest.TestCase):
    def test_reads_a_sheet_with_a_title_row_and_danish_headers(self):
        path = write_csv(
            "Efterårsprogram 2026\n"
            "\n"
            "Dato,Tid,Emne,Lokale,Indhold,Underviser\n"
            "07/09/2026,09:00-12:00,Kick-off,358 Aud 060,Velkomst,Toke\n"
            "08/09/2026,13:00,Idégenerering,Skylab,Effectuation,Toke\n"
        )
        try:
            result = read_events(path)
        finally:
            path.unlink()

        self.assertEqual(result.header_row, 3)
        self.assertEqual(len(result.events), 2)
        self.assertEqual(result.mapping["title"], "Emne")
        first, second = result.events
        self.assertEqual(first.start, dt.datetime(2026, 9, 7, 9, 0))
        self.assertEqual(first.end, dt.datetime(2026, 9, 7, 12, 0))
        self.assertEqual(first.location, "358 Aud 060")
        # No end time and no duration, so the default hour applies.
        self.assertEqual(second.end - second.start, dt.timedelta(hours=1))
        # The unrecognised column is kept, labelled with its own header.
        self.assertIn("Underviser: Toke", first.description)

    def test_missing_time_columns_make_an_all_day_event(self):
        path = write_csv("Date,Subject\n2026-09-10,Supervision\n")
        try:
            result = read_events(path)
        finally:
            path.unlink()
        event = result.events[0]
        self.assertTrue(event.all_day)
        self.assertEqual(event.start, dt.date(2026, 9, 10))

    def test_session_running_past_midnight(self):
        path = write_csv("Date,Start,End,Subject\n2026-09-10,22:00,01:00,Hackathon\n")
        try:
            result = read_events(path)
        finally:
            path.unlink()
        event = result.events[0]
        self.assertEqual(event.end, dt.datetime(2026, 9, 11, 1, 0))
        self.assertTrue(result.warnings)

    def test_multi_day_all_day_event(self):
        path = write_csv(
            "Date,End date,Subject\n2026-09-10,2026-09-12,Study trip\n"
        )
        try:
            result = read_events(path)
        finally:
            path.unlink()
        event = result.events[0]
        self.assertEqual(event.start, dt.date(2026, 9, 10))
        self.assertEqual(event.end, dt.date(2026, 9, 12))

    def test_bad_rows_are_reported_not_dropped_silently(self):
        path = write_csv(
            "Date,Start,Subject\n"
            "TBD,09:00,Not scheduled yet\n"
            "2026-09-10,09:00,\n"
            "2026-09-11,09:00,Real session\n"
        )
        try:
            result = read_events(path)
        finally:
            path.unlink()
        self.assertEqual([e.title for e in result.events], ["Real session"])
        self.assertEqual(len(result.skipped), 2)
        self.assertIn("TBD", str(result.skipped[0]))

    def test_missing_required_columns_is_reported(self):
        path = write_csv("Room,Notes\nSkylab,nothing here\n")
        try:
            result = read_events(path)
        finally:
            path.unlink()
        self.assertEqual(result.events, [])
        self.assertIn("could not find", result.problems[0].message)

    def test_semicolon_separated_export(self):
        path = write_csv("Date;Start;Subject\n2026-09-10;09:00;Semikolon\n")
        try:
            result = read_events(path)
        finally:
            path.unlink()
        self.assertEqual([e.title for e in result.events], ["Semikolon"])

    def test_a_date_column_beats_a_day_column_before_it(self):
        # A review sheet with "Day 1" in a Day column and the real date next to it.
        path = write_csv("Day,Date,Time,Title\nDay 1,Mon 04 Jan 2027,07:30-08:00,Day 1\n")
        try:
            result = read_events(path)
        finally:
            path.unlink()
        self.assertEqual(result.mapping["date"], "Date")
        self.assertEqual(result.events[0].start, dt.datetime(2027, 1, 4, 7, 30))
        self.assertEqual(result.events[0].description, "")
        self.assertIn("Day", result.unused_columns)

    def test_master_sheet_columns(self):
        # Toke's master: a note in the subject header, a Tags column for the
        # filter and a Status column for his own bookkeeping.
        path = write_csv(
            "Status,Tags,Subject (link to Drag n' Drop file),Start Date,Start Time,End Time,Categories\n"
            "Added,CP,\"CP, Day 1\",2027-01-04,12:15,15:30,Placeholder\n"
        )
        try:
            result = read_events(path)
        finally:
            path.unlink()
        event = result.events[0]
        self.assertEqual(event.title, "CP, Day 1")
        self.assertEqual(event.tag, "CP")
        self.assertEqual(event.categories, ["Placeholder"])
        self.assertEqual(event.description, "")
        self.assertIn("Status", result.unused_columns)

    def test_extra_columns_can_be_dropped(self):
        path = write_csv("Date,Subject,Owner\n2026-09-10,Session,Toke\n")
        try:
            result = read_events(path, keep_extra_columns=False)
        finally:
            path.unlink()
        self.assertEqual(result.events[0].description, "")


class TestHeaderDetection(unittest.TestCase):
    def test_normalise(self):
        self.assertEqual(normalise(" Start Time "), "starttime")
        self.assertEqual(normalise("Varighed (min)"), "varighedmin")

    def test_header_row_is_found_below_a_title_block(self):
        rows = [["Programme 2026"], [], ["Date", "Subject", "Room"], ["2026-09-10"]]
        self.assertEqual(find_header_row(rows), 2)


class TestExampleSheet(unittest.TestCase):
    """The shipped example should keep converting cleanly."""

    def test_example_csv_round_trip(self):
        example = Path(__file__).parent.parent / "examples" / "programme_autumn2026.csv"
        if not example.exists():  # generated on demand
            self.skipTest("run examples/make_example_sheet.py first")
        result = read_events(example)
        self.assertEqual(len(result.events), 7)
        self.assertEqual(len(result.skipped), 1)  # the "TBD" row
        text = build_calendar(result.events, calendar_name="Example")
        self.assertEqual(text.count("BEGIN:VEVENT"), 7)


class TestFormattedDescription(unittest.TestCase):
    def test_excel_formatting_becomes_html(self):
        # openpyxl cannot read back the formatted cells it writes itself (Excel's
        # own files read fine), so the formatted cell is built directly here.
        from openpyxl.cell.rich_text import CellRichText, TextBlock
        from openpyxl.cell.text import InlineFont

        from autocalendar.formatting import from_rich_cell, runs_html, runs_of, strip_runs

        cell = from_rich_cell(CellRichText(
            TextBlock(InlineFont(b=True), "Parking"),
            "\nSee https://maps.example.com/x. A < B\tend\n",
        ))
        self.assertEqual(cell.strip(), "Parking\nSee https://maps.example.com/x. A < B\tend")
        html = runs_html(strip_runs(runs_of(cell)))
        self.assertEqual(
            html,
            '<b>Parking</b><br>See <a href="https://maps.example.com/x">https://maps.example.com/x</a>.'
            " A &lt; B&nbsp;&nbsp;&nbsp;&nbsp;end",
        )

    def test_the_html_goes_into_x_alt_desc(self):
        event = Event("Finals", dt.datetime(2027, 1, 22, 8, 30), dt.datetime(2027, 1, 22, 13),
                      description="Parking", description_html="<html><b>Parking</b></html>")
        text = build_calendar([event])
        self.assertIn("DESCRIPTION:Parking\r\n", text)
        self.assertIn("X-ALT-DESC;FMTTYPE=text/html:<html><b>Parking</b></html>", text)

    def test_a_plain_csv_still_gets_clickable_links(self):
        path = write_csv("Date,Subject,Description\n2026-09-10,Session,Map: https://example.com\n")
        try:
            event = read_events(path).events[0]
        finally:
            path.unlink()
        self.assertIn('Map: <a href="https://example.com">', event.description_html)


class TestAttendeeColumns(unittest.TestCase):
    def test_semicolons_win_over_commas(self):
        # a display name may legitimately contain a comma
        self.assertEqual(
            split_people("Nielsen, Jan; Hansen, Ole"), ["Nielsen, Jan", "Hansen, Ole"]
        )

    def test_commas_split_when_there_is_no_semicolon(self):
        self.assertEqual(
            split_people("a@dtu.dk, b@dtu.dk"), ["a@dtu.dk", "b@dtu.dk"]
        )

    def test_blank_gives_nothing(self):
        self.assertEqual(split_people(""), [])
        self.assertEqual(split_people("   "), [])

    def test_reads_attendees_from_a_sheet(self):
        path = write_csv(
            "Date,Time,Subject,Attendees,Optional,Calendar\n"
            "2026-09-07,09:00,Kick-off,a@dtu.dk; b@dtu.dk,c@dtu.dk,Teaching\n"
        )
        event = read_events(path).events[0]
        self.assertEqual(event.required, ["a@dtu.dk", "b@dtu.dk"])
        self.assertEqual(event.optional, ["c@dtu.dk"])
        self.assertEqual(event.calendar, "Teaching")
        self.assertTrue(event.has_attendees)

    def test_a_speaker_column_is_not_an_invitation_list(self):
        """A column of names must never become a list of people to email."""
        path = write_csv(
            "Date,Time,Subject,Speaker,Underviser\n"
            "2026-09-07,09:00,Lecture,Jane Doe,Toke\n"
        )
        event = read_events(path).events[0]
        self.assertEqual(event.required, [])
        self.assertFalse(event.has_attendees)
        self.assertIn("Speaker: Jane Doe", event.description)


class TestTestWindow(unittest.TestCase):
    def setUp(self):
        self.events = [
            Event(
                title="First",
                start=dt.datetime(2026, 8, 3, 9, 0),
                end=dt.datetime(2026, 8, 3, 10, 0),
            ),
            Event(
                title="Third day",
                start=dt.datetime(2026, 8, 5, 14, 30),
                end=dt.datetime(2026, 8, 5, 15, 0),
            ),
        ]

    def test_shape_is_preserved(self):
        shifted = shift_to_test_window(self.events)
        gap = shifted[1].start - shifted[0].start
        self.assertEqual(gap, dt.timedelta(days=2, hours=5, minutes=30))

    def test_lands_far_from_any_real_calendar(self):
        for event in shift_to_test_window(self.events):
            self.assertEqual(event.start.year, 2099)

    def test_everything_is_tagged_both_ways(self):
        for event in shift_to_test_window(self.events):
            self.assertIn(TEST_CATEGORY, event.categories)
            self.assertTrue(event.title.startswith(TEST_MARKER))

    def test_weekdays_are_preserved(self):
        """A Monday session must not land on a Sunday."""
        for original, shifted in zip(self.events, shift_to_test_window(self.events)):
            self.assertEqual(original.start.weekday(), shifted.start.weekday())

    def test_times_of_day_are_preserved(self):
        for original, shifted in zip(self.events, shift_to_test_window(self.events)):
            self.assertEqual(original.start.time(), shifted.start.time())

    def test_the_originals_are_untouched(self):
        shift_to_test_window(self.events)
        self.assertEqual(self.events[0].start.year, 2026)
        self.assertEqual(self.events[0].title, "First")

    def test_empty_input(self):
        self.assertEqual(shift_to_test_window([]), [])

    def test_keep_dates_stays_put_but_is_still_purgeable(self):
        """Rehearsing on the real dates must still leave --purge-tests a way in."""
        kept = shift_to_test_window(self.events, keep_dates=True)
        for original, event in zip(self.events, kept):
            self.assertEqual(event.start, original.start)
            self.assertEqual(event.end, original.end)
            self.assertIn(TEST_CATEGORY, event.categories)
            self.assertTrue(event.title.startswith(TEST_MARKER))


class FakeRecipients:
    def __init__(self, addresses):
        self._people = [type("R", (), {"Address": a, "Name": a})() for a in addresses]

    def __iter__(self):
        return iter(self._people)

    @property
    def Count(self):
        return len(self._people)


class FakeItem:
    """Enough of an Outlook AppointmentItem for compare() to work on."""

    def __init__(self, **kw):
        self.Subject = kw.get("subject", "Kick-off")
        self.Location = kw.get("location", "Room 1")
        self.Start = kw.get("start", dt.datetime(2026, 8, 3, 9, 0))
        self.End = kw.get("end", dt.datetime(2026, 8, 3, 10, 0))
        self.Body = kw.get("body", "Opening session.")
        self.Recipients = FakeRecipients(kw.get("people", []))


class _FakeFolder:
    def __init__(self, name, items=None):
        self.Name, self.EntryID, self.StoreID = name, name, "store"
        self._items = list(items or [])
        self.Folders = []

    @property
    def Items(self):
        folder = self

        class _Items(list):
            def Restrict(self, _query):
                return list(folder._items)

        return _Items(folder._items)


class _FakeMeeting:
    """An organiser meeting. Send() queues a cancellation in the Outbox."""

    def __init__(self, n, outbox, stubborn=False):
        self.Subject = f"{TEST_MARKER} Session {n}"
        self.Categories = TEST_CATEGORY
        self.EntryID = f"m{n}"
        self._status, self._stubborn = 1, stubborn
        self.GlobalAppointmentID = f"g{n}"
        self.Recipients = FakeRecipients(["someone@example.invalid"])
        self._outbox, self.deleted, self.sends = outbox, False, 0

    @property
    def MeetingStatus(self):
        return self._status

    @MeetingStatus.setter
    def MeetingStatus(self, value):
        if not self._stubborn:  # the 2026-09-21 failure: the set is silently ignored
            self._status = value

    def Save(self):
        pass

    def Send(self):
        self.sends += 1
        kind = "Canceled" if self._status == 5 else "Request"
        self._outbox._items.append(_FakeMail(f"{kind}: {self.Subject}", self._outbox))
        self._status = 1  # like Outlook: the organiser copy never shows the cancel

    def Delete(self):
        self.deleted = True
        for folder in _FakeStore.folders:
            if self in folder._items:
                folder._items.remove(self)


class _FakeMail:
    _n = 0

    def __init__(self, subject, folder):
        self.Subject, self.Categories, self._folder = subject, "", folder
        self.MessageClass = "IPM.Schedule.Meeting." + subject.split(":")[0]
        _FakeMail._n += 1
        self.EntryID = f"x{_FakeMail._n}"
        self.deleted_unsent = False

    def Delete(self):
        if self in self._folder._items and self._folder.Name == "Outbox":
            self.deleted_unsent = True
        self._folder._items.remove(self)


class _FakeStore:
    folders: list = []

    def __init__(self, calendar, outbox, sent, name="organiser@example.invalid"):
        self.DisplayName = name
        self._root = _FakeFolder("root")
        self._root.Folders = [calendar, outbox, sent]
        self.deleted_items = None
        self._outbox = outbox
        _FakeStore.folders = [calendar, outbox, sent]

    def GetRootFolder(self):
        return self._root

    def GetDefaultFolder(self, n):
        if n == 4:
            return self._outbox
        if n == 5:
            return _FakeStore.folders[2]
        if n == 3 and getattr(self, "deleted_items", None) is not None:
            return self.deleted_items
        raise LookupError(n)


class _FakeNamespace:
    """SendAndReceive moves everything queued in the Outbox to Sent Items."""

    def __init__(self, n_meetings, stubborn=()):
        self.outbox, self.sent = _FakeFolder("Outbox"), _FakeFolder("Sent")
        self.calendar = _FakeFolder("Calendar")
        self.meetings = [_FakeMeeting(i, self.outbox, i in stubborn) for i in range(n_meetings)]
        self.calendar._items = list(self.meetings)
        self.Stores = [_FakeStore(self.calendar, self.outbox, self.sent)]
        self.sent_mail = []

    def GetItemFromID(self, entry_id, _store_id):
        for folder in _FakeStore.folders:
            for item in folder._items:
                if item.EntryID == entry_id:
                    return item
        raise LookupError(entry_id)

    def SendAndReceive(self, _show):
        for mail in list(self.outbox._items):
            self.outbox._items.remove(mail)
            mail._folder = self.sent
            self.sent._items.append(mail)
            self.sent_mail.append(mail)


class TestPurge(unittest.TestCase):
    """The 2026-09-21 bug: the purge deleted its own queued cancellations."""

    def run_purge(self, n=5):
        from autocalendar.outlook import purge_tests

        ns = _FakeNamespace(n)
        counts = purge_tests(apply=True, namespace=ns, pace=0, poll=0, outbox_timeout=1, verify_timeout=0)
        return ns, counts

    def test_every_attendee_is_told_exactly_once(self):
        ns, counts = self.run_purge()
        self.assertEqual(counts["cancelled"], 5)
        self.assertEqual([m.sends for m in ns.meetings], [1] * 5)
        self.assertEqual(len(ns.sent_mail), 5)
        self.assertFalse(any(m.deleted_unsent for m in ns.sent_mail))

    def test_everything_is_gone_afterwards(self):
        ns, counts = self.run_purge()
        self.assertEqual(counts["remaining"], 0)
        self.assertTrue(all(m.deleted for m in ns.meetings))
        self.assertEqual(ns.sent._items, [])  # the sent cancellations are tidied up too

    def test_queued_cancellations_survive_a_stuck_outbox(self):
        """Offline: the organiser copies go (as with Outlook's Send Cancellation),
        but the queued cancellations stay queued until they can leave."""
        from autocalendar.outlook import purge_tests

        ns = _FakeNamespace(3)
        ns.SendAndReceive = lambda _show: None  # offline: nothing ever leaves
        counts = purge_tests(apply=True, namespace=ns, pace=0, poll=0.01, outbox_timeout=0.05, verify_timeout=0)
        self.assertEqual(counts["outbox_stuck"], 3)
        self.assertEqual(counts["deleted"], 3)  # the three organiser copies only
        self.assertEqual(len(ns.outbox._items), 3)  # still queued, not destroyed
        self.assertTrue(all(m.Subject.startswith("Canceled") for m in ns.outbox._items))

    def test_a_cancel_that_does_not_stick_is_never_sent_or_deleted(self):
        """Never re-send an invitation, never orphan an attendee's copy."""
        from autocalendar.outlook import purge_tests

        ns = _FakeNamespace(4, stubborn={2})
        counts = purge_tests(apply=True, namespace=ns, pace=0, poll=0, outbox_timeout=1, verify_timeout=0)
        stubborn = ns.meetings[2]
        self.assertEqual(stubborn.sends, 0)
        self.assertFalse(stubborn.deleted)
        self.assertEqual(counts["cancel_failed"], 1)
        self.assertEqual(counts["cancelled"], 3)
        self.assertFalse(any(m.Subject.startswith("Request") for m in ns.sent_mail))
        self.assertEqual(counts["remaining"], 1)

    def test_it_stops_at_the_first_cancel_that_goes_out_as_an_invitation(self):
        from autocalendar.outlook import purge_tests

        ns = _FakeNamespace(5)
        first = ns.meetings[0]

        def bad_send():  # the status looked right, but Outlook sends a request
            first.sends += 1
            first._status = 1
            ns.outbox._items.append(_FakeMail(f"Request: {first.Subject}", ns.outbox))

        first.Send = bad_send
        counts = purge_tests(apply=True, namespace=ns, pace=0, poll=0, outbox_timeout=1, verify_timeout=0)
        self.assertEqual(counts["resent"], 1)
        self.assertEqual(sum(m.sends for m in ns.meetings), 1)  # nobody else was touched
        self.assertFalse(any(m.deleted for m in ns.meetings))

    def test_leftovers_in_deleted_items_are_cleared_without_mail(self):
        """An organiser copy already in Deleted Items still looks live. It must be
        deleted, and never cancelled again (that would mail the attendee twice)."""
        from autocalendar.outlook import purge_tests

        ns = _FakeNamespace(2)
        store = ns.Stores[0]
        bin_ = _FakeFolder("Deleted Items")
        store.deleted_items = bin_
        store._root.Folders.append(bin_)
        _FakeStore.folders.append(bin_)
        leftover = ns.meetings[1]
        ns.calendar._items.remove(leftover)
        bin_._items.append(leftover)
        counts = purge_tests(apply=True, namespace=ns, pace=0, poll=0, outbox_timeout=1,
                             verify_timeout=0)
        self.assertEqual(leftover.sends, 0)
        self.assertTrue(leftover.deleted)
        self.assertEqual(counts["cancelled"], 1)  # only the real calendar meeting
        self.assertEqual(counts["remaining"], 0)

    def test_mailbox_filter_leaves_other_mailboxes_alone(self):
        from autocalendar.outlook import purge_tests

        ns = _FakeNamespace(2)
        counts = purge_tests(apply=True, namespace=ns, mailbox="someone-else@example.invalid",
                             pace=0, poll=0, outbox_timeout=1, verify_timeout=0)
        self.assertEqual(counts["found"], 0)
        self.assertFalse(any(m.deleted for m in ns.meetings))


class TestAllDayWrite(unittest.TestCase):
    """A multi-day all-day event must keep its span when written to Outlook."""

    def test_inclusive_sheet_end_becomes_outlooks_exclusive_end(self):
        from autocalendar.sync import _write

        item = FakeItem()
        event = Event(
            title="Live stream",
            start=dt.date(2027, 1, 4),
            end=dt.date(2027, 1, 22),  # last day, inclusive
        )
        _write(item, event)
        self.assertTrue(item.AllDayEvent)
        self.assertEqual(item.Start, "2027-01-04")
        self.assertEqual(item.End, "2027-01-23")

    def test_single_day(self):
        from autocalendar.sync import _write

        item = FakeItem()
        day = dt.date(2027, 1, 12)
        _write(item, Event(title="Check-in", start=day, end=day))
        self.assertEqual(item.End, "2027-01-13")


def sheet_event(**kw):
    return Event(
        title=kw.get("title", "Kick-off"),
        start=kw.get("start", dt.datetime(2026, 8, 3, 9, 0)),
        end=kw.get("end", dt.datetime(2026, 8, 3, 10, 0)),
        location=kw.get("location", "Room 1"),
        description=kw.get("description", "Opening session."),
        required=kw.get("required", []),
        event_id=kw.get("event_id", "aaaa-bbbb-cccc"),
    )


class TestSyncComparison(unittest.TestCase):
    def test_identical_rows_are_unchanged(self):
        self.assertEqual(compare(sheet_event(), FakeItem()), [])

    def test_a_moved_session_is_seen(self):
        moved = sheet_event(start=dt.datetime(2026, 8, 3, 10, 0))
        self.assertIn("start", compare(moved, FakeItem()))

    def test_a_room_change_is_seen(self):
        self.assertIn("location", compare(sheet_event(location="Room 9"), FakeItem()))

    def test_an_added_attendee_is_seen(self):
        event = sheet_event(required=["a@dtu.dk"])
        self.assertIn("attendees", compare(event, FakeItem(people=[])))

    def test_an_unchanged_attendee_list_is_not_a_change(self):
        event = sheet_event(required=["a@dtu.dk"])
        self.assertNotIn("attendees", compare(event, FakeItem(people=["a@dtu.dk"])))


class TestWhoGetsTold(unittest.TestCase):
    """The whole point: only bother people when the change concerns them."""

    def test_a_tidied_description_tells_nobody(self):
        change = Change(sheet_event(required=["a@dtu.dk"]), UPDATED, ["description"])
        self.assertFalse(change.notifies)

    def test_a_moved_session_tells_everyone(self):
        change = Change(sheet_event(required=["a@dtu.dk"]), UPDATED, ["start"])
        self.assertTrue(change.notifies)

    def test_a_room_change_tells_everyone(self):
        change = Change(sheet_event(required=["a@dtu.dk"]), UPDATED, ["location"])
        self.assertTrue(change.notifies)

    def test_a_new_event_without_attendees_tells_nobody(self):
        self.assertFalse(Change(sheet_event(), NEW).notifies)

    def test_an_unchanged_row_tells_nobody(self):
        change = Change(sheet_event(required=["a@dtu.dk"]), UNCHANGED)
        self.assertFalse(change.notifies)

    def test_a_dropped_appointment_that_nobody_saw_tells_nobody(self):
        change = Change(sheet_event(), ORPHANED, detail="appointment")
        self.assertFalse(change.notifies)

    def test_a_dropped_meeting_is_cancelled_to_its_attendees(self):
        change = Change(
            sheet_event(required=["a@dtu.dk"]),
            ORPHANED,
            detail="meeting - would be cancelled",
        )
        self.assertTrue(change.notifies)


class TestPlanTotals(unittest.TestCase):
    def test_a_plan_of_only_unchanged_rows_is_empty(self):
        plan = Plan([Change(sheet_event(), UNCHANGED) for _ in range(5)])
        self.assertTrue(plan.is_empty)
        self.assertEqual(plan.people_contacted, 0)

    def test_only_notifying_changes_count_towards_mail(self):
        plan = Plan(
            [
                Change(sheet_event(required=["a@dtu.dk"]), UPDATED, ["start"]),
                Change(sheet_event(required=["b@dtu.dk"]), UPDATED, ["description"]),
                Change(sheet_event(required=["c@dtu.dk"]), UNCHANGED),
            ]
        )
        self.assertFalse(plan.is_empty)
        self.assertEqual(plan.people_contacted, 1)


OUTLOOK_HEADER = (
    "Subject,Start Date,Start Time,End Date,End Time,All day event,Reminder on/off,"
    "Reminder Date,Reminder Time,Meeting Organizer,Required Attendees,Optional Attendees,"
    "Meeting Resources,Billing Information,Categories,Description,Location,Mileage,"
    "Priority,Private,Sensitivity,Show time as\n"
)


class TestOutlookExport(unittest.TestCase):
    """The file a PM gets from Outlook > Export > CSV must convert as it is."""

    def read(self, body: str):
        path = write_csv(OUTLOOK_HEADER + body)
        try:
            return read_events(path)
        finally:
            path.unlink()

    def test_times_with_seconds_and_a_multi_line_description(self):
        result = self.read(
            'Kick-off,07-08-2026,11:00:00,07-08-2026,12:00:00,False,False,07-08-2026,'
            '10:45:00,Toke Malm,Sarah F;Tom H,Peter M,,,Complete;Placeholder,'
            '"Agenda\nThomas D. Miller\n10:00, Aud. 42",Byg 303A,,Normal,False,Normal,2\n'
        )
        self.assertEqual(result.skipped, [])
        [event] = result.events
        self.assertEqual(event.start, dt.datetime(2026, 8, 7, 11, 0))
        self.assertEqual(event.end, dt.datetime(2026, 8, 7, 12, 0))
        # the lines of the description stay in one event, not spilled into rows
        self.assertEqual(event.description, "Agenda\nThomas D. Miller\n10:00, Aud. 42")
        self.assertEqual(event.categories, ["Complete", "Placeholder"])
        self.assertEqual(event.required, ["Sarah F", "Tom H"])

    def test_housekeeping_columns_stay_out_of_the_description(self):
        result = self.read(
            "Kick-off,07-08-2026,11:00:00,07-08-2026,12:00:00,False,False,07-08-2026,"
            "10:45:00,Toke Malm,,,,,,Agenda,Byg 303A,,Normal,False,Normal,2\n"
        )
        self.assertEqual(result.events[0].description, "Agenda")
        self.assertEqual(result.extra_columns, [])
        self.assertIn("Show time as", result.unused_columns)

    def test_all_day_end_is_exclusive_in_the_export(self):
        result = self.read(
            "Live Stream,03-08-2026,00:00:00,22-08-2026,00:00:00,True,False,,,,,,,,,,,,,,,\n"
            "Check in,11-08-2026,00:00:00,12-08-2026,00:00:00,True,False,,,,,,,,,,,,,,,\n"
        )
        stream, check_in = result.events
        self.assertEqual((stream.start, stream.end), (dt.date(2026, 8, 3), dt.date(2026, 8, 21)))
        self.assertEqual((check_in.start, check_in.end), (dt.date(2026, 8, 11), dt.date(2026, 8, 11)))

    def test_resaved_by_danish_excel_with_semicolons(self):
        path = write_csv(
            "Subject;Start Date;Start Time;End Date;End Time;Description\n"
            '"Day 1";04-01-2027;07:30;04-01-2027;08:00;"Line one; still one\nLine two"\n'
        )
        try:
            result = read_events(path)
        finally:
            path.unlink()
        [event] = result.events
        self.assertEqual(event.start, dt.datetime(2027, 1, 4, 7, 30))
        self.assertEqual(event.description, "Line one; still one\nLine two")

    def test_invitees_never_reach_the_calendar_file(self):
        result = self.read(
            "Kick-off,07-08-2026,11:00:00,07-08-2026,12:00:00,False,,,,Toke Malm,"
            "thow@dtu.dk,x@dtu.dk,,,,,,,,,,\n"
        )
        text = build_calendar(result.events)
        self.assertNotIn("ATTENDEE", text)
        self.assertNotIn("ORGANIZER", text)
        self.assertNotIn("thow@dtu.dk", text)
        self.assertIn("METHOD:PUBLISH", text)


class TestEditAndExport(unittest.TestCase):
    """What the web page does between reading the sheet and writing the .ics."""

    def setUp(self):
        from autocalendar.sheet_export import apply_fields, to_fields, write_outlook_sheet

        self.apply, self.fields, self.write = apply_fields, to_fields, write_outlook_sheet
        self.timed = Event(
            title="CR, Kick-off", start=dt.datetime(2027, 1, 4, 10), end=dt.datetime(2027, 1, 4, 12),
            location="Aud. 42", description="Line one\nLine two", categories=["Placeholder"],
            required=["thow@dtu.dk"],
        )
        self.span = Event(title="Live Stream", start=dt.date(2027, 1, 4), end=dt.date(2027, 1, 22))

    def test_unedited_fields_give_back_the_same_event(self):
        for event in (self.timed, self.span):
            self.assertEqual(self.apply(event, self.fields(event)), event)

    def test_edits_change_only_what_was_edited(self):
        fields = self.fields(self.timed) | {"title": "Kick-off", "start_time": "09:30"}
        edited = self.apply(self.timed, fields)
        self.assertEqual(edited.title, "Kick-off")
        self.assertEqual(edited.start, dt.datetime(2027, 1, 4, 9, 30))
        self.assertEqual(edited.required, ["thow@dtu.dk"])  # invitees carried along
        self.assertEqual(edited.description, "Line one\nLine two")

    def test_clearing_both_times_makes_it_all_day(self):
        fields = self.fields(self.timed) | {"start_time": "", "end_time": ""}
        edited = self.apply(self.timed, fields)
        self.assertTrue(edited.all_day)
        self.assertEqual((edited.start, edited.end), (dt.date(2027, 1, 4), dt.date(2027, 1, 4)))

    def test_bad_edits_are_refused_with_a_reason(self):
        for change, reason in (
            ({"title": " "}, "subject"),
            ({"end_time": "09:00"}, "not after"),
            ({"end_time": ""}, "both"),
            ({"start_date": "soon"}, "date"),
        ):
            with self.assertRaisesRegex(ValueError, reason):
                self.apply(self.timed, self.fields(self.timed) | change)

    def test_exported_sheet_reads_back_the_same(self):
        handle = tempfile.NamedTemporaryFile(suffix=".xlsx", delete=False)
        handle.close()
        path = Path(handle.name)
        try:
            self.write([self.timed, self.span], path)
            result = read_events(path)
        finally:
            path.unlink()
        self.assertEqual(result.skipped, [])
        back = {e.title: e for e in result.events}
        for original in (self.timed, self.span):
            copy = back[original.title]
            self.assertEqual((copy.start, copy.end), (original.start, original.end))
            self.assertEqual(copy.location, original.location)
            self.assertEqual(copy.description, original.description)
            self.assertEqual(copy.categories, original.categories)
            self.assertEqual(copy.required, original.required)


if __name__ == "__main__":
    unittest.main()


class SheetChoiceTests(unittest.TestCase):
    """A workbook with one tab per course run plus a helper tab."""

    def make(self, active):
        from openpyxl import Workbook

        book = Workbook()
        jan = book.active
        jan.title = "Jan 27"
        jan.append(["Subject", "Start Date", "Start Time", "End Time"])
        jan.append(["January session", dt.date(2027, 1, 4), "09:00", "10:00"])
        june = book.create_sheet("June 27")
        june.append(["Subject", "Start Date", "Start Time", "End Time"])
        june.append(["June session", dt.date(2027, 6, 4), "09:00", "10:00"])
        holidays = book.create_sheet("Holidays")
        holidays.append(["Date", "Holiday"])
        holidays.append([dt.date(2027, 6, 5), "Constitution Day"])
        book.active = book.sheetnames.index(active)
        handle = tempfile.NamedTemporaryFile(suffix=".xlsx", delete=False)
        handle.close()
        book.save(handle.name)
        self.addCleanup(Path(handle.name).unlink)
        return Path(handle.name)

    def test_lists_tabs_and_which_hold_events(self):
        sheets = list_sheets(self.make("June 27"))
        self.assertEqual([(s.name, s.active, s.usable) for s in sheets], [
            ("Jan 27", False, True), ("June 27", True, True), ("Holidays", False, False),
        ])

    def test_reads_the_active_tab_by_default(self):
        result = read_events(self.make("June 27"))
        self.assertEqual(result.sheet, "June 27")
        self.assertEqual([e.title for e in result.events], ["June session"])

    def test_helper_tab_left_active_falls_back_to_first_run(self):
        path = self.make("Holidays")
        self.assertEqual(default_sheet(list_sheets(path)), "Jan 27")
        self.assertEqual(read_events(path).sheet, "Jan 27")

    def test_a_chosen_tab_wins(self):
        result = read_events(self.make("June 27"), sheet="Jan 27")
        self.assertEqual([e.title for e in result.events], ["January session"])

    def test_csv_has_no_tabs(self):
        path = write_csv("Subject,Date\nX,2027-01-04\n")
        self.addCleanup(path.unlink)
        self.assertEqual(list_sheets(path), [])
