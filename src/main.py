# michaelwolfcyber | WGUPS Routing Program
#
# Put both xlsx files (package file and distance table) in the same
# folder as this file, then run: python main.py
#
# Reading xlsx files requires openpyxl for parsing. All data structures,
# the hash table, and routing logic are implemented from scratch below.

import datetime
import re
import openpyxl


# ---------------------------------------------------------------------------
# CONSTANTS
#
# I put all the magic numbers up here so nothing is buried in the logic.
# The time values are in minutes since midnight, which is easier to do arithmetic
# on than datetime objects. 8:00 AM = 480, 9:05 = 545, and so on.
# ---------------------------------------------------------------------------

TRUCK_SPEED_MPH        = 18    # per the scenario spec, trucks average 18 mph
MAX_PACKAGES_PER_TRUCK = 16    # hard cap per truck
HUB_LABEL              = 'HUB' # label used for the hub row in the distance table

# Key times during the day (minutes since midnight)
START_OF_DAY_MIN    = 480   # 8:00 AM, earliest trucks can leave
DELAYED_AVAIL_MIN   = 545   # 9:05 AM, delayed flight packages land at the hub
EARLY_CUTOFF_MIN    = 570   # 9:30 AM, anything with a deadline before this goes in Pass 1
PKG9_CORRECTION_MIN = 620   # 10:20 AM, correct address for package 9 is released

# The corrected address for package 9 (we don't know this until 10:20 AM)
PKG9_CORRECT_ADDRESS = '410 S State St'
PKG9_CORRECT_CITY    = 'Salt Lake City'
PKG9_CORRECT_ZIP     = '84111'

# These package IDs are stuck on a delayed flight and won't be at the hub
# until 9:05 AM. The routing loop skips them until then.
DELAYED_IDS = {6, 25, 28, 32}

# These can only go on Truck 2, per the package notes.
# Keeping this set here makes the constraint visible during assignment.
TRUCK2_ONLY = {3, 18, 36, 38}

# The package file writes this address one way, the distance table writes
# it another. Rather than editing the source files, I normalise it here.
# Without this, every distance lookup for packages 25 and 26 would return 0.
# Address normalisation: the package file and distance table spell this differently.
ADDR_NEEDS_FIX = '5383 SOUTH 900 EAST #104'
ADDR_FIXED     = '5383 S 900 EAST #104'


# ---------------------------------------------------------------------------
# TIME HELPERS
#
# The simulation runs entirely in float minutes since midnight. These two
# functions handle converting to and from readable time strings at the
# edges: when loading from the xlsx and when printing output.
# ---------------------------------------------------------------------------

def mins_to_clock(minutes):
    """Turn a float like 488.5 into '08:08 AM'. Used for display only."""
    total  = int(round(minutes))
    h, m   = divmod(total, 60)
    suffix = 'AM' if h < 12 else 'PM'
    h12    = h % 12 or 12
    return f'{h12:02d}:{m:02d} {suffix}'


def clock_to_mins(text):
    """
    Parse whatever the user typed into float minutes since midnight.
    I handle a few formats because people type times differently, so
    09:00, 9:00 AM, 9:00AM are all valid. Returns None if nothing works.
    """
    text = text.strip()

    # Try 24-hour first since that's the most common keyboard input
    try:
        t = datetime.datetime.strptime(text, '%H:%M')
        return t.hour * 60 + t.minute
    except ValueError:
        pass

    # 12-hour with a space before AM/PM (e.g. "9:00 AM")
    try:
        t = datetime.datetime.strptime(text, '%I:%M %p')
        return t.hour * 60 + t.minute
    except ValueError:
        pass

    # 12-hour without the space (e.g. "9:00AM")
    try:
        t = datetime.datetime.strptime(text, '%I:%M%p')
        return t.hour * 60 + t.minute
    except ValueError:
        pass

    return None


def normalise_addr(raw):
    """
    Uppercase, strip extra whitespace, and correct the one address
    the package file spells differently from the distance table.
    Every address goes through this before any distance lookup.
    """
    cleaned = raw.strip().upper()
    if cleaned == ADDR_NEEDS_FIX:
        return ADDR_FIXED
    return cleaned


def deadline_to_mins(value):
    """
    The xlsx stores timed deadlines as datetime.time objects; openpyxl
    converts them automatically. EOD comes back as the string 'EOD'.
    Returns float minutes, or None if there's no hard deadline.
    """
    if value is None or str(value).strip().upper() == 'EOD':
        return None
    if hasattr(value, 'hour'):
        # This is the normal case, openpyxl gave us a time object
        return value.hour * 60 + value.minute
    # Fallback for weird xlsx exports that store times as strings
    for pattern in ('%H:%M:%S', '%H:%M', '%I:%M %p', '%I:%M%p'):
        try:
            t = datetime.datetime.strptime(str(value).strip(), pattern)
            return t.hour * 60 + t.minute
        except ValueError:
            pass
    return None


# ---------------------------------------------------------------------------
# PACKAGE HASH TABLE
#
# Built from scratch, no Python dicts used for the table itself. The
# structure is a list of 41 buckets (I chose 41 because it's prime, which
# gives a cleaner distribution than 40 would). Each bucket holds a list of
# (pkg_id, record) pairs to handle collisions through chaining.
#
# With IDs 1-40 and a modulus of 41, every ID lands in its own bucket on
# the initial load, so no collisions at all in practice. The chaining code
# is still there because if this ever runs on a different dataset with
# non-sequential IDs, it'll still work correctly.
#
# Records are plain lists, not dicts. I use named index constants (F_ID,
# F_ADDR, etc.) so the code reads clearly without the overhead of a dict.
# ---------------------------------------------------------------------------

# These are the field positions inside each record list.
# Keeping them named means I don't have to remember that index 8 is status.
F_ID      = 0   # package ID (the hash key, never changes)
F_ADDR    = 1   # delivery address (may be updated for package 9 at 10:20 AM)
F_CITY    = 2
F_ZIP     = 3
F_DL_STR  = 4   # deadline as a readable string, e.g. '10:30 AM' or 'EOD'
F_DL_MIN  = 5   # same deadline as float minutes, or None for EOD
F_WEIGHT  = 6   # weight in kilograms
F_NOTES   = 7   # any special notes from the package file
F_STATUS  = 8   # 'At Hub', 'En Route', or 'Delivered', changes during the run
F_DEL_MIN = 9   # actual delivery time in minutes, set when the package is dropped off
F_TRUCK   = 10  # which truck (1, 2, or 3) this package is loaded on

RECORD_LEN = 11


class PackageTable:
    """
    Custom hash table that stores one record per package, keyed by package ID.

    The main thing worth noting about the design: store() does an upsert.
    If the key already exists in the bucket, it replaces the existing entry
    rather than appending a new one. This is specifically needed for package
    9: when its address is corrected at 10:20 AM, I call store() again with
    the right address and the existing record gets updated in place. No
    duplicates, no index drift.
    """

    BUCKETS = 41  # prime number keeps the mod distribution clean

    def __init__(self):
        self._chains = [[] for _ in range(self.BUCKETS)]

    def _slot(self, pkg_id):
        """Which bucket does this package ID belong in?"""
        return int(pkg_id) % self.BUCKETS

    def store(self, pkg_id, address, city, zip_code,
              deadline_str, deadline_min, weight, notes,
              status='At Hub', delivery_min=None, truck_id=None):
        """
        Add a package to the table, or update it if it's already there.
        All fields are stored together in one list under the package ID key.
        """
        slot   = self._slot(pkg_id)
        chain  = self._chains[slot]

        record = [None] * RECORD_LEN
        record[F_ID]      = pkg_id
        record[F_ADDR]    = address
        record[F_CITY]    = city
        record[F_ZIP]     = zip_code
        record[F_DL_STR]  = deadline_str
        record[F_DL_MIN]  = deadline_min
        record[F_WEIGHT]  = weight
        record[F_NOTES]   = notes
        record[F_STATUS]  = status
        record[F_DEL_MIN] = delivery_min
        record[F_TRUCK]   = truck_id

        # Check if this ID is already in the bucket and replace it
        for i, (k, _) in enumerate(chain):
            if k == pkg_id:
                chain[i] = (pkg_id, record)
                return

        # Not found, so add it to the end of the chain
        chain.append((pkg_id, record))

    def lookup(self, pkg_id):
        """
        Find and return the record for this package ID.
        If the ID doesn't exist, returns None. In practice every lookup should
        succeed, but returning None is safer than letting it throw a KeyError.
        """
        for k, record in self._chains[self._slot(pkg_id)]:
            if k == pkg_id:
                return record
        return None

    def mark_status(self, pkg_id, status, delivery_min=None):
        """
        Update just the status (and optionally delivery time) for a package.
        This gets called a lot during the simulation: once when the truck
        departs (En Route) and once when the package is actually dropped off.
        Writing both status and delivery time together in the same call means
        the record is never in a half-updated state.
        """
        record = self.lookup(pkg_id)
        if record is not None:
            record[F_STATUS] = status
            if delivery_min is not None:
                record[F_DEL_MIN] = delivery_min

    def all_records(self):
        """Yield every record in the table. Used when we need to print all 40."""
        for chain in self._chains:
            for _, record in chain:
                yield record


# ---------------------------------------------------------------------------
# LOADING DATA FROM THE XLSX FILES
# ---------------------------------------------------------------------------

def load_packages(filepath, table):
    """
    Read every package row from the xlsx and store it in the hash table.
    The xlsx has some header rows at the top, so I skip anything where the
    first column isn't a plain integer, which filters those out cleanly.
    Every package comes in with status 'At Hub' and no recorded drop-off time.
    """
    wb = openpyxl.load_workbook(filepath, read_only=True, data_only=True)
    ws = wb.active

    for row in ws.iter_rows(values_only=True):
        if not row or row[0] is None:
            continue
        raw_id = str(row[0]).strip()
        if not raw_id.isdigit():
            continue  # skip title rows, column headers, etc.

        pkg_id   = int(raw_id)
        address  = str(row[1]).strip() if row[1] else ''
        city     = str(row[2]).strip() if row[2] else ''
        zip_code = str(row[4]).strip() if row[4] else ''
        weight   = str(row[6]).strip() if row[6] else ''
        notes    = str(row[7]).strip() if len(row) > 7 and row[7] else ''

        dl_raw     = row[5]
        dl_min     = deadline_to_mins(dl_raw)
        dl_display = mins_to_clock(dl_min) if dl_min is not None else 'EOD'

        table.store(
            pkg_id=pkg_id, address=address, city=city, zip_code=zip_code,
            deadline_str=dl_display, deadline_min=dl_min,
            weight=weight, notes=notes,
        )

    wb.close()


def build_distance_matrix(filepath):
    """
    Build the 27x27 distance matrix from the xlsx table.

    The xlsx is structured as a lower triangle, so each row only has values
    up to the diagonal. I fill both [i][j] and [j][i] as I go since the
    the xlsx table is symmetric, meaning A to B is always the same as B to A.

    Also returns addr_keys and addr_index (parallel lists) mapping each normalised address to
    its row/column number in the matrix. That's how road_miles() knows which
    cells to look up.
    """
    wb = openpyxl.load_workbook(filepath, read_only=True, data_only=True)
    ws = wb.active

    raw_rows = [r for r in ws.iter_rows(values_only=True) if any(v is not None for v in r)]

    # The data rows start at the row where column 1 contains 'HUB'.
    # Everything above that is headers and labels I don't need.
    data_start = None
    for i, row in enumerate(raw_rows):
        if row[1] and 'HUB' in str(row[1]).upper():
            data_start = i
            break

    if data_start is None:
        raise ValueError('Could not find the HUB row in the distance table.')

    data_rows   = raw_rows[data_start:]
    n           = len(data_rows)
    matrix      = [[0.0] * n for _ in range(n)]
    addr_keys   = []   # normalised address strings
    addr_index  = []   # corresponding matrix row indices

    for row_i, row in enumerate(data_rows):
        # Column 1 has the address, usually with a zip code in parentheses
        # on a second line, so strip that out and clean up the whitespace
        raw        = str(row[1]).strip() if row[1] else ''
        addr_clean = re.sub(r'\([\d]+\)', '', raw).strip()
        addr_clean = re.sub(r'\s+', ' ', addr_clean)
        addr_key   = HUB_LABEL if addr_clean.upper() == 'HUB' else addr_clean

        addr_keys.append(normalise_addr(addr_key))
        addr_index.append(row_i)

        # Distance values live in columns 2 onwards
        for col_j, cell in enumerate(row[2:]):
            if cell is not None:
                try:
                    v = float(cell)
                    matrix[row_i][col_j] = v
                    matrix[col_j][row_i] = v  # mirror it, the table is one-directional but distances work both ways
                except (ValueError, TypeError):
                    pass

    wb.close()
    return matrix, addr_keys, addr_index


def road_miles(from_addr, to_addr, matrix, addr_keys, addr_index):
    """
    Look up the distance between two address strings.
    Both addresses are normalised first so capitalisation doesn't matter.
    If either address is missing from the index, returns 0.0 rather than
    crashing mid-route. Shouldn't happen with valid input files.
    """
    a = normalise_addr(from_addr)
    b = normalise_addr(to_addr)
    if a not in addr_keys or b not in addr_keys:
        return 0.0
    return matrix[addr_index[addr_keys.index(a)]][addr_index[addr_keys.index(b)]]


# ---------------------------------------------------------------------------
# TRUCK CLASS
# ---------------------------------------------------------------------------

class Truck:
    """
    Tracks the state of one truck throughout the delivery simulation.

    clock_min starts at depart_min and advances with every drive_to() call.
    odometer accumulates total miles. position is updated to the address
    of each stop after it's delivered.
    """

    def __init__(self, truck_id, manifest, depart_min):
        self.truck_id   = truck_id
        self.manifest   = list(manifest)   # copy so we don't mutate the original list
        self.depart_min = depart_min
        self.clock_min  = depart_min       # clock starts at departure
        self.odometer   = 0.0
        self.position   = HUB_LABEL

    def drive_to(self, miles):
        """Move the truck: add travel time to the clock and miles to the odometer."""
        self.clock_min += (miles / TRUCK_SPEED_MPH) * 60
        self.odometer  += miles


# ---------------------------------------------------------------------------
# NEAREST NEIGHBOR ROUTING
#
# The basic idea: the truck starts at its current position, looks at all the
# packages it still needs to deliver, picks the nearest one, heads there,
# records the drop-off, and keeps going until the truck is empty.
#
# I split this into two passes rather than one. Pass 1 handles any packages
# with hard deadlines at or before 9:30 AM. Without that, a pure nearest-
# neighbor run might grab a slightly closer EOD stop first and arrive at
# pkg 15 a few minutes late. It has a 9:00 AM cutoff and needs to go first. Pass 1 ensures those
# urgent packages always get routed first before the greedy loop takes over.
#
# The tricky constraint is package 9. Its address is wrong in the package
# file, and we don't get the corrected address until 10:20 AM. The way I handle
# this: the eligibility check inside _select_nearest() skips package 9 if
# the truck's clock hasn't hit 10:20 yet. Once it does, the address gets
# fixed in the table and package 9 enters the selection pool normally.
# Same idea for the delayed packages, they just get skipped until 9:05 AM.
# ---------------------------------------------------------------------------

def _select_nearest(pool, truck, table, matrix, addr_keys, addr_index):
    """
    Pick the best next stop from pool given where the truck is right now.
    Packages that aren't eligible yet (wrong address, delayed flight) are
    filtered out before the distance comparison happens.
    Returns (pkg_id, distance) for the winner, or (None, inf) if nothing
    in the pool is currently deliverable.
    """
    clock = truck.clock_min

    def eligible(pid):
        if pid == 9 and clock < PKG9_CORRECTION_MIN:
            return False   # address is not corrected yet, cannot route it
        if pid in DELAYED_IDS and clock < DELAYED_AVAIL_MIN:
            return False   # package is still on the plane
        return True

    def destination(pid):
        # After 10:20 AM we use the corrected address directly for routing
        if pid == 9 and clock >= PKG9_CORRECTION_MIN:
            return PKG9_CORRECT_ADDRESS
        return table.lookup(pid)[F_ADDR]

    candidates = [
        (pid, road_miles(truck.position, destination(pid), matrix, addr_keys, addr_index))
        for pid in pool if eligible(pid)
    ]

    if not candidates:
        return None, float('inf')

    return min(candidates, key=lambda pair: pair[1])


def _run_pass(pool, truck, table, matrix, addr_keys, addr_index):
    """
    Deliver all packages in pool using nearest-neighbor selection.

    If the selection comes back empty (nothing in pool is eligible yet),
    the clock jumps forward to the next threshold, either 9:05 AM for
    the delayed packages, or 10:20 AM for package 9. This avoids an
    infinite loop and keeps the simulation moving.
    """
    remaining = list(pool)

    while remaining:
        # Once 10:20 AM hits, update the hash table record for package 9
        # so the corrected address shows up in lookups and in the output.
        if truck.clock_min >= PKG9_CORRECTION_MIN and 9 in remaining:
            rec9 = table.lookup(9)
            if rec9 and rec9[F_ADDR] != PKG9_CORRECT_ADDRESS:
                table.store(
                    pkg_id=9,
                    address=PKG9_CORRECT_ADDRESS,
                    city=PKG9_CORRECT_CITY,
                    zip_code=PKG9_CORRECT_ZIP,
                    deadline_str=rec9[F_DL_STR],
                    deadline_min=rec9[F_DL_MIN],
                    weight=rec9[F_WEIGHT],
                    notes=rec9[F_NOTES],
                    status=rec9[F_STATUS],
                    delivery_min=rec9[F_DEL_MIN],
                    truck_id=rec9[F_TRUCK],
                )

        chosen, miles = _select_nearest(remaining, truck, table, matrix, addr_keys, addr_index)

        if chosen is None:
            # Nothing is eligible right now, so figure out what we're waiting for
            # and skip the clock ahead to that point
            pending = set(remaining)
            if pending & DELAYED_IDS and truck.clock_min < DELAYED_AVAIL_MIN:
                truck.clock_min = DELAYED_AVAIL_MIN
            elif 9 in pending and truck.clock_min < PKG9_CORRECTION_MIN:
                truck.clock_min = PKG9_CORRECTION_MIN
            else:
                break  # shouldn't get here in normal operation
            continue

        dest = PKG9_CORRECT_ADDRESS if chosen == 9 else table.lookup(chosen)[F_ADDR]
        truck.drive_to(miles)
        truck.position = dest
        table.mark_status(chosen, 'Delivered', truck.clock_min)
        remaining.remove(chosen)


def run_route(truck, table, matrix, addr_keys, addr_index):
    """
    Run the full delivery simulation for one truck.

    Step 1: flip all packages on this truck to 'En Route'.
    Step 2: Pass 1, deliver anything whose deadline falls at or before 9:30 AM.
    Step 3: Pass 2, deliver everything else.
    Step 4: drive back to the hub.
    """
    # Mark everything on this truck as En Route when it pulls out
    for pid in truck.manifest:
        table.mark_status(pid, 'En Route')

    # Split the manifest into urgent and everything else
    urgent   = [p for p in truck.manifest
                if (r := table.lookup(p)) and r[F_DL_MIN] and r[F_DL_MIN] <= EARLY_CUTOFF_MIN]
    standard = [p for p in truck.manifest if p not in set(urgent)]

    _run_pass(urgent,   truck, table, matrix, addr_keys, addr_index)
    _run_pass(standard, truck, table, matrix, addr_keys, addr_index)

    # Head home
    truck.drive_to(road_miles(truck.position, HUB_LABEL, matrix, addr_keys, addr_index))
    truck.position = HUB_LABEL


# ---------------------------------------------------------------------------
# STATUS INTERFACE
# ---------------------------------------------------------------------------

def _status_label(record, query_min, get_truck):
    """
    Figure out what status to show for a package at a given query time.
    The logic is: if it's been delivered before the query time, show
    Delivered. If its truck has left but it's not delivered yet, En Route.
    Otherwise it's still At Hub.
    """
    delivered_at = record[F_DEL_MIN]
    if delivered_at is not None and delivered_at <= query_min:
        return 'Delivered', mins_to_clock(delivered_at)

    assigned = get_truck(record[F_TRUCK])
    if assigned and assigned.depart_min <= query_min:
        return 'En Route', '-'

    return 'At Hub', '-'


def print_status_report(query_min, table, get_truck):
    """
    Print the full 40-package status table for a given time.

    One thing worth noting: package 9 shows the original wrong address
    (300 State St) for any query before 10:20 AM if it hasn't been
    delivered yet. That matches what a supervisor would actually see,
    the correct address isn't known until 10:20, so the display shouldn't
    show it early either.
    """
    records    = sorted(table.all_records(), key=lambda r: r[F_ID])
    time_label = mins_to_clock(query_min)
    divider    = '=' * 108

    print(f'\n{divider}')
    print(f'  Package Status Snapshot  |  Query Time: {time_label}')
    print(divider)
    print(f"  {'ID':<4} {'Address':<43} {'City':<20} {'Zip':<6} "
          f"{'Deadline':<10} {'Wt':<5} {'Truck':<6} {'Status':<12} {'Delivered At'}")
    print(f"  {'-' * 108}")

    for rec in records:
        pid            = rec[F_ID]
        status, tstamp = _status_label(rec, query_min, get_truck)

        # Show the wrong address for package 9 before 10:20 AM if undelivered
        if pid == 9 and query_min < PKG9_CORRECTION_MIN and status != 'Delivered':
            addr_col = '300 State St'
        else:
            addr_col = rec[F_ADDR]

        truck_col = f"T{rec[F_TRUCK]}" if rec[F_TRUCK] else '-'
        print(f"  {pid:<4} {addr_col:<43} {rec[F_CITY]:<20} {rec[F_ZIP]:<6} "
              f"{rec[F_DL_STR]:<10} {rec[F_WEIGHT]:<5} {truck_col:<6} {status:<12} {tstamp}")

    print()


def print_odometers(fleet_list):
    """Print a quick mileage summary for all three trucks."""
    combined = sum(t.odometer for t in fleet_list)
    sep = '=' * 56
    print(f'\n{sep}')
    print('  Delivery Summary: Miles Driven')
    print(f"  {'-' * 52}")
    for t in fleet_list:
        print(f'  Truck {t.truck_id}: {t.odometer:.2f} miles')
    print(f"  {'-' * 52}")
    print(f'  All Trucks Combined: {combined:.2f} miles')
    print(f'{sep}\n')


# ---------------------------------------------------------------------------
# MAIN
# ---------------------------------------------------------------------------

def main():
    PKG_FILE  = 'WGUPS Package File.xlsx'
    DIST_FILE = 'WGUPS Distance Table.xlsx'

    # Bring in all 40 packages; the table initialises every status to 'At Hub'
    table = PackageTable()
    load_packages(PKG_FILE, table)

    # Build the distance matrix from the xlsx
    matrix, addr_keys, addr_index = build_distance_matrix(DIST_FILE)

    # ------------------------------------------------------------------
    # Assign packages to trucks.
    #
    # This part is manual rather than algorithmic because the constraints
    # are specific enough that hand-assigning is more transparent than
    # trying to write a general solver for it.
    #
    # Here's the reasoning behind each truck's list:
    #
    # Truck 1 (departs 8:00 AM):
    #   Gets the co-delivery group (13, 14, 15, 16, 19, 20) plus the other
    #   10:30 AM packages that aren't tied to a specific truck. Package 15
    #   has the tightest deadline (9:00 AM) so Pass 1 routes it before anything else.
    #
    # Truck 2 (departs 8:00 AM):
    #   Gets the four truck-2-only packages (3, 18, 36, 38) and the four
    #   delayed packages (6, 25, 28, 32). The routing loop will skip the
    #   delayed ones until 9:05 AM and deliver the others in the meantime.
    #
    # Truck 3 (departs when Truck 1's driver gets back, ~9:56 AM):
    #   Gets everything else, including package 9. By the time Truck 3
    #   is out on its route, it's well past 9:05 AM, and 10:20 AM will
    #   come while it's already driving, so package 9 fits naturally.
    # ------------------------------------------------------------------

    t1_ids = [1, 7, 13, 14, 15, 16, 19, 20, 21, 29, 30, 34, 37, 39, 40]
    t2_ids = [3, 6, 18, 25, 28, 31, 32, 33, 36, 38]
    t3_ids = [2, 4, 5, 8, 9, 10, 11, 12, 17, 22, 23, 24, 26, 27, 35]

    truck1 = Truck(truck_id=1, manifest=t1_ids, depart_min=START_OF_DAY_MIN)
    truck2 = Truck(truck_id=2, manifest=t2_ids, depart_min=START_OF_DAY_MIN)
    truck3 = Truck(truck_id=3, manifest=t3_ids, depart_min=START_OF_DAY_MIN)

    # Write the truck number into each package record so the status
    # interface can show which truck a package is on
    for pid in t1_ids:
        r = table.lookup(pid)
        if r: r[F_TRUCK] = 1
    for pid in t2_ids:
        r = table.lookup(pid)
        if r: r[F_TRUCK] = 2
    for pid in t3_ids:
        r = table.lookup(pid)
        if r: r[F_TRUCK] = 3

    fleet_list_all = [truck1, truck2, truck3]

    def get_truck(truck_id):
        """Return the truck object for a given truck ID (1, 2, or 3)."""
        for t in fleet_list_all:
            if t.truck_id == truck_id:
                return t
        return None

    # ------------------------------------------------------------------
    # Run the simulation.
    # Trucks 1 and 2 each have a driver and go out at 8:00 AM.
    # Truck 3 is waiting for its driver to come back. Driver 1 takes Truck 1 out
    # first, and Truck 3 can't roll until that driver returns to the hub.
    # ------------------------------------------------------------------
    run_route(truck1, table, matrix, addr_keys, addr_index)
    run_route(truck2, table, matrix, addr_keys, addr_index)

    # After Truck 1 finishes and returns, its clock_min is the earliest
    # Truck 3 can depart once that driver walks back through the door.
    truck3.depart_min = truck1.clock_min
    truck3.clock_min  = truck1.clock_min
    run_route(truck3, table, matrix, addr_keys, addr_index)

    # Show the mileage summary, then open the interactive query loop
    print_odometers(fleet_list_all)

    print('Route complete. Query any time to see package statuses.')
    print('Format: HH:MM (24-hr) or H:MM AM/PM, e.g. 09:00 or 9:00 AM')
    print("Commands: 'done' or 'stop' to close.\n")

    while True:
        entry = input('Time -> ').strip()
        if entry.lower() in ('done', 'stop', 'q'):
            print('Closed.')
            break
        if not entry:
            continue
        q = clock_to_mins(entry)
        if q is None:
            print('  Unrecognised format. Try 09:00 or 9:00 AM.')
        else:
            print_status_report(q, table, get_truck)


if __name__ == '__main__':
    main()
