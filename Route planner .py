"""
Transport Route Planner
=======================
Multi-vehicle route optimization with:
  - Nearest Neighbour construction heuristic
  - 2-opt local search improvement
  - Time window display
  - Vehicle capacity constraints
  - Priority-based delivery ordering (urgent / high / normal)
  - Excel report generation (3 sheets)

Author: Andrii Shapovalov
GitHub: github.com/Blackworld1234/transport-route-planner
"""

import csv
import os
from datetime import datetime
from math import radians, sin, cos, sqrt, atan2

try:
    import openpyxl
    from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
    from openpyxl.utils import get_column_letter

    EXCEL_AVAILABLE = True
except ImportError:
    EXCEL_AVAILABLE = False
    print("[WARNING] openpyxl not installed. Run:  pip install openpyxl")


# ─────────────────────────────────────────────────────────────────────────────
#  DATA MODELS
# ─────────────────────────────────────────────────────────────────────────────


class Location:
    def __init__(self, row: dict):
        self.id = int(row["id"])
        self.name = row["name"].strip()
        self.address = row["address"].strip()
        self.lat = float(row["lat"])
        self.lon = float(row["lon"])
        self.demand_kg = float(row["demand_kg"])
        self.tw_open = row["time_window_open"].strip()
        self.tw_close = row["time_window_close"].strip()
        self.priority = row["priority"].strip().lower()
        self.contact = row["contact"].strip()
        self.is_depot = self.id == 0

    def __repr__(self):
        return f"Location({self.id}: {self.name})"


class Vehicle:
    def __init__(self, row: dict):
        self.id = row["id"].strip()
        self.name = row["name"].strip()
        self.plate = row["plate"].strip()
        self.capacity_kg = float(row["capacity_kg"])
        self.cost_per_km = float(row["cost_per_km"])
        self.driver = row["driver"].strip()
        self.shift_start = row["shift_start"].strip()
        self.shift_end = row["shift_end"].strip()

    def __repr__(self):
        return f"Vehicle({self.id}: {self.name} [{self.plate}])"


class Route:
    def __init__(self, vehicle: Vehicle, depot: Location):
        self.vehicle = vehicle
        self.depot = depot
        self.stops = []
        self.total_km = 0.0
        self.total_load = 0.0
        self.total_cost = 0.0

    def can_add(self, loc: Location) -> bool:
        return (self.total_load + loc.demand_kg) <= self.vehicle.capacity_kg

    def add_stop(self, loc: Location):
        self.stops.append(loc)
        self.total_load += loc.demand_kg

    def recalculate(self, dist_matrix: dict):
        if not self.stops:
            self.total_km = self.total_cost = 0.0
            return
        path = [self.depot] + self.stops + [self.depot]
        km = sum(
            dist_matrix[(path[i].id, path[i + 1].id)] for i in range(len(path) - 1)
        )
        self.total_km = round(km, 2)
        self.total_cost = round(km * self.vehicle.cost_per_km, 2)


# ─────────────────────────────────────────────────────────────────────────────
#  DISTANCE
# ─────────────────────────────────────────────────────────────────────────────


def haversine_km(a: Location, b: Location) -> float:
    """Haversine great-circle distance in km."""
    R = 6371.0
    lat1, lon1 = radians(a.lat), radians(a.lon)
    lat2, lon2 = radians(b.lat), radians(b.lon)
    dphi = lat2 - lat1
    dlambda = lon2 - lon1
    x = sin(dphi / 2) ** 2 + cos(lat1) * cos(lat2) * sin(dlambda / 2) ** 2
    return R * 2 * atan2(sqrt(x), sqrt(1 - x))


def build_distance_matrix(locations: list) -> dict:
    matrix = {}
    for a in locations:
        for b in locations:
            matrix[(a.id, b.id)] = haversine_km(a, b)
    return matrix


# ─────────────────────────────────────────────────────────────────────────────
#  OPTIMISATION ALGORITHMS
# ─────────────────────────────────────────────────────────────────────────────

PRIORITY_ORDER = {"urgent": 0, "high": 1, "normal": 2}


def nearest_neighbour(
    vehicle: Vehicle, candidates: list, depot: Location, dist_matrix: dict
) -> Route:
    """Greedy nearest-neighbour construction. Urgent deliveries seeded first."""
    route = Route(vehicle, depot)
    pool = sorted(candidates[:], key=lambda l: PRIORITY_ORDER.get(l.priority, 2))
    current = depot

    while pool:
        feasible = [l for l in pool if route.can_add(l)]
        if not feasible:
            break
        nearest = min(feasible, key=lambda l: dist_matrix[(current.id, l.id)])
        route.add_stop(nearest)
        pool.remove(nearest)
        current = nearest

    route.recalculate(dist_matrix)
    return route


def two_opt(route: Route, dist_matrix: dict, max_iter: int = 1000) -> Route:
    """
    2-opt local search: reverse sub-segments to eliminate crossing edges.
    Standard VRP improvement heuristic used in real-world logistics software.
    """
    if len(route.stops) < 4:
        return route

    stops = route.stops[:]
    improved = True
    itr = 0

    while improved and itr < max_iter:
        improved = False
        itr += 1

        for i in range(len(stops) - 1):
            for j in range(i + 2, len(stops)):
                a = stops[i - 1] if i > 0 else route.depot
                b = stops[i]
                c = stops[j]
                d = stops[j + 1] if (j + 1) < len(stops) else route.depot

                current_cost = dist_matrix[(a.id, b.id)] + dist_matrix[(c.id, d.id)]
                new_cost = dist_matrix[(a.id, c.id)] + dist_matrix[(b.id, d.id)]

                if new_cost < current_cost - 0.001:
                    stops[i : j + 1] = stops[i : j + 1][::-1]
                    improved = True

    route.stops = stops
    route.recalculate(dist_matrix)
    return route


def assign_all_routes(vehicles: list, locations: list, dist_matrix: dict):
    """Assign all deliveries across the vehicle fleet."""
    depot = next(l for l in locations if l.is_depot)
    customers = sorted(
        [l for l in locations if not l.is_depot],
        key=lambda l: PRIORITY_ORDER.get(l.priority, 2),
    )

    unassigned = customers[:]
    routes = []

    for vehicle in vehicles:
        if not unassigned:
            break
        route = nearest_neighbour(vehicle, unassigned, depot, dist_matrix)
        route = two_opt(route, dist_matrix)
        for stop in route.stops:
            if stop in unassigned:
                unassigned.remove(stop)
        routes.append(route)

    return routes, unassigned


# ─────────────────────────────────────────────────────────────────────────────
#  CONSOLE REPORT
# ─────────────────────────────────────────────────────────────────────────────

SEP = "─" * 74
PRIO_ICON = {"urgent": "🔴", "high": "🟡", "normal": "🟢"}


def print_report(routes: list, dist_matrix: dict):
    print(f"\n{'=' * 74}")
    print(f"  TRANSPORT ROUTE PLANNER  |  {datetime.now().strftime('%Y-%m-%d  %H:%M')}")
    print(f"{'=' * 74}")

    grand_km = grand_cost = grand_stops = 0.0

    for route in routes:
        v = route.vehicle
        print(f"\n  Vehicle : {v.name}  |  {v.plate}  |  Driver: {v.driver}")
        print(
            f"  Shift   : {v.shift_start}-{v.shift_end}  "
            f"|  Capacity: {v.capacity_kg:.0f} kg"
        )
        print(SEP)

        if not route.stops:
            print("  (no stops assigned)")
            continue

        path = [route.depot] + route.stops + [route.depot]

        for i, loc in enumerate(path):
            if loc.is_depot:
                label = "DEPOT"
                load = ""
            else:
                icon = PRIO_ICON.get(loc.priority, " ")
                label = f"{icon} {loc.name}"
                load = f"{loc.demand_kg:.0f} kg"

            tw_str = f"{loc.tw_open}-{loc.tw_close}"
            print(f"  {label:<44}  TW: {tw_str:<13}  {load}")

            if i < len(path) - 1:
                km = dist_matrix[(path[i].id, path[i + 1].id)]
                print(f"  {'':44}  -> {km:.1f} km")

        util = (route.total_load / v.capacity_kg) * 100
        print(SEP)
        print(
            f"  Distance : {route.total_km:>7.1f} km  |  "
            f"Load: {route.total_load:.0f}/{v.capacity_kg:.0f} kg ({util:.0f}%)  |  "
            f"Cost: {route.total_cost:.2f} PLN"
        )

        grand_km += route.total_km
        grand_cost += route.total_cost
        grand_stops += len(route.stops)

    print(f"\n{'=' * 74}")
    print(
        f"  FLEET TOTAL  |  Stops: {int(grand_stops)}  |  "
        f"Distance: {grand_km:.1f} km  |  Cost: {grand_cost:.2f} PLN"
    )
    print(f"{'=' * 74}\n")


# ─────────────────────────────────────────────────────────────────────────────
#  EXCEL REPORT
# ─────────────────────────────────────────────────────────────────────────────


def _style(cell, fill=None, bold=False, color="000000", align="left", border=True):
    if fill:
        cell.fill = PatternFill("solid", fgColor=fill)
    cell.font = Font(bold=bold, color=color, size=10)
    cell.alignment = Alignment(horizontal=align, vertical="center", wrap_text=False)
    if border:
        t = Side(style="thin", color="CCCCCC")
        cell.border = Border(left=t, right=t, top=t, bottom=t)


def generate_excel(routes: list, dist_matrix: dict, output_path: str):
    wb = openpyxl.Workbook()

    # ── Sheet 1: Route Details ───────────────────────────────────────────────
    ws1 = wb.active
    ws1.title = "Route Details"
    ws1.freeze_panes = "A2"

    hdrs = [
        "Vehicle",
        "Plate",
        "Driver",
        "Stop #",
        "Location",
        "Address",
        "Priority",
        "Demand (kg)",
        "TW Open",
        "TW Close",
        "Leg (km)",
    ]
    widths = [22, 14, 22, 8, 36, 32, 10, 12, 10, 10, 10]

    for c, (h, w) in enumerate(zip(hdrs, widths), 1):
        cell = ws1.cell(row=1, column=c, value=h)
        _style(cell, fill="1F4E79", bold=True, color="FFFFFF", align="center")
        ws1.column_dimensions[get_column_letter(c)].width = w
    ws1.row_dimensions[1].height = 22

    PRIO_FILL = {"urgent": "FFB3B3", "high": "FFF3CC", "normal": "E8F5E9", "": "EEEEEE"}
    data_row = 2

    for route in routes:
        if not route.stops:
            continue
        v = route.vehicle
        path = [route.depot] + route.stops + [route.depot]

        for i, loc in enumerate(path):
            prio = "" if loc.is_depot else loc.priority
            demand = "" if loc.is_depot else loc.demand_kg
            leg = (
                round(dist_matrix[(path[i].id, path[i + 1].id)], 2)
                if i < len(path) - 1
                else ""
            )
            stop_n = "" if loc.is_depot else i

            row_data = [
                v.name,
                v.plate,
                v.driver,
                stop_n,
                loc.name,
                loc.address,
                prio.upper(),
                demand,
                loc.tw_open,
                loc.tw_close,
                leg,
            ]

            for c, val in enumerate(row_data, 1):
                cell = ws1.cell(row=data_row, column=c, value=val)
                _style(
                    cell,
                    fill=PRIO_FILL.get(prio, "FFFFFF"),
                    align="right" if c in (8, 11) else "left",
                )
            data_row += 1

        for c in range(1, 12):
            ws1.cell(row=data_row, column=c).fill = PatternFill(
                "solid", fgColor="F0F0F0"
            )
        data_row += 1

    # ── Sheet 2: Fleet Summary ───────────────────────────────────────────────
    ws2 = wb.create_sheet("Fleet Summary")
    for c, w in enumerate([22, 14, 22, 8, 16, 18, 14, 14, 14], 1):
        ws2.column_dimensions[get_column_letter(c)].width = w

    title = ws2["A1"]
    title.value = "FLEET SUMMARY REPORT"
    title.font = Font(bold=True, size=14, color="FFFFFF")
    title.fill = PatternFill("solid", fgColor="1E5631")
    title.alignment = Alignment(horizontal="center", vertical="center")
    ws2.merge_cells("A1:I1")
    ws2.row_dimensions[1].height = 28

    ws2["A2"] = f"Generated: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}"
    ws2["A2"].font = Font(italic=True, color="888888", size=9)
    ws2.merge_cells("A2:I2")

    for c, h in enumerate(
        [
            "Vehicle",
            "Plate",
            "Driver",
            "Stops",
            "Distance (km)",
            "Cost (PLN)",
            "Load (kg)",
            "Capacity (kg)",
            "Utilisation %",
        ],
        1,
    ):
        cell = ws2.cell(row=4, column=c, value=h)
        _style(cell, fill="2E75B6", bold=True, color="FFFFFF", align="center")
    ws2.row_dimensions[4].height = 20

    grand_km = grand_cost = grand_stops = 0.0

    for idx, route in enumerate(routes):
        v = route.vehicle
        util = (route.total_load / v.capacity_kg * 100) if route.stops else 0
        vals = [
            v.name,
            v.plate,
            v.driver,
            len(route.stops),
            route.total_km,
            route.total_cost,
            route.total_load,
            v.capacity_kg,
            f"{util:.1f}%",
        ]
        fill = "D6E4F0" if idx % 2 == 0 else "FFFFFF"
        for c, val in enumerate(vals, 1):
            cell = ws2.cell(row=5 + idx, column=c, value=val)
            _style(cell, fill=fill, align="center")
        grand_km += route.total_km
        grand_cost += route.total_cost
        grand_stops += len(route.stops)

    tot = 5 + len(routes)
    for c, val in enumerate(
        [
            "TOTAL",
            "",
            "",
            int(grand_stops),
            round(grand_km, 2),
            round(grand_cost, 2),
            "",
            "",
            "",
        ],
        1,
    ):
        cell = ws2.cell(row=tot, column=c, value=val)
        _style(cell, fill="1F4E79", bold=True, color="FFFFFF", align="center")

    # ── Sheet 3: Optimisation Stats ──────────────────────────────────────────
    ws3 = wb.create_sheet("Optimisation Stats")
    ws3.column_dimensions["A"].width = 36
    ws3.column_dimensions["B"].width = 26

    t3 = ws3["A1"]
    t3.value = "OPTIMISATION STATISTICS"
    t3.font = Font(bold=True, size=13, color="FFFFFF")
    t3.fill = PatternFill("solid", fgColor="2E75B6")
    t3.alignment = Alignment(horizontal="center", vertical="center")
    ws3.merge_cells("A1:B1")
    ws3.row_dimensions[1].height = 24

    stats = [
        ("Algorithm", "Nearest Neighbour + 2-opt"),
        ("Vehicles used", len([r for r in routes if r.stops])),
        ("Total stops served", int(grand_stops)),
        ("Total distance (km)", round(grand_km, 2)),
        ("Total transport cost (PLN)", round(grand_cost, 2)),
        ("Avg km per vehicle", round(grand_km / max(len(routes), 1), 2)),
        ("Cost per stop (PLN)", round(grand_cost / max(grand_stops, 1), 2)),
        ("Report generated", datetime.now().strftime("%Y-%m-%d %H:%M:%S")),
    ]

    for i, (label, value) in enumerate(stats, 3):
        fill = "D6E4F0" if i % 2 == 0 else "FFFFFF"
        _style(ws3.cell(row=i, column=1, value=label), fill=fill, bold=True)
        _style(ws3.cell(row=i, column=2, value=value), fill=fill)

    wb.save(output_path)
    print(f"  Excel report saved -> {output_path}")


# ─────────────────────────────────────────────────────────────────────────────
#  ENTRY POINT
# ─────────────────────────────────────────────────────────────────────────────


def main():
    base = os.path.dirname(os.path.abspath(__file__))
    locations_file = os.path.join(base, "locations.csv")
    vehicles_file = os.path.join(base, "vehicles.csv")
    output_file = os.path.join(base, "route_report.xlsx")

    print("\n  Loading data...")
    locations = [
        Location(r)
        for r in list(csv.DictReader(open(locations_file, encoding="utf-8")))
    ]
    vehicles = [
        Vehicle(r) for r in list(csv.DictReader(open(vehicles_file, encoding="utf-8")))
    ]

    customers = [l for l in locations if not l.is_depot]
    print(f"  Locations : {len(customers)} customers + 1 depot")
    print(f"  Vehicles  : {len(vehicles)}")

    print("  Building distance matrix...")
    dist_matrix = build_distance_matrix(locations)

    print("  Running optimisation (Nearest Neighbour + 2-opt)...")
    routes, unassigned = assign_all_routes(vehicles, locations, dist_matrix)

    if unassigned:
        print(
            f"\n  WARNING: {len(unassigned)} stop(s) unassigned "
            f"(fleet capacity exceeded):"
        )
        for loc in unassigned:
            print(f"    - {loc.name} ({loc.demand_kg:.0f} kg)")

    print_report(routes, dist_matrix)

    if EXCEL_AVAILABLE:
        print("  Generating Excel report...")
        generate_excel(routes, dist_matrix, output_file)
    else:
        print("  SKIP: install openpyxl first (pip install openpyxl)")

    print("\n  Done.\n")


if __name__ == "__main__":
    main()
