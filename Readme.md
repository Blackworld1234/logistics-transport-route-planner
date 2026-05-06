# Transport Route Planner

Multi-vehicle delivery route optimisation tool built for real-world logistics operations.

## What it does

Takes a list of delivery locations and a vehicle fleet, then calculates the most efficient routes using:

- **Nearest Neighbour** construction — builds initial routes greedily
- **2-opt local search** — iteratively reverses route segments to eliminate crossing edges and reduce total distance
- **Capacity constraints** — respects each vehicle's maximum load (kg)
- **Priority ordering** — urgent deliveries are always seeded first
- **Time window display** — shows accepted delivery windows per stop

Outputs a console report and a formatted **3-sheet Excel report**.

## Requirements

- Python 3.8+
- openpyxl (for Excel output)

```bash
pip install -r requirements.txt
```

## Quick start

```bash
# Clone and run
git clone https://github.com/Blackworld1234/transport-route-planner.git
cd transport-route-planner
pip install -r requirements.txt
python route_planner.py
```

## Input files

### `locations.csv`
| Field | Description |
|---|---|
| id | Unique integer; 0 = depot |
| name | Location name |
| address | Street address |
| lat / lon | Coordinates (WGS84) |
| demand_kg | Delivery weight |
| time_window_open / close | HH:MM format |
| priority | `urgent` / `high` / `normal` |
| contact | Contact person |

### `vehicles.csv`
| Field | Description |
|---|---|
| id | Vehicle identifier |
| name / plate | Vehicle info |
| capacity_kg | Max payload |
| cost_per_km | Transport cost rate |
| driver | Driver name |
| shift_start / shift_end | HH:MM format |

## Output

**Console** — full route breakdown per vehicle with distance, load utilisation, and cost.

**`route_report.xlsx`** — 3 sheets:
- **Route Details** — every stop with priority colour-coding (🔴 urgent / 🟡 high / 🟢 normal)
- **Fleet Summary** — totals per vehicle including utilisation %
- **Optimisation Stats** — algorithm used, total km, cost per stop

## Example output

```
Vehicle : Volvo FH 460  |  WR 12345  |  Driver: Andriy Bondarenko
──────────────────────────────────────────────────────────────────
DEPOT                          TW: 06:00-22:00
                               -> 1.1 km
🔴 Selgros Wholesale           TW: 07:00-13:00    650 kg
                               -> 2.3 km
🟡 Leroy Merlin Bielany        TW: 09:00-17:00    780 kg
──────────────────────────────────────────────────────────────────
Distance: 26.2 km  |  Load: 3250/3500 kg (93%)  |  Cost: 73.38 PLN
```

## Algorithm notes

The **2-opt** improvement heuristic is a standard technique used in commercial logistics software (e.g. as a component in OR-Tools, OptimoRoute, Routific). It runs until no further improvement is found or the iteration limit is reached (`max_iter=1000`).

For small-to-medium fleets (up to ~30 stops per vehicle), 2-opt typically finds near-optimal solutions in milliseconds.

## Author

Andrii Shapovalov — Logistics & Supply Chain Operations  
[linkedin.com/in/andrii-shapovalov-96878b247](https://linkedin.com/in/andrii-shapovalov-96878b247)