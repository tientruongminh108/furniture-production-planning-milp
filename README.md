# Multi-Level Production Planning for Furniture

This project builds a Mixed-Integer Linear Programming (MILP) model to solve a multi-level production planning problem for a furniture manufacturer, over a rolling weekly horizon.

## What included in this model?
### Decision Variables

The model will need to answer:
- **Production qty** - for every finished good (FG) or sub-assembly (SF) and every station capable of making it, how much of that item to produce there in a given week?
- **Setup** - for every item/station pair and every week, whether that station is set up to run that item at all that week?
- **Inventory** - the ending inventory of every item (FG, SF, or raw material) at every week, carried forward from the previous week's ending inventory?
- **Backlog** - for every finished good and every week, how much demand is left unmet and carried forward?
- **Procurement** - for every raw material (RM) and every week, how much to order from suppliers, subject to a weekly supply cap?
- **Overtime** - for every station and every week, how many overtime hours are used beyond regular capacity, subject to a weekly overtime cap?
- **Craftsmen allocation** - for every craft family and every week, how many craftsmen from that family are assigned?
- **Jig allocation** - for every finishing station and every week, how many jig sets are assigned there?

### Objective Function
The model minimizes total weekly cost across the horizon, which is the sum of: `Production cost`, `Overtime cost`, `Holding cost`, and `Backlog cost`

### Constraints
- **Multi-item station mode** - in any given week, a station can be set up for at most three items; once a station is set up for an item that week, it is committed to running that item (a station cannot switch items mid-week).
- **Minimum lot size** - if an item is produced at a station in a given week, its production quantity must meet or exceed the specified minimum lot size for that item-station pair.
- **Process station capacity** - for each station and week, total setup time plus total production time cannot exceed the station's available hours (regular capacity plus authorized overtime).
- **Overtime upper bound** - weekly overtime hours utilized at any station cannot exceed its maximum allowable weekly overtime limit.
- **Shared craftsmen capacity** - total fabrication hours across all sub-assemblies in a craft family during a week cannot exceed the capacity provided by the craftsmen assigned to that family.
- **Shared jig set capacity** - total finished-goods output hours at a finishing station in a week cannot exceed the capacity provided by the jig sets assigned to that station.
- **Total jig set availability** - the total number of jig sets distributed across all finishing stations in any week cannot exceed the plant's total jig set pool (5 sets).
- **Demand fulfillment & inventory balance** - inventory of finished goods, sub-assemblies, and raw materials follows standard flow conservation across consecutive weeks, accounting for production, demand/BOM consumption, and opening inventory; finished goods additionally carry backlog (unmet demand carried forward) in this balance.
- **BOM-based component consumption** - producing a parent item (FG or SF) consumes sub-assemblies and raw materials according to the strict ratios defined in the Bill of Materials.
- **Raw material procurement limit** - weekly order quantities for each raw material are capped by the respective supplier's maximum weekly deliverable limit.
- **Storage capacity limit** - ending inventory for any item (FG, SF, or RM) at the end of each week cannot exceed its maximum warehouse storage capacity.
- **Horizon-end zero backlog** - while finished goods can be backlogged in intermediate weeks (incurring penalty costs), all backlog must be fully cleared by the end of week 12.

## Repo Structure

```
.
├── src/
│   ├── data_io.py        # read input CSVs / write output Excel
│   ├── model.py          # MILP model (PuLP)
│   └── run.py            # CLI runner (read -> solve -> write)
│
├── outputs/
│   └── Master_Production_Plan.xlsx
│
├── requirements.txt
└── README.md

```

## Output (`outputs/Master_Production_Plan.xlsx`)

| Sheet | Contents |
|-------|----------|
| **Executive_Summary** | cost breakdown (production, holding, backlog, overtime); KPIs: OTIF %, total backlog, total overtime hrs |
| **Station_Schedule** | grid: item + qty per station-week; overtime hours matrix |
| **Resource_Allocation** | craftsmen deployment per family-week; jig set deployment per station-week |
| **Production_and_Inventory** | opening inv, production (FG and SF only), procurement (RM only), demand (FG), BOM consumption (SF and RM), ending inv, backlog (FG) |
| **Procurement_Plan** | weekly RM orders vs. supplier weekly caps |

### Executive Summary
![Executive Summary](outputs/images/executive_summary.PNG)

### Station Schedule
![Station Schedule](outputs/images/station_schedule_1.PNG)

![Station Schedule](outputs/images/station_schedule_2.PNG)

### Resource Allocation
![Resource Allocation](outputs/images/resource_allocation.PNG)

### Production and Inventory
![Production and Inventory](outputs/images/production_and_inventory.PNG)

### Procurement Plan
![Procurement Plan](outputs/images/procurement_plan.PNG)

## Solver Settings
- HiGHS via PuLP
- time limit: 180s (default, configurable via `--time-limit` in `run.py`)

## License & Attribution
All input datasets are synthetic and anonymized for demonstration purposes only.