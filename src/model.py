# src/model.py

import os
import sys
import time
from collections import defaultdict, deque
import itertools

import pulp

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from data_io import load_instance


def build_explosion(data):
    """
    Returns explosion[i][f] = units of FG f that correspond to one unit of item i's own production, 
        for every item i and every FG f from which i is reachable (directly or indirectly) via the BOM.

    explosion[f][f] = 1.0 for every FG f (an FG "explodes" to exactly itself at a 1:1 ratio).
    """
    explosion = defaultdict(lambda: defaultdict(float))
    for f in data.FG:
        explosion[f][f] = 1.0

    # topological order
    indeg = defaultdict(int)
    for i in data.ITEMS:
        indeg.setdefault(i, 0)
    for p in data.ITEMS:
        for (child, req) in data.bom_child.get(p, []):
            indeg[child] += 1

    topo = []
    q = deque([i for i in data.ITEMS if indeg[i] == 0])
    indeg_work = dict(indeg)
    while q:
        n = q.popleft()
        topo.append(n)
        for (child, req) in data.bom_child.get(n, []):
            indeg_work[child] -= 1
            if indeg_work[child] == 0:
                q.append(child)

    for parent in topo:
        for (child, req) in data.bom_child.get(parent, []):
            for f, factor in explosion[parent].items():
                explosion[child][f] += factor * req

    return explosion


def compute_tight_bigm(data):
    """
    Returns tight_M[(i, t)] = total remaining requirement for produced item i (FG or SF) from week t through the end of the horizon T, following

    For a FG f: tight_M[(f,t)] = sum_{k=t}^{T} d[(f,k)]  (its own remaining external demand).

    For a SF i: tight_M[(i,t)] = sum over every FG f reachable from i, of explosion[i][f] * (f's own remaining external demand from t to T).
    """
    explosion = build_explosion(data)
    T = data.T

    # remaining external demand for each FG, from week t through T
    fg_remaining = {}
    for f in data.FG:
        for t in range(1, T + 1):
            fg_remaining[(f, t)] = sum(data.demand.get((f, k), 0) for k in range(t, T + 1))

    tight_M = {}
    for i in data.PRODUCED:  # FG + SF
        for t in range(1, T + 1):
            total = 0.0
            for f, factor in explosion[i].items():
                if factor > 0:
                    total += factor * fg_remaining[(f, t)]
            tight_M[(i, t)] = max(total, 1.0)  # avoid a zero bound in edge cases

    return tight_M


def compute_weekly_capacity_bigm(data, item_i, station_s, K=3):
    """
    Compute per-week capacity-aware Big-M for item i at station s.
    Considers that at most K items share the station per week. The max production for i is 
        when i is produced along with (K-1) other items that have the smallest (setup + min_lot * unit_time), 
        leaving maximum remaining time for i.
    """
    max_time = data.regular_capacity[station_s] + data.overtime_capacity[station_s]
    
    # if only this item is produced
    if data.unit_prod_time[item_i, station_s] == 0:
        return float('inf')
    
    max_if_alone = (max_time - data.setup_time[item_i, station_s]) / data.unit_prod_time[item_i, station_s]
    
    # get eligible items at this station
    eligible_items = [i for i in data.ITEMS if (i, station_s) in data.eligible_pairs]
    
    if len(eligible_items) <= 1:
        return max_if_alone
    
    # compute min_time for each eligible item (setup + min_lot * unit_time)
    min_times = {}
    for i in eligible_items:
        min_times[i] = data.setup_time[i, station_s] + data.min_lot_size[i, station_s] * data.unit_prod_time[i, station_s]
    
    # sort by min_time, take K-1 smallest OTHER than item_i
    other_items = [i for i in eligible_items if i != item_i]
    other_items_sorted = sorted(other_items, key=lambda i: min_times[i])
    
    # sum of min_times for K-1 other items (or all if fewer)
    num_others = min(K - 1, len(other_items_sorted))
    time_for_others = sum(min_times[i] for i in other_items_sorted[:num_others])
    
    # eemaining time for item_i
    remaining_time = max_time - data.setup_time[item_i, station_s] - time_for_others
    
    if remaining_time <= 0:
        # even min_lot of others + setup_i exceeds capacity
        return max_if_alone
    
    max_with_sharing = remaining_time / data.unit_prod_time[item_i, station_s]
    
    return max(max_if_alone, max_with_sharing)


def build_model(data, relax=False):
    T = data.T
    periods = list(range(1, T + 1))
    periods_with_0 = list(range(0, T + 1))

    prob = pulp.LpProblem("MPS_MILP", pulp.LpMinimize)

    # ----- Decision variables -----
    var_cat = "Continuous" if relax else "Binary"
    int_cat = "Continuous" if relax else "Integer"

    # production quantities for item i at station s in week t
    prod = { (i, s, t): pulp.LpVariable(name=f"prod_{i}_{s}_{t}", lowBound=0, cat="Continuous") for (i,s) in data.eligible_pairs for t in periods }
    
    # setup status for item i at station s in week t
    y_setup = { (i,s,t): pulp.LpVariable(name=f"setup_{i}_{s}_{t}", lowBound=0, upBound=1, cat=var_cat) for (i,s) in data.eligible_pairs for t in periods }    
    
    # inventory of item i at the END of week t
    inv = { (i,t): pulp.LpVariable(name=f"inv_{i}_{t}", lowBound=0, upBound=data.max_storage[i], cat="Continuous") for i in data.ITEMS for t in periods_with_0 }
    
    # backlog of finished good f at the end of week t
    backlog = { (i,t): pulp.LpVariable(name=f"backlog_{i}_{t}", lowBound=0, cat="Continuous") for i in data.FG for t in periods_with_0 }
    
    # quantity of raw material r purchased/delivered in week t
    procure = { (i,t): pulp.LpVariable(name=f"proc_{i}_{t}", lowBound=0, cat="Continuous") for i in data.RM for t in periods }
    
    # overtime hours used at station s in week t
    overtime = { (s,t): pulp.LpVariable(name=f"ot_{s}_{t}", lowBound=0, cat="Continuous") for s in data.STATIONS for t in periods }
    
    # number of craftsmen assigned to craft family fam in week t (integer, 0 <= cft <= data.num_craftsmen[fam])
    craftsmen = { (fam,t): pulp.LpVariable(name=f"cft_{fam}_{t}", lowBound=0, upBound=data.num_craftsmen[fam], cat=int_cat) for fam in data.CRAFT_FAMILIES for t in periods }
    
    # number of jig sets assigned to finishing station s in week t
    jig = { (s,t): pulp.LpVariable(name=f"jig_{s}_{t}", lowBound=0, cat=int_cat) for s in data.FIN_STATIONS for t in periods }
    
    # ----- Objective -----
    # Minimize: sum of holding cost + backlog cost + production cost + overtime cost
    prob += pulp.lpSum([
        data.holding_cost[i] * inv[i, t] for i in data.ITEMS for t in periods
    ] + [
        data.backlog_cost[i] * backlog[i, t] for i in data.FG for t in periods
    ] + [
        prod[i, s, t] * (data.unit_prod_cost[i, s] + data.unit_prod_time[i, s] * data.base_hourly_rate[s]) for (i, s) in data.eligible_pairs for t in periods
    ] + [
        overtime[s, t] * (data.base_hourly_rate[s] * (data.overtime_multiplier[s] - 1.0)) for s in data.STATIONS for t in periods 
    ]), "Total_Cost"

    # ----- Constraints -----
    # initial inventory
    for i in data.ITEMS:
        prob += (inv[i, 0] == data.initial_inventory[i], f"Init_Inv_{i}")

    # zero backlog in the beginning and the end of horizon
    for i in data.FG:
        prob += (backlog[i, 0] == 0, f"Init_Backlog_{i}")
        prob += (backlog[i, T] == 0, f"End_Backlog_{i}")

    # flow conservation -- FG
    for i in data.FG:
        for t in periods:
            prod_in = pulp.lpSum(prod[i, s, t] for s in data.eligible_stations.get(i, []))
            demand_out = data.demand.get((i, t), 0)
            prob += (inv[i, t] - backlog[i, t] == prod_in - demand_out + inv[i, t-1] - backlog[i, t-1], f"Flow_FG_{i}_{t}")

    # flow conservation -- SF
    for i in data.SF:
        for t in periods:
            prod_in = pulp.lpSum(prod[i, s, t] for s in data.eligible_stations.get(i, []))
            dep_demand = pulp.lpSum(
                req * prod[parent, s, t]
                for (parent, req) in data.bom_parents.get(i, [])
                for s in data.eligible_stations.get(parent, [])
            )
            prob += (inv[i, t] == prod_in - dep_demand + inv[i, t-1], f"Flow_SF_{i}_{t}")

    # flow conservation -- RM
    for i in data.RM:
        for t in periods:
            dep_demand = pulp.lpSum(
                req * prod[parent, s, t]
                for (parent, req) in data.bom_parents.get(i, [])
                for s in data.eligible_stations.get(parent, [])
            )
            prob += (inv[i, t] == procure[i, t] - dep_demand + inv[i, t-1], f"Flow_RM_{i}_{t}")
            
            # maximum weekly supply of raw material 
            prob += (procure[i, t] <= data.rm_weekly_supply_cap[i], f"RM_Cap_{i}_{t}")
        
    # station capacity
    for s in data.STATIONS:
        for t in periods:
            cap_used = pulp.lpSum(data.unit_prod_time[i, s] * prod[i, s, t] + data.setup_time[i, s] * y_setup[i, s, t] for i in data.ITEMS if (i, s) in data.eligible_pairs)
            prob += (cap_used <= data.regular_capacity[s] + overtime[s, t], f"Stat_Cap_{s}_{t}")
            
            # maximum overtime capacity
            prob += (overtime[s, t] <= data.overtime_capacity[s], f"OT_Cap_{s}_{t}")

    tight_M = compute_tight_bigm(data)

    # setup linking
    K = 3
    for (i, s) in data.eligible_pairs:
        for t in periods:
            max_time = data.regular_capacity[s] + data.overtime_capacity[s]

            # Tightening 1: Subtract setup time from available capacity (station dedicated to i)
            m_cap_time = (max_time - data.setup_time[i, s]) / data.unit_prod_time[i, s]

            # Tightening 1b: Per-week capacity considering K-item sharing
            m_cap_time_shared = compute_weekly_capacity_bigm(data, i, s, K)

            # Tightening 2 (demand-based, BOM-aware): total remaining requirement for item i from t through T, 
            # including dependent demand pulled down from every downstream FG.
            m_cap_demand = tight_M[(i, t)]

            # Take minimum of all three bounds
            m_candidate = min(m_cap_time, m_cap_time_shared, m_cap_demand)
            # Ensure Big-M is at least the minimum lot size to avoid infeasibility
            big_M = max(m_candidate, data.min_lot_size[i, s])

            prob += (prod[i, s, t] <= big_M * y_setup[i, s, t], f"Setup_Link_{i}_{s}_{t}")
            prob += (prod[i, s, t] >= data.min_lot_size[i, s] * y_setup[i, s, t], f"Min_Lot_{i}_{s}_{t}")
    
    # mode constraints -- at most K items per station per week
    for s in data.STATIONS:
        for t in periods:
            prob += (pulp.lpSum(y_setup[i, s, t] for i in data.ITEMS if (i, s) in data.eligible_pairs) <= K, f"Mode_Constraint_{s}_{t}")

    # craftsmen constraint
    for c in data.CRAFT_FAMILIES:
        for t in periods:
            c_items = [i for i in data.SF if data.craft_family_of.get(i) == c]
            hours_used = pulp.lpSum(data.unit_prod_time[i, s] * prod[i, s, t] for i in c_items for s in data.eligible_stations.get(i, []))
            prob += (hours_used <= data.craftsman_rate[c] * craftsmen[c, t], f"Cft_Cap_{c}_{t}")
    
    # jig set constraint
    for t in periods:
        prob += (pulp.lpSum(jig[s, t] for s in data.FIN_STATIONS) <= data.num_jig_sets, f"Total_Jig_{t}")
        for s in data.FIN_STATIONS:
            hours_used = pulp.lpSum(data.unit_prod_time[i, s] * prod[i, s, t] for i in data.FG if (i, s) in data.eligible_pairs)
            prob += (hours_used <= jig[s, t] * data.jig_rate, f"Jig_Cap_{s}_{t}")
    
    # ----- Results ----
    prob.writeLP("model.lp")
    return prob, dict(prod=prod, y_setup=y_setup, inv=inv, backlog=backlog, procure=procure, overtime=overtime, craftsmen=craftsmen, jig=jig)


def solve(data, time_limit=180, verbose=True, relax=False):
    prob, variables = build_model(data, relax=relax)

    t0 = time.time()

    import os
    log_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "highs_solve.log")
    solver = pulp.HiGHS(
        msg=verbose,
        timeLimit=time_limit,
        threads=4,
        log_file=log_path,
        presolve='on',
        parallel='on',
    )
    prob.solve(solver)
    elapsed = time.time() - t0

    status = pulp.LpStatus[prob.status]
    obj = pulp.value(prob.objective)
    print(f"\n[RESULTS] Status: {status}  |  Objective: ${obj:,.2f}  |  Time: {elapsed:.1f}s")

    if elapsed >= time_limit - 0.5:
        print("NOTE: hit the time limit - solution may NOT be proven optimal.")
    return prob, variables, data


if __name__ == "__main__":
    prob, variables, data = solve(time_limit=180)