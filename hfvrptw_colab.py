"""
=====================================================================================================
 HFVRPTW + MILP  —  Daily fleet composition, routing and schedule for GT distribution (DC Tangerang)
 Single-file version for Google Colab.
=====================================================================================================

HOW TO RUN IN GOOGLE COLAB
---------------------------
  Cell 1:   from google.colab import files
            files.upload()                      # upload hfvrptw_colab.py and HFVRPTW_Input_Template.xlsx
  Cell 2:   %run hfvrptw_colab.py --input HFVRPTW_Input_Template.xlsx
  (Missing packages ortools / folium / openpyxl are installed automatically.)
  At the end a zip with all outputs is downloaded (Colab) or written to ./hfvrptw_output/.

WHAT IT DOES
------------
  1. Reads the Excel template: Parameters, Fleet, Customers, Orders, Actual_Trips.
  2. Pre-processing: time windows -> minutes, service time = base + per_box * (volume / cd3_per_box),
     orders of the same customer on the same day are merged, an order bigger than the biggest allowed
     truck is split ("Split Order").
  3. Distance / travel-time matrix (haversine x detour factor / speed, or OSRM).
  4. STAGE 1 — MILP (fleet composition, per day): assigns every order to a trip of a vehicle class it is
     allowed to use (customer constraint) without exceeding the volume capacity, minimising the total
     capacity dispatched (= maximising %VSO) and then the number of trips.
  5. STAGE 2 — HFVRPTW (routing + schedule, per day, Google OR-Tools): heterogeneous trucks, each truck may
     do several trips per day (ritase) with a loading time at the DC between trips; every arrival inside the
     store's opening hours (minus a safety buffer); access constraint; capacity; shift length.
     Objective (weights, NOT money): capacity dispatched (VSO) >> number of trucks >> external-vendor trucks
     >> travel time. Orders that cannot be delivered on their day are carried over to the next day.
  6. Indicators (Kinerja Operasional Distribusi) for Actual (As-Is) vs Thesis (To-Be):
        Delivery Time (SO -> shipment lag, days), % Redelivery, % VSO, Ritase, Vehicle Utilization (time).
     % Redelivery of the thesis plan is estimated by a Monte-Carlo replay of the planned routes with random
     travel and service times (share of volume arriving after the store has closed).
  7. Writes an Excel report and one Folium map per day.

NOTE: OR-Tools routing (stage 2) is a metaheuristic: very good solutions, no proof of optimality.
      Stage 1 is solved as an exact MILP (SCIP / CBC) within its time limit.
"""

# ============================================================================================== 0. SETUP
import sys, subprocess, importlib, os, math, time, argparse, zipfile, datetime as dt, warnings

def _ensure(pkgs):
    for mod, pip_name in pkgs.items():
        try:
            importlib.import_module(mod)
        except ImportError:
            print(f"installing {pip_name} ...")
            subprocess.check_call([sys.executable, "-m", "pip", "install", "-q", pip_name])

_ensure({"ortools": "ortools", "folium": "folium", "openpyxl": "openpyxl"})

import numpy as np
import pandas as pd
from ortools.constraint_solver import pywrapcp, routing_enums_pb2
from ortools.linear_solver import pywraplp
import folium
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

warnings.filterwarnings("ignore", category=UserWarning)
IN_COLAB = "google.colab" in sys.modules
UNSERVED_PENALTY = 10_000_000


def log(msg):
    print(msg, flush=True)


# ============================================================================================== 1. READ EXCEL
def _find_header(raw, first_col):
    for i in range(min(len(raw), 30)):
        if str(raw.iat[i, 0]).strip().lower() == first_col.lower():
            return i
    raise ValueError(f"header '{first_col}' not found")


def read_table(path, sheet, first_col, str_cols=()):
    raw = pd.read_excel(path, sheet_name=sheet, header=None, dtype=object)
    h = _find_header(raw, first_col)
    df = raw.iloc[h + 1:].copy()
    df.columns = [str(c).strip() for c in raw.iloc[h]]
    df = df.loc[:, [c for c in df.columns if c and c != "nan"]]
    df = df[df[first_col].notna() & (df[first_col].astype(str).str.strip() != "")]
    for c in str_cols:
        if c in df:
            df[c] = df[c].map(_as_id)
    return df.reset_index(drop=True)


def _as_id(v):
    if v is None or (isinstance(v, float) and math.isnan(v)):
        return None
    if isinstance(v, (int, np.integer)) or (isinstance(v, float) and float(v).is_integer()):
        return str(int(v))
    return str(v).strip()


def parse_time(v):
    """-> minutes after midnight. Accepts '08:30', '8.30', 8.3 (hh.mm), Excel time (datetime.time / fraction of day)."""
    if v is None or (isinstance(v, float) and math.isnan(v)) or str(v).strip() in ("", "nan", "NaT"):
        return None
    if isinstance(v, dt.time):
        return v.hour * 60 + v.minute
    if isinstance(v, (dt.datetime, pd.Timestamp)):
        return v.hour * 60 + v.minute
    s = str(v).strip()
    if ":" in s:
        h, m = s.split(":")[:2]
        return int(h) * 60 + int(float(m))
    x = float(s.replace(",", "."))
    if 0 < x < 1:                                # Excel fraction of a day
        return int(round(x * 1440))
    h = int(x)
    return h * 60 + int(round((x - h) * 100))    # hh.mm style (8.3 = 08:30)


def fmt_time(m):
    if m is None or (isinstance(m, float) and math.isnan(m)):
        return ""
    m = int(round(m))
    return f"{m // 60:02d}:{m % 60:02d}"


class Params(dict):
    __getattr__ = dict.__getitem__


def read_inputs(path):
    p = read_table(path, "Parameters", "Key")
    P = Params()
    for _, r in p.iterrows():
        k, v = str(r["Key"]).strip(), r["Value"]
        P[k] = v
    for k in ("DEPOT_LAT", "DEPOT_LON", "DELIVERY_OFFSET_DAYS", "SHIFT_HOURS", "DC_LOADING_MIN", "MAX_RITASE", "SERVICE_BASE_MIN",
              "SERVICE_MIN_PER_BOX", "CD3_PER_BOX", "CLOSING_BUFFER_MIN", "AVG_SPEED_KMH", "DETOUR_FACTOR", "WEIGHT_CAPACITY_PER_CD3",
              "WEIGHT_TRUCK_ACTIVATION", "WEIGHT_EXTERNAL_TRUCK", "WEIGHT_TRAVEL_PER_MIN", "EXTRA_TRUCKS_PER_CLASS", "MILP_TIME_LIMIT_S",
              "ROUTING_TIME_LIMIT_S", "TARGET_VSO", "TARGET_REDELIVERY", "TARGET_DT_DAYS", "TARGET_UTILIZATION", "MC_REPLICATIONS",
              "MC_TRAVEL_CV", "MC_SERVICE_CV", "RANDOM_SEED"):
        P[k] = float(P[k])
    for k in ("EARLIEST_DEPARTURE", "LATEST_FIRST_DEPARTURE"):
        P[k] = parse_time(P[k])
    for k in ("PLANNING_MODE", "MATRIX_PROVIDER", "DEMO_FILL_MISSING"):
        P[k] = str(P[k]).strip().upper()
    P["DEPOT_NAME"] = str(P.get("DEPOT_NAME", "DC"))
    P["OSRM_URL"] = str(P.get("OSRM_URL", "https://router.project-osrm.org")).rstrip("/")

    fl = read_table(path, "Fleet", "Class")
    fleet = pd.DataFrame({
        "cls": fl["Class"].astype(str).str.strip(),
        "rank": fl["Size_Order"].astype(float).astype(int),
        "weight_ton": fl["Weight_ton"].astype(float),
        "cap": fl["Capacity_cd3"].astype(float),
        "internal": pd.to_numeric(fl["Internal_Units"], errors="coerce").fillna(0).astype(int),
        "allow_ext": fl["Allow_External_Vendor"].astype(str).str.upper().str.startswith("Y"),
        "max_ext": pd.to_numeric(fl["Max_External_Units"], errors="coerce").fillna(0).astype(int),
    }).sort_values("rank").set_index("cls")

    cu = read_table(path, "Customers", "Cust_ID", str_cols=["Cust_ID"])
    cust = pd.DataFrame({
        "cust_id": cu["Cust_ID"], "tzone": cu.get("Tzone"), "region": cu.get("Region"),
        "constraint": cu["Constraint"].astype(str).str.strip(),
        "lat": pd.to_numeric(cu["Latitude"], errors="coerce"), "lon": pd.to_numeric(cu["Longitude"], errors="coerce"),
        "open": cu["Open_Time"].map(parse_time), "close": cu["Close_Time"].map(parse_time),
    }).drop_duplicates("cust_id").set_index("cust_id")

    od = read_table(path, "Orders", "Order_No", str_cols=["Order_No", "Cust_ID", "Actual_Trip_ID"])
    orders = pd.DataFrame({
        "order_no": od["Order_No"], "so_date": pd.to_datetime(od["SO_Date"]).dt.normalize(),
        "actual_ship_date": pd.to_datetime(od["Actual_Ship_Date"], errors="coerce").dt.normalize(),
        "cust_id": od["Cust_ID"], "volume": pd.to_numeric(od["Volume_cd3"], errors="coerce"),
        "actual_trip_id": od.get("Actual_Trip_ID"),
    })
    orders = orders[orders.volume > 0].reset_index(drop=True)

    tr = read_table(path, "Actual_Trips", "Trip_ID", str_cols=["Trip_ID", "License_Num"])
    trips = pd.DataFrame({
        "trip_id": tr["Trip_ID"], "date": pd.to_datetime(tr["Ship_Date"]).dt.normalize(), "plate": tr["License_Num"],
        "equipment": tr.get("Equipment_Type"), "cls": tr["Class"].astype(str).str.strip(),
        "volume": pd.to_numeric(tr["Volume_cd3"], errors="coerce"), "n_cust": pd.to_numeric(tr["Count_Cust"], errors="coerce"),
        "dt_max_lag": pd.to_numeric(tr.get("DT_Max_Lag_days"), errors="coerce"),
        "redel_cd3": pd.to_numeric(tr.get("Redelivery_cd3"), errors="coerce"),
        "depart": tr.get("Departure_Time", pd.Series([None] * len(tr))).map(parse_time),
        "ret": tr.get("Return_Time", pd.Series([None] * len(tr))).map(parse_time),
        "distance_km": pd.to_numeric(tr.get("Distance_km"), errors="coerce"),
    })
    return P, fleet, cust, orders, trips


# ============================================================================================== 2. VALIDATE / PRE-PROCESS
def allowed_classes(constraint, fleet):
    if constraint not in fleet.index:
        return []
    r = fleet.loc[constraint, "rank"]
    return list(fleet.index[fleet["rank"] <= r])


def validate(P, fleet, cust, orders, trips, notes):
    problems = []
    unknown = sorted(set(orders.cust_id) - set(cust.index))
    if unknown:
        problems.append(f"{len(unknown)} customers in Orders are missing in Customers: {unknown[:10]}")
    used = cust.loc[cust.index.intersection(orders.cust_id.unique())]
    bad_c = used[~used.constraint.isin(fleet.index)]
    if len(bad_c):
        problems.append(f"{len(bad_c)} customers have a constraint not in Fleet: {bad_c.constraint.unique().tolist()}")
    miss_xy = used[used.lat.isna() | used.lon.isna()].index.tolist()
    miss_tw = used[used.open.isna() | used.close.isna()].index.tolist()
    bad_cls = sorted(set(trips.cls) - set(fleet.index))
    if bad_cls:
        problems.append(f"Actual_Trips has classes not in Fleet: {bad_cls}")
    if abs(P.DEPOT_LAT + 6.2) < 1e-9 and abs(P.DEPOT_LON - 106.63) < 1e-9:
        notes.append("WARNING: depot coordinates are still the template placeholder (-6.2000, 106.6300).")
    if miss_xy or miss_tw:
        msg = f"{len(miss_xy)} customers without coordinates, {len(miss_tw)} without opening hours."
        if P.DEMO_FILL_MISSING == "YES":
            notes.append("DEMO MODE: " + msg + " Filled with SYNTHETIC values -> results are for testing the code only.")
            demo_fill(cust, miss_xy, miss_tw, int(P.RANDOM_SEED))
        else:
            problems.append(msg + " Fill them in the Customers sheet (or set DEMO_FILL_MISSING = YES to test).")
    return problems, miss_xy, miss_tw


def demo_fill(cust, miss_xy, miss_tw, seed):
    rng = np.random.default_rng(seed)
    known = cust.dropna(subset=["lat", "lon"])
    cen = known.groupby("tzone")[["lat", "lon"]].mean() if len(known) else None
    base = (known.lat.mean(), known.lon.mean()) if len(known) else (-6.30, 106.73)
    for c in miss_xy:
        tz = cust.at[c, "tzone"]
        lat0, lon0 = (cen.loc[tz].values if cen is not None and tz in cen.index else base)
        cust.at[c, "lat"] = lat0 + rng.normal(0, 0.015)
        cust.at[c, "lon"] = lon0 + rng.normal(0, 0.015)
    for c in miss_tw:
        if pd.isna(cust.at[c, "open"]):
            cust.at[c, "open"] = int(rng.choice([6, 7, 8])) * 60
        if pd.isna(cust.at[c, "close"]):
            cust.at[c, "close"] = int(rng.choice([16, 17, 18, 20])) * 60


def service_time(vol, P):
    return P.SERVICE_BASE_MIN + P.SERVICE_MIN_PER_BOX * (vol / P.CD3_PER_BOX)


def planning_date(orders, P):
    if P.PLANNING_MODE == "ACTUAL":
        d = orders.actual_ship_date.fillna(orders.so_date)
    else:                                                      # "SO": deliver on SO date + offset
        d = orders.so_date + pd.to_timedelta(int(P.DELIVERY_OFFSET_DAYS), unit="D")
    return d


def make_stops(day_orders, cust, fleet, P, carried=None):
    """One stop = one customer on one day (orders merged). Oversized -> split. carried: stops from earlier days."""
    rows = []
    for cid, g in day_orders.groupby("cust_id"):
        c = cust.loc[cid]
        allowed = allowed_classes(c.constraint, fleet)
        if not allowed:
            continue
        maxcap = fleet.loc[allowed[-1], "cap"]
        dem = float(g.volume.sum())
        parts = max(1, math.ceil(dem / maxcap - 1e-9))
        olist = list(zip(g.order_no, g.so_date, g.volume))
        for k in range(parts):
            rows.append(dict(stop_id=cid + (f"#{k + 1}" if parts > 1 else ""), cust_id=cid, demand=dem / parts,
                             service=service_time(dem / parts, P), allowed=allowed, lat=c.lat, lon=c.lon,
                             open=int(c.open), close=int(c.close), constraint=c.constraint, region=c.region,
                             tzone=c.tzone, orders=olist, carried_days=0))
    st = pd.DataFrame(rows)
    if carried is not None and len(carried):
        st = pd.concat([st, carried.assign(carried_days=carried.carried_days + 1)], ignore_index=True)
    return st


# ============================================================================================== 3. MATRIX
class Matrix:
    def __init__(self, P, cust, notes):
        self.keys = ["DEPOT"] + list(cust.index)
        self.idx = {k: i for i, k in enumerate(self.keys)}
        lat = np.array([P.DEPOT_LAT] + list(cust.lat.astype(float)))
        lon = np.array([P.DEPOT_LON] + list(cust.lon.astype(float)))
        self.lat, self.lon = lat, lon
        km = None
        if P.MATRIX_PROVIDER == "OSRM":
            try:
                km, mn = self._osrm(P, lat, lon)
                notes.append(f"Travel matrix: OSRM ({P.OSRM_URL}).")
            except Exception as e:                    # noqa
                notes.append(f"OSRM failed ({e}); fell back to haversine.")
        if km is None:
            p = np.pi / 180
            a = (np.sin((lat[:, None] - lat[None, :]) * p / 2) ** 2 +
                 np.cos(lat[:, None] * p) * np.cos(lat[None, :] * p) * np.sin((lon[:, None] - lon[None, :]) * p / 2) ** 2)
            km = 2 * 6371 * np.arcsin(np.sqrt(np.clip(a, 0, 1))) * P.DETOUR_FACTOR
            mn = km / P.AVG_SPEED_KMH * 60
            notes.append(f"Travel matrix: haversine x {P.DETOUR_FACTOR} detour at {P.AVG_SPEED_KMH} km/h.")
        self.km, self.min = km, mn

    @staticmethod
    def _osrm(P, lat, lon):
        import requests
        n, B = len(lat), 40
        km, mn = np.zeros((n, n)), np.zeros((n, n))
        for i0 in range(0, n, B):
            for j0 in range(0, n, B):
                src, dst = list(range(i0, min(i0 + B, n))), list(range(j0, min(j0 + B, n)))
                ids = sorted(set(src) | set(dst))
                pos = {k: q for q, k in enumerate(ids)}
                coords = ";".join(f"{lon[k]:.6f},{lat[k]:.6f}" for k in ids)
                url = (f"{P.OSRM_URL}/table/v1/driving/{coords}?annotations=duration,distance"
                       f"&sources={';'.join(str(pos[k]) for k in src)}&destinations={';'.join(str(pos[k]) for k in dst)}")
                r = requests.get(url, timeout=90).json()
                if r.get("code") != "Ok":
                    raise RuntimeError(r.get("message", r.get("code")))
                km[np.ix_(src, dst)] = np.array(r["distances"], float) / 1000
                mn[np.ix_(src, dst)] = np.array(r["durations"], float) / 60
                time.sleep(0.3)
        return km, mn

    def sub(self, cust_ids):
        ix = [0] + [self.idx[c] for c in cust_ids]
        return self.km[np.ix_(ix, ix)], self.min[np.ix_(ix, ix)]


# ============================================================================================== 4. STAGE 1 — MILP FLEET COMPOSITION
def milp_fleet(stops, fleet, P):
    """min  Σ_t (cap_t + 1)·y_t  +  W_ext · Σ_c e_c
       s.t. Σ_t x_st = 1                      each stop in exactly one trip, only trips of allowed classes (access)
            Σ_s d_s·x_st ≤ cap_t·y_t          volume capacity
            x_st ≤ y_t ;  y_t ≥ y_t+1         linking, symmetry (same class)
            e_c ≥ Σ_t∈c y_t − internal_c·R    trips that need an external-vendor truck (R = max ritase)
            Σ_t∈c y_t ≤ (internal_c + max_ext_c)·R"""
    solver = pywraplp.Solver.CreateSolver("SCIP") or pywraplp.Solver.CreateSolver("CBC")
    slots = []
    for c in fleet.index:
        elig = stops[stops.allowed.map(lambda a: c in a)]
        if elig.empty:
            continue
        n = int(min(len(elig), math.ceil(elig.demand.sum() / fleet.loc[c, "cap"]) + 1))
        slots += [(c, k) for k in range(n)]
    y = {t: solver.BoolVar(f"y_{t[0]}_{t[1]}") for t in slots}
    x = {}
    for i, s in stops.iterrows():
        for t in slots:
            if t[0] in s.allowed:
                x[i, t] = solver.BoolVar(f"x_{i}_{t[0]}_{t[1]}")
                solver.Add(x[i, t] <= y[t])
        solver.Add(sum(x[i, t] for t in slots if (i, t) in x) == 1)
    for t in slots:
        solver.Add(sum(stops.demand[i] * x[i, t] for i in stops.index if (i, t) in x) <= fleet.loc[t[0], "cap"] * y[t])
        if t[1] > 0:
            solver.Add(y[(t[0], t[1] - 1)] >= y[t])
    # trips beyond internal units x max ritase must come from an external vendor (same priority weight as stage 2)
    R = max(1, int(P.MAX_RITASE))
    ext = {}
    for c in {t[0] for t in slots}:
        ext[c] = solver.NumVar(0, solver.infinity(), f"ext_{c}")
        nslots = sum(y[t] for t in slots if t[0] == c)
        solver.Add(ext[c] >= nslots - int(fleet.loc[c, "internal"]) * R)
        if not fleet.loc[c, "allow_ext"]:
            solver.Add(nslots <= int(fleet.loc[c, "internal"]) * R)
        else:
            solver.Add(nslots <= (int(fleet.loc[c, "internal"]) + int(fleet.loc[c, "max_ext"])) * R)
    solver.Minimize(P.WEIGHT_CAPACITY_PER_CD3 * sum((fleet.loc[t[0], "cap"] + 1) * y[t] for t in slots)
                    + P.WEIGHT_EXTERNAL_TRUCK * sum(ext.values()))
    solver.SetTimeLimit(int(P.MILP_TIME_LIMIT_S * 1000))
    st = solver.Solve()
    status = {pywraplp.Solver.OPTIMAL: "OPTIMAL", pywraplp.Solver.FEASIBLE: "FEASIBLE (time limit)"}.get(st, "NOT SOLVED")
    if status == "NOT SOLVED":
        return {}, status, np.nan
    counts = {}
    for t in slots:
        if y[t].solution_value() > 0.5:
            counts[t[0]] = counts.get(t[0], 0) + 1
    cap = sum(fleet.loc[c, "cap"] * n for c, n in counts.items())
    return counts, status, stops.demand.sum() / cap if cap else np.nan


# ============================================================================================== 5. STAGE 2 — HFVRPTW WITH RITASE
def build_trucks(stops, counts, fleet, P, extra):
    trucks = []
    for c in fleet.index:
        elig = stops.allowed.map(lambda a: c in a).sum()
        if elig == 0:
            continue
        n = int(min(elig, counts.get(c, 0) + extra))
        if n == 0:
            continue
        internal = int(fleet.loc[c, "internal"])
        for k in range(n):
            ext = k >= internal
            if ext and (not fleet.loc[c, "allow_ext"] or k - internal >= fleet.loc[c, "max_ext"]):
                break
            trucks.append(dict(cls=c, cap=float(fleet.loc[c, "cap"]), external=ext,
                               label=f"{c}-{'EXT' if ext else 'INT'}{(k - internal + 1) if ext else (k + 1):02d}"))
    return trucks


def route_day(date, stops, counts, fleet, M, P, extra):
    stops = stops.reset_index(drop=True)
    n = len(stops)
    trucks = build_trucks(stops, counts, fleet, P, extra)
    R = max(1, int(P.MAX_RITASE))
    veh = [(ti, r) for ti in range(len(trucks)) for r in range(R)]          # virtual vehicle = (truck, ritase no.)
    if not veh:
        return None
    km, mn = M.sub(stops.cust_id)
    tt = np.rint(mn).astype(int)
    svc = [0] + [int(round(v)) for v in stops.service]
    dem = [0] + [int(math.ceil(v)) for v in stops.demand]
    mgr = pywrapcp.RoutingIndexManager(n + 1, len(veh), 0)
    rt = pywrapcp.RoutingModel(mgr)
    arc = rt.RegisterTransitCallback(lambda i, j: int(P.WEIGHT_TRAVEL_PER_MIN * tt[mgr.IndexToNode(i)][mgr.IndexToNode(j)]))
    rt.SetArcCostEvaluatorOfAllVehicles(arc)
    for v, (ti, r) in enumerate(veh):
        t = trucks[ti]
        fc = P.WEIGHT_CAPACITY_PER_CD3 * t["cap"]                              # VSO: every dispatched trip "costs" its capacity
        if r == 0:
            fc += P.WEIGHT_TRUCK_ACTIVATION + (P.WEIGHT_EXTERNAL_TRUCK if t["external"] else 0)
        rt.SetFixedCostOfVehicle(int(fc), v)
    tcb = rt.RegisterTransitCallback(lambda i, j: int(tt[mgr.IndexToNode(i)][mgr.IndexToNode(j)] + svc[mgr.IndexToNode(i)]))
    H = 24 * 60 + int(P.SHIFT_HOURS * 60)
    rt.AddDimension(tcb, H, H, False, "Time")
    T = rt.GetDimensionOrDie("Time")
    T.SetSpanCostCoefficientForAllVehicles(max(1, int(P.WEIGHT_TRAVEL_PER_MIN)))
    dcb = rt.RegisterUnaryTransitCallback(lambda i: dem[mgr.IndexToNode(i)])
    rt.AddDimensionWithVehicleCapacity(dcb, 0, [int(trucks[ti]["cap"]) for ti, _ in veh], True, "Volume")
    buf = int(P.CLOSING_BUFFER_MIN)
    for k in range(n):
        idx = mgr.NodeToIndex(k + 1)
        lo, hi = int(stops.open[k]), int(stops.close[k])
        T.CumulVar(idx).SetRange(lo, max(lo, hi - buf))                         # arrival within [open, close - buffer]
        rt.VehicleVar(idx).SetValues([-1] + [v for v, (ti, r) in enumerate(veh) if trucks[ti]["cls"] in stops.allowed[k]])
        rt.AddDisjunction([idx], UNSERVED_PENALTY)
    sv = rt.solver()
    shift, load = int(P.SHIFT_HOURS * 60), int(P.DC_LOADING_MIN)
    for ti in range(len(trucks)):
        vs = [v for v, (t2, r) in enumerate(veh) if t2 == ti]
        first = vs[0]
        T.CumulVar(rt.Start(first)).SetRange(int(P.EARLIEST_DEPARTURE), int(P.LATEST_FIRST_DEPARTURE))
        for a, b in zip(vs[:-1], vs[1:]):
            sv.Add(rt.ActiveVehicleVar(a) >= rt.ActiveVehicleVar(b))                       # ritase 2 only if ritase 1 used
            sv.Add(T.CumulVar(rt.Start(b)) >= T.CumulVar(rt.End(a)) + load * rt.ActiveVehicleVar(b))   # reload at DC
            T.CumulVar(rt.Start(b)).SetMin(int(P.EARLIEST_DEPARTURE))
        for v in vs:
            sv.Add(T.CumulVar(rt.End(v)) <= T.CumulVar(rt.Start(first)) + shift)                    # whole day within shift
    sp = pywrapcp.DefaultRoutingSearchParameters()
    sp.first_solution_strategy = routing_enums_pb2.FirstSolutionStrategy.PATH_CHEAPEST_ARC
    sp.local_search_metaheuristic = routing_enums_pb2.LocalSearchMetaheuristic.GUIDED_LOCAL_SEARCH
    sp.time_limit.FromSeconds(int(min(P.ROUTING_TIME_LIMIT_S, max(5, 3 + n / 2))))
    sol = rt.SolveWithParameters(sp)
    if sol is None:
        return None
    trips, stop_rows, served = [], [], set()
    for v, (ti, r) in enumerate(veh):
        if not rt.IsVehicleUsed(sol, v):
            continue
        t = trucks[ti]
        idx = rt.Start(v)
        start = sol.Min(T.CumulVar(idx))
        prev, seq, dist, vol, trav = 0, 0, 0.0, 0.0, 0
        while True:
            nxt = sol.Value(rt.NextVar(idx))
            node = mgr.IndexToNode(nxt)
            arr = sol.Min(T.CumulVar(nxt))
            dist += km[prev][node]
            trav += tt[prev][node]
            if rt.IsEnd(nxt):
                end = arr
                break
            k = node - 1
            seq += 1
            served.add(k)
            s = stops.iloc[k]
            vol += s.demand
            stop_rows.append(dict(date=date, truck=t["label"], vehicle_class=t["cls"], external=t["external"], ritase=r + 1, seq=seq,
                                  stop_id=s.stop_id, cust_id=s.cust_id, region=s.region, tzone=s.tzone, constraint=s.constraint,
                                  demand_cd3=s.demand, arrival_min=arr, service_min=svc[node], departure_min=arr + svc[node],
                                  open_min=s.open, close_min=s.close, slack_to_close_min=s.close - arr, lat=s.lat, lon=s.lon,
                                  carried_days=s.carried_days,
                                  dt_days_max=max((date - so).days for _, so, _ in s.orders),
                                  orders=", ".join(o for o, _, _ in s.orders)))
            prev, idx = node, nxt
        trips.append(dict(date=date, truck=t["label"], vehicle_class=t["cls"], external=t["external"], ritase=r + 1, capacity_cd3=t["cap"],
                          load_cd3=vol, vso=vol / t["cap"], n_stops=seq, depart_min=start, return_min=end, duration_min=end - start,
                          travel_min=trav, distance_km=dist))
    unserved = stops.iloc[[k for k in range(n) if k not in served]].copy()
    return pd.DataFrame(trips), pd.DataFrame(stop_rows), unserved


def solve_all(stops_by_date, fleet, M, P, cust):
    trips, stops, fleet_rows, unserved_log = [], [], [], []
    dates = sorted(stops_by_date)
    carried = None
    last = dates[-1] if dates else None
    for i, d in enumerate(dates, 1):
        st = stops_by_date[d]
        if carried is not None and len(carried):
            st = pd.concat([st, carried.assign(carried_days=carried.carried_days + 1)], ignore_index=True)
        t0 = time.time()
        counts, mstat, vso_lb = milp_fleet(st, fleet, P)
        res, extra = None, int(P.EXTRA_TRUCKS_PER_CLASS)
        for attempt in range(2):
            res = route_day(d, st, counts, fleet, M, P, extra)
            if res is not None and res[2].empty:
                break
            extra += 2
        if res is None:
            tr, sp, un = pd.DataFrame(), pd.DataFrame(), st.copy()
        else:
            tr, sp, un = res
        trips.append(tr); stops.append(sp)
        carried = un if len(un) else None
        if len(un):
            unserved_log.append(un.assign(date=d, final=(d == last)))
        fleet_rows.append(dict(date=d, n_stops=len(st), demand_cd3=st.demand.sum(), milp_status=mstat, milp_vso_upper_bound=vso_lb,
                               **{f"MILP_trips_{c}": counts.get(c, 0) for c in fleet.index},
                               **({f"Route_trips_{c}": int((tr.vehicle_class == c).sum()) for c in fleet.index} if len(tr) else {}),
                               trucks=tr.truck.nunique() if len(tr) else 0, trips=len(tr),
                               external_trucks=tr[tr.external].truck.nunique() if len(tr) else 0, unserved_stops=len(un),
                               seconds=round(time.time() - t0, 1)))
        log(f"[{i:>3}/{len(dates)}] {d.date()}  stops={len(st):>3}  MILP trips={sum(counts.values()):>2} ({mstat[:8]})  "
            f"routing: trucks={fleet_rows[-1]['trucks']:>2} trips={len(tr):>2}  carried/unserved={len(un)}  {time.time() - t0:5.1f}s")
    cat = lambda L: pd.concat([x for x in L if len(x)], ignore_index=True) if any(len(x) for x in L) else pd.DataFrame()
    return cat(trips), cat(stops), pd.DataFrame(fleet_rows), cat(unserved_log)


# ============================================================================================== 6. ACTUAL (AS-IS) EVALUATION
def tsp_route(M, cust_ids):
    """Nearest neighbour + 2-opt on the actual trip's customers (order unknown) -> estimated sequence."""
    ids = list(dict.fromkeys(cust_ids))
    if not ids:
        return [], 0.0, 0.0
    ix = [0] + [M.idx[c] for c in ids]
    D = M.min[np.ix_(ix, ix)]
    route, left = [0], set(range(1, len(ix)))
    while left:
        j = min(left, key=lambda q: D[route[-1], q]); route.append(j); left.remove(j)
    route.append(0)
    improved = True
    while improved:
        improved = False
        for a in range(1, len(route) - 2):
            for b in range(a + 1, len(route) - 1):
                if D[route[a - 1], route[b]] + D[route[a], route[b + 1]] < D[route[a - 1], route[a]] + D[route[b], route[b + 1]] - 1e-9:
                    route[a:b + 1] = route[a:b + 1][::-1]; improved = True
    K = M.km[np.ix_(ix, ix)]
    mins = sum(D[route[q], route[q + 1]] for q in range(len(route) - 1))
    kms = sum(K[route[q], route[q + 1]] for q in range(len(route) - 1))
    return [ids[q - 1] for q in route[1:-1]], mins, kms


def evaluate_actual(trips, orders, fleet, M, P, notes):
    t = trips.copy()
    t["capacity_cd3"] = t.cls.map(fleet.cap)
    t["vso"] = t.volume / t.capacity_cd3
    est_dur, est_km = [], []
    for _, r in t.iterrows():
        o = orders[orders.actual_trip_id == r.trip_id]
        if o.empty:
            est_dur.append(np.nan); est_km.append(np.nan); continue
        seq, mins, kms = tsp_route(M, o.cust_id)
        svc = sum(service_time(v, P) for v in o.groupby("cust_id").volume.sum())
        est_dur.append(mins + svc); est_km.append(kms)
    t["est_duration_min"], t["est_distance_km"] = est_dur, est_km
    have_times = t.depart.notna() & t.ret.notna()
    t["duration_min"] = np.where(have_times, (t.ret - t.depart) % 1440, t.est_duration_min)
    t["duration_source"] = np.where(have_times, "Departure/Return time", "Estimated (best sequence)")
    if not have_times.all():
        notes.append(f"Actual trip duration estimated for {int((~have_times).sum())} trips (no departure/return time): "
                     "customers visited in the shortest sequence, so the As-Is utilization is an optimistic estimate.")
    if t.dt_max_lag.isna().any():
        lag = orders.assign(l=(orders.actual_ship_date - orders.so_date).dt.days).groupby("actual_trip_id").l.max()
        t["dt_max_lag"] = t.dt_max_lag.fillna(t.trip_id.map(lag))
    # truck-day (plate per date)
    g = t.groupby(["date", "plate"])
    trucks = pd.DataFrame({"vehicle_class": g.cls.first(), "ritase": g.size(), "load_cd3": g.volume.sum(),
                           "working_min": g.duration_min.sum() + (g.size() - 1) * P.DC_LOADING_MIN}).reset_index()
    trucks["utilization"] = trucks.working_min / (P.SHIFT_HOURS * 60)
    return t, trucks


# ============================================================================================== 7. MONTE-CARLO REDELIVERY RISK
def mc_redelivery(trips, stops, M, P):
    """Replay the planned schedule many times with random travel (lognormal, CV) and service times.
       Late = arrival after the store's real closing time -> counted as redelivery volume.
       A delay in ritase 1 pushes ritase 2 (next trip starts at max(planned start, actual return + loading))."""
    reps = int(P.MC_REPLICATIONS)
    if stops.empty or reps <= 0:
        return dict(mean=np.nan, p95=np.nan, late_stop_share=np.nan), pd.DataFrame()
    rng = np.random.default_rng(int(P.RANDOM_SEED))
    st_ = math.sqrt(math.log(1 + P.MC_TRAVEL_CV ** 2)); ss_ = math.sqrt(math.log(1 + P.MC_SERVICE_CV ** 2))
    late_vol, late_cnt = np.zeros(reps), np.zeros(reps)
    per_stop = []
    tot_vol, n_st = stops.demand_cd3.sum(), len(stops)
    for (d, truck), tg in trips.groupby(["date", "truck"]):
        ready = np.zeros(reps)
        for _, trip in tg.sort_values("ritase").iterrows():
            sg = stops[(stops.date == d) & (stops.truck == truck) & (stops.ritase == trip.ritase)].sort_values("seq")
            t = np.maximum(float(trip.depart_min), ready)
            prev = "DEPOT"
            for _, s in sg.iterrows():
                tm = M.min[M.idx[prev], M.idx[s.cust_id]]
                t = t + tm * rng.lognormal(-st_ ** 2 / 2, st_, reps)
                t = np.maximum(t, s.open_min)
                late = t > s.close_min
                late_vol += late * s.demand_cd3; late_cnt += late
                per_stop.append(dict(date=d, truck=truck, ritase=trip.ritase, seq=s.seq, cust_id=s.cust_id, p_late=late.mean()))
                t = t + s.service_min * rng.lognormal(-ss_ ** 2 / 2, ss_, reps)
                prev = s.cust_id
            t = t + M.min[M.idx[prev], 0] * rng.lognormal(-st_ ** 2 / 2, st_, reps)
            ready = t + P.DC_LOADING_MIN
    share = late_vol / tot_vol
    return dict(mean=float(share.mean()), p95=float(np.percentile(share, 95)), late_stop_share=float(late_cnt.mean() / n_st)), pd.DataFrame(per_stop)


# ============================================================================================== 8. INDICATORS
def indicators(P, fleet, orders, a_trips, a_trucks, t_trips, t_stops, t_trucks, mc, unserved, fleet_rows):
    tgt = dict(vso=P.TARGET_VSO, redel=P.TARGET_REDELIVERY, dt=P.TARGET_DT_DAYS, util=P.TARGET_UTILIZATION)
    a_dt_trip = a_trips.dt_max_lag.mean()
    a_dt_order = (orders.actual_ship_date - orders.so_date).dt.days.mean()
    t_dt_trip = t_stops.groupby(["date", "truck", "ritase"]).dt_days_max.max().mean() if len(t_stops) else np.nan
    # per order DT (thesis): delivery date - SO date of every order in the stop
    rows = []
    for _, s in t_stops.iterrows():
        for o in s.orders.split(", "):
            rows.append((o, s.date))
    od = pd.DataFrame(rows, columns=["order_no", "date"]).drop_duplicates("order_no").merge(orders[["order_no", "so_date"]], on="order_no")
    t_dt_order = (od.date - od.so_date).dt.days.mean() if len(od) else np.nan
    a_redel = a_trips.redel_cd3.sum() / a_trips.volume.sum() if a_trips.redel_cd3.notna().any() else np.nan
    a_vso = a_trips.volume.sum() / a_trips.capacity_cd3.sum()
    t_vso = t_trips.load_cd3.sum() / t_trips.capacity_cd3.sum() if len(t_trips) else np.nan
    fin_un = unserved[unserved.final] if len(unserved) else pd.DataFrame()
    pct = lambda x: "n/a" if pd.isna(x) else f"{x:.1%}"
    pct2 = lambda x: "n/a" if pd.isna(x) else f"{x:.2%}"
    num = lambda x, d=2: "n/a" if pd.isna(x) else f"{x:.{d}f}"
    ok = lambda cond: "" if cond is None else ("YES" if cond else "NO")
    R = [
        ("1. Delivery Time (DT)", "Avg of per-trip MAX (shipment date − SO date), days", num(a_dt_trip), num(t_dt_trip), f"≤ {tgt['dt']}", ok(t_dt_trip <= tgt["dt"]) if not pd.isna(t_dt_trip) else ""),
        ("", "Avg per order (shipment date − SO date), days", num(a_dt_order), num(t_dt_order), f"≤ {tgt['dt']}", ok(t_dt_order <= tgt["dt"]) if not pd.isna(t_dt_order) else ""),
        ("2. % Redelivery", "Actual: Σ redelivery volume ÷ Σ volume (Actual_Trips). Thesis: expected volume arriving after store closing (Monte-Carlo replay of the plan)",
         pct2(a_redel) + ("" if not pd.isna(a_redel) else " (fill Redelivery_cd3)"), f"{pct2(mc['mean'])} (P95 {pct2(mc['p95'])})", f"≤ {tgt['redel']:.2%}", ok(mc["mean"] <= tgt["redel"]) if not pd.isna(mc["mean"]) else ""),
        ("3. % VSO", "Σ load ÷ Σ capacity of dispatched trips (master volume)", pct(a_vso), pct(t_vso), f"≥ {tgt['vso']:.0%}", ok(t_vso >= tgt["vso"]) if not pd.isna(t_vso) else ""),
        ("", "Share of trips with VSO ≥ target", pct((a_trips.vso >= tgt["vso"]).mean()), pct((t_trips.vso >= tgt["vso"]).mean()) if len(t_trips) else "n/a", "", ""),
        ("4. Ritase", "Avg trips per truck per day", num(a_trucks.ritase.mean()), num(t_trucks.ritase.mean()) if len(t_trucks) else "n/a", "as many as the shift allows", ""),
        ("5. Vehicle Utilization", "Working time (first departure → last return, incl. reloading) ÷ shift length, avg per truck-day",
         pct(a_trucks.utilization.mean()), pct(t_trucks.utilization.mean()) if len(t_trucks) else "n/a", f"≥ {tgt['util']:.0%}", ok(t_trucks.utilization.mean() >= tgt["util"]) if len(t_trucks) else ""),
        ("", "Share of truck-days with utilization ≥ target", pct((a_trucks.utilization >= tgt["util"]).mean()), pct((t_trucks.utilization >= tgt["util"]).mean()) if len(t_trucks) else "n/a", "", ""),
        ("Supplement", "Trucks per delivery day (avg)", num(a_trucks.groupby("date").size().mean()), num(t_trucks.groupby("date").size().mean()) if len(t_trucks) else "n/a", "", ""),
        ("Supplement", "Trips per delivery day (avg)", num(a_trips.groupby("date").size().mean()), num(t_trips.groupby("date").size().mean()) if len(t_trips) else "n/a", "", ""),
        ("Supplement", "Truck-days from external vendor (fleet above internal units)", "–", str(int(t_trucks.external.sum())) if len(t_trucks) else "0", "", ""),
        ("Supplement", "Distance per trip, km (actual = Distance_km, else estimated)", num(a_trips.distance_km.fillna(a_trips.est_distance_km).mean(), 1),
         num(t_trips.distance_km.mean(), 1) if len(t_trips) else "n/a", "", ""),
        ("Supplement", "Stops carried over to a later day / never delivered", "–", f"{len(unserved)} / {len(fin_un)}", "0", ""),
    ]
    return pd.DataFrame(R, columns=["Indicator", "Definition", "Actual (As-Is)", "Thesis (To-Be)", "Target", "Thesis meets target?"])


def thesis_trucks(t_trips, P):
    if t_trips.empty:
        return pd.DataFrame()
    g = t_trips.groupby(["date", "truck"])
    tk = pd.DataFrame({"vehicle_class": g.vehicle_class.first(), "external": g.external.first(), "ritase": g.size(),
                       "load_cd3": g.load_cd3.sum(), "capacity_cd3": g.capacity_cd3.sum(), "first_departure_min": g.depart_min.min(),
                       "last_return_min": g.return_min.max(), "stops": g.n_stops.sum(), "distance_km": g.distance_km.sum()}).reset_index()
    tk["working_min"] = tk.last_return_min - tk.first_departure_min
    tk["utilization"] = tk.working_min / (P.SHIFT_HOURS * 60)
    tk["vso"] = tk.load_cd3 / tk.capacity_cd3
    return tk


def daily_comparison(a_trips, a_trucks, t_trips, t_trucks):
    A = a_trips.groupby("date").agg(actual_trips=("trip_id", "size"), actual_volume=("volume", "sum"), actual_cap=("capacity_cd3", "sum"))
    A["actual_trucks"] = a_trucks.groupby("date").size()
    A["actual_vso"] = A.actual_volume / A.actual_cap
    A["actual_util"] = a_trucks.groupby("date").utilization.mean()
    if len(t_trips):
        T = t_trips.groupby("date").agg(thesis_trips=("truck", "size"), thesis_volume=("load_cd3", "sum"), thesis_cap=("capacity_cd3", "sum"))
        T["thesis_trucks"] = t_trucks.groupby("date").size()
        T["thesis_vso"] = T.thesis_volume / T.thesis_cap
        T["thesis_util"] = t_trucks.groupby("date").utilization.mean()
        A = A.join(T, how="outer")
    return A.drop(columns=[c for c in A if c.endswith("_cap")]).reset_index()


# ============================================================================================== 9. EXCEL OUTPUT
def write_excel(path, sheets, notes, P):
    with pd.ExcelWriter(path, engine="openpyxl") as w:
        for name, df in sheets.items():
            (df if len(df) else pd.DataFrame({"info": ["(empty)"]})).to_excel(w, sheet_name=name, index=False)
        pd.DataFrame({"note": notes}).to_excel(w, sheet_name="Notes", index=False)
        pd.DataFrame(sorted(P.items()), columns=["Parameter", "Value"]).astype(str).to_excel(w, sheet_name="Parameters_used", index=False)
    wb = load_workbook(path)
    hdr, fill = Font(name="Arial", bold=True, color="FFFFFF"), PatternFill("solid", fgColor="1F3864")
    thin = Side(style="thin", color="BFBFBF")
    for ws in wb:
        for c in ws[1]:
            c.font, c.fill = hdr, fill
            c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
        ws.row_dimensions[1].height = 32
        ws.freeze_panes = "A2"
        for j, col in enumerate(ws.iter_cols(min_row=1, max_row=min(ws.max_row, 200)), 1):
            name = str(col[0].value or "")
            width = min(60, max(10, max(len(str(c.value or "")) for c in col) + 2))
            ws.column_dimensions[get_column_letter(j)].width = width if ws.title != "KPI_Summary" else min(70, width)
            for c in col[1:]:
                c.font = Font(name="Arial", size=10)
                if any(k in name for k in ("vso", "utilization", "util", "p_late")) and isinstance(c.value, (int, float)):
                    c.number_format = "0.0%"
                elif isinstance(c.value, float):
                    c.number_format = "#,##0.0"
        if ws.title == "KPI_Summary":
            for row in ws.iter_rows(min_row=2):
                for c in row:
                    c.alignment = Alignment(wrap_text=True, vertical="top")
                    c.border = Border(left=thin, right=thin, top=thin, bottom=thin)
                v = row[5].value
                if v in ("YES", "NO"):
                    row[5].fill = PatternFill("solid", fgColor="C6EFCE" if v == "YES" else "FFC7CE")
    wb.save(path)


# ============================================================================================== 10. FOLIUM MAPS
COLORS = ["#1f77b4", "#d62728", "#2ca02c", "#9467bd", "#ff7f0e", "#17becf", "#8c564b", "#e377c2", "#7f7f7f", "#bcbd22",
          "#393b79", "#ad494a", "#637939", "#7b4173", "#e7969c"]


def day_map(date, t_trips, t_stops, P, path):
    sd = t_stops[t_stops.date == date]
    m = folium.Map(location=[P.DEPOT_LAT, P.DEPOT_LON], zoom_start=12, tiles="OpenStreetMap")
    folium.Marker([P.DEPOT_LAT, P.DEPOT_LON], tooltip=P.DEPOT_NAME, icon=folium.Icon(color="black", icon="home")).add_to(m)
    for k, (truck, g) in enumerate(sd.groupby("truck")):
        col = COLORS[k % len(COLORS)]
        tr = t_trips[(t_trips.date == date) & (t_trips.truck == truck)]
        fg = folium.FeatureGroup(name=f"{truck}: {tr.ritase.max()} ritase, {g.demand_cd3.sum():,.0f} cd3, VSO {tr.load_cd3.sum() / tr.capacity_cd3.sum():.0%}")
        for r, gr in g.groupby("ritase"):
            gr = gr.sort_values("seq")
            pts = [[P.DEPOT_LAT, P.DEPOT_LON]] + gr[["lat", "lon"]].values.tolist() + [[P.DEPOT_LAT, P.DEPOT_LON]]
            folium.PolyLine(pts, color=col, weight=4 if r == 1 else 3, opacity=0.85, dash_array=None if r == 1 else "8 6",
                            tooltip=f"{truck} ritase {r}").add_to(fg)
            for _, s in gr.iterrows():
                html = (f"<b>{truck} · ritase {r} · stop {s.seq}</b><br>Customer {s.cust_id} ({s.region})<br>"
                        f"Volume {s.demand_cd3:,.0f} cd3 · constraint {s.constraint}<br>Arrive {fmt_time(s.arrival_min)} · "
                        f"service {s.service_min:.0f} min<br>Open {fmt_time(s.open_min)}–{fmt_time(s.close_min)} · slack {s.slack_to_close_min:.0f} min")
                folium.CircleMarker([s.lat, s.lon], radius=7, color=col, fill=True, fill_opacity=0.9,
                                    popup=folium.Popup(html, max_width=320), tooltip=f"{truck} R{r}-{s.seq}: {s.cust_id}").add_to(fg)
        fg.add_to(m)
    folium.LayerControl(collapsed=False).add_to(m)
    m.get_root().html.add_child(folium.Element(
        f"<div style='position:fixed;top:10px;left:60px;z-index:9999;background:white;padding:6px 10px;border:1px solid #999;"
        f"font-family:Arial;font-size:13px'><b>{date.date()}</b> · solid line = ritase 1, dashed = ritase 2+</div>"))
    m.save(str(path))
    return m


# ============================================================================================== MAIN
def main(argv=None):
    ap = argparse.ArgumentParser()
    ap.add_argument("--input", default=None)
    ap.add_argument("--out", default="hfvrptw_output")
    ap.add_argument("--days", type=int, default=None, help="only the first N planning days (quick test)")
    args, _ = ap.parse_known_args(argv)
    path = args.input
    if path is None:
        cands = [f for f in os.listdir(".") if f.lower().endswith(".xlsx") and "output" not in f.lower()]
        if not cands and IN_COLAB:
            from google.colab import files
            cands = list(files.upload().keys())
        if not cands:
            raise SystemExit("No input .xlsx found. Use --input <file>.")
        path = cands[0]
    log(f"Input: {path}")
    out = args.out
    os.makedirs(os.path.join(out, "maps"), exist_ok=True)
    notes = []
    P, fleet, cust, orders, trips = read_inputs(path)
    problems, miss_xy, miss_tw = validate(P, fleet, cust, orders, trips, notes)
    for n_ in notes:
        log("note: " + n_)
    if problems:
        miss = cust.loc[sorted(set(miss_xy) | set(miss_tw))].reset_index()
        miss.to_excel(os.path.join(out, "missing_data.xlsx"), index=False)
        raise SystemExit("INPUT PROBLEMS:\n - " + "\n - ".join(problems) + f"\nList written to {out}/missing_data.xlsx")
    cust = cust.loc[cust.index.intersection(orders.cust_id.unique())]
    M = Matrix(P, cust, notes)

    orders = orders.assign(plan_date=planning_date(orders, P))
    stops_by_date = {d: make_stops(g, cust, fleet, P) for d, g in orders.groupby("plan_date")}
    if args.days:
        keep = sorted(stops_by_date)[:args.days]
        stops_by_date = {d: stops_by_date[d] for d in keep}
        orders = orders[orders.plan_date.isin(keep)]
        trips = trips[trips.trip_id.isin(orders.actual_trip_id)]
    log(f"Planning mode {P.PLANNING_MODE}: {len(stops_by_date)} days, {sum(len(s) for s in stops_by_date.values())} stops, "
        f"{len(orders)} orders, {orders.volume.sum():,.0f} cd3")

    t_trips, t_stops, fleet_rows, unserved = solve_all(stops_by_date, fleet, M, P, cust)
    t_trucks = thesis_trucks(t_trips, P)
    a_trips, a_trucks = evaluate_actual(trips, orders, fleet, M, P, notes)
    log("Monte-Carlo replay of the plan ...")
    mc, mc_stops = mc_redelivery(t_trips, t_stops, M, P)
    kpi = indicators(P, fleet, orders, a_trips, a_trucks, t_trips, t_stops, t_trucks, mc, unserved, fleet_rows)
    daily = daily_comparison(a_trips, a_trucks, t_trips, t_trucks)

    # readable times
    for df, cols in ((t_trips, ["depart_min", "return_min"]), (t_stops, ["arrival_min", "departure_min", "open_min", "close_min"]),
                     (t_trucks, ["first_departure_min", "last_return_min"])):
        for c in cols:
            if c in df:
                df[c.replace("_min", "")] = df[c].map(fmt_time)
    if len(mc_stops):
        t_stops = t_stops.merge(mc_stops[["date", "truck", "ritase", "seq", "p_late"]], on=["date", "truck", "ritase", "seq"], how="left")
    t_stops_out = t_stops.drop(columns=["lat", "lon"]) if len(t_stops) else t_stops
    un_out = unserved.drop(columns=["allowed", "orders"], errors="ignore") if len(unserved) else unserved
    a_out = a_trips.assign(depart=a_trips.depart.map(fmt_time), ret=a_trips.ret.map(fmt_time))
    xlsx = os.path.join(out, "HFVRPTW_Results.xlsx")
    write_excel(xlsx, {"KPI_Summary": kpi, "Daily_Comparison": daily, "Fleet_Composition": fleet_rows, "Thesis_Trucks": t_trucks,
                       "Thesis_Trips": t_trips, "Thesis_Stops": t_stops_out, "Actual_Trips_Eval": a_out, "Actual_Truck_Days": a_trucks,
                       "Carried_Unserved": un_out}, notes, P)
    log(f"Excel: {xlsx}")
    first_map = None
    for d in sorted(t_trips.date.unique()) if len(t_trips) else []:
        m = day_map(pd.Timestamp(d), t_trips, t_stops, P, os.path.join(out, "maps", f"map_{pd.Timestamp(d).date()}.html"))
        first_map = first_map or m
    log(f"Maps: {out}/maps/ ({t_trips.date.nunique() if len(t_trips) else 0} files)")
    print("\n" + kpi[["Indicator", "Definition", "Actual (As-Is)", "Thesis (To-Be)", "Target", "Thesis meets target?"]].to_string(index=False))
    zpath = out.rstrip("/") + ".zip"
    with zipfile.ZipFile(zpath, "w", zipfile.ZIP_DEFLATED) as z:
        for root, _, files_ in os.walk(out):
            for f in files_:
                z.write(os.path.join(root, f), os.path.relpath(os.path.join(root, f), os.path.dirname(out) or "."))
    log(f"Zip: {zpath}")
    if IN_COLAB:
        try:
            from IPython.display import display
            display(kpi)
            if first_map is not None:
                display(first_map)
            from google.colab import files
            files.download(zpath)
        except Exception as e:                                  # noqa
            log(f"(download skipped: {e})")
    return dict(kpi=kpi, daily=daily, thesis_trips=t_trips, thesis_stops=t_stops, thesis_trucks=t_trucks, actual_trips=a_trips,
                actual_truck_days=a_trucks, fleet_composition=fleet_rows, unserved=unserved, mc=mc, notes=notes)


if __name__ == "__main__":
    RESULT = main()
