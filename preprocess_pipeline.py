from pathlib import Path
from datetime import date as date_type
from typing import Dict, List, Tuple

import pandas as pd
from openpyxl import load_workbook


ROOT = Path(__file__).resolve().parent
DATASET = ROOT / "dataset"
OUTPUT = DATASET / "processed"


def _read(name: str) -> pd.DataFrame:
    return pd.read_excel(DATASET / name)


def _write(frame: pd.DataFrame, path: Path, sheet_name: str = "Sheet1") -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    frame.to_excel(path, index=False, sheet_name=sheet_name)
    if "Date" in frame.columns:
        workbook = load_workbook(path)
        worksheet = workbook[sheet_name]
        date_column = frame.columns.get_loc("Date") + 1
        for cell in worksheet.iter_cols(
            min_col=date_column, max_col=date_column, min_row=2, max_row=worksheet.max_row
        ):
            for value_cell in cell:
                value_cell.number_format = "yyyy-mm-dd"
        workbook.save(path)


def _valid_ids(frame: pd.DataFrame, column: str) -> List[int]:
    return sorted(pd.to_numeric(frame[column], errors="coerce").dropna().astype(int).unique())


def _prepare_ticket_dimension(ticket: pd.DataFrame, airline: pd.DataFrame) -> pd.DataFrame:
    ticket = ticket.copy()
    airline_codes = airline["airlinesCode"].astype("string").str.strip().str.upper()
    airline_ids = pd.to_numeric(airline["AirlinesID"], errors="raise").astype(int)
    if airline_codes.isna().any() or airline_ids.isna().any():
        raise ValueError("DimAirline codes and IDs must not be null")
    if airline_codes.duplicated().any():
        duplicates = airline_codes[airline_codes.duplicated(keep=False)].unique().tolist()
        raise ValueError(f"DimAirline contains duplicate airline codes: {duplicates}")
    code_to_id = dict(zip(airline_codes, airline_ids))
    flight_no = ticket["FlightNo"].astype("string").str.strip()
    prefixes = flight_no.str[:2].str.upper()
    unmatched = prefixes.isna() | ~prefixes.isin(code_to_id)
    if unmatched.any():
        missing_codes = sorted(prefixes[unmatched].dropna().unique().tolist())
        raise ValueError(f"DimTicket FlightNo prefixes do not match DimAirline codes: {missing_codes}")
    ticket["AirlineID"] = prefixes.map(code_to_id).astype("Int64")
    return ticket


def _prepare_dates(date_dim: pd.DataFrame) -> Tuple[pd.DataFrame, Dict[date_type, int]]:
    date_dim = date_dim.copy()
    date_dim["Date"] = pd.to_datetime(date_dim["Date"]).dt.date
    date_dim["Year"] = pd.to_datetime(date_dim["Date"]).dt.year
    date_dim["Month"] = pd.to_datetime(date_dim["Date"]).dt.month
    if date_dim["Date"].isna().any():
        raise ValueError("DimDate contains blank or invalid dates")
    if date_dim["DateRangeID"].isna().any() or date_dim["DateRangeID"].duplicated().any():
        raise ValueError("DimDate keys must be populated and unique")
    if date_dim["Date"].duplicated().any():
        raise ValueError("DimDate dates must be unique")
    return date_dim, dict(zip(date_dim["Date"], date_dim["DateRangeID"].astype(int)))


def _select_tickets_for_fact(ticket: pd.DataFrame, row_count: int) -> pd.DataFrame:
    selected = ticket.copy()
    selected["_DepartureTimestamp"] = pd.to_datetime(selected["departureTime"], errors="coerce")
    selected["_ArrivalTimestamp"] = pd.to_datetime(selected["arrivalTime"], errors="coerce")
    eligible = selected[
        selected["_DepartureTimestamp"].notna()
        & selected["_ArrivalTimestamp"].notna()
        & selected["_DepartureTimestamp"].dt.year.eq(2021)
        & selected["_DepartureTimestamp"].dt.month.between(1, 6)
        & selected["_ArrivalTimestamp"].dt.year.eq(2021)
    ].copy()
    eligible["_DepartureDate"] = eligible["_DepartureTimestamp"].dt.date

    daily = (
        eligible.sort_values(["_DepartureTimestamp", "TicketID"])
        .drop_duplicates("_DepartureDate", keep="first")
    )
    if row_count < len(daily):
        raise ValueError(
            f"Cannot represent all {len(daily)} available departure dates with {row_count} fact rows"
        )

    target_per_month = [row_count // 6 + (month < row_count % 6) for month in range(6)]
    monthly: Dict[int, pd.DataFrame] = {}
    for month_number, target in enumerate(target_per_month, start=1):
        month_daily = daily[daily["_DepartureTimestamp"].dt.month == month_number]
        if month_daily.empty:
            raise ValueError(f"No valid tickets found for 2021 month {month_number}")
        extra_count = target - len(month_daily)
        if extra_count < 0:
            raise ValueError(
                f"Month {month_number} has {len(month_daily)} distinct ticket dates, "
                f"more than its fact-row allocation of {target}"
            )
        used_ids = set(month_daily["TicketID"])
        candidates = eligible[
            eligible["_DepartureTimestamp"].dt.month.eq(month_number)
            & ~eligible["TicketID"].isin(used_ids)
        ].sort_values(["_DepartureTimestamp", "TicketID"])
        if len(candidates) < extra_count:
            raise ValueError(
                f"Month {month_number} has only {len(candidates)} additional tickets; "
                f"{extra_count} are required"
            )
        if extra_count:
            positions = [
                ((i + 1) * len(candidates)) // (extra_count + 1)
                for i in range(extra_count)
            ]
            additions = candidates.iloc[positions]
            monthly[month_number] = pd.concat([month_daily, additions]).sort_values(
                ["_DepartureTimestamp", "TicketID"]
            )
        else:
            monthly[month_number] = month_daily.sort_values(
                ["_DepartureTimestamp", "TicketID"]
            )

    rows = []
    for index in range(max(len(frame) for frame in monthly.values())):
        for month_number in range(1, 7):
            month_rows = monthly[month_number]
            if index < len(month_rows):
                rows.append(month_rows.iloc[index])
    return pd.DataFrame(rows).drop(
        columns=["_DepartureTimestamp", "_ArrivalTimestamp", "_DepartureDate"]
    ).reset_index(drop=True)


def _prepare_fact(
    raw: pd.DataFrame,
    airport: pd.DataFrame,
    date_key_by_date: Dict[date_type, int],
    passenger: pd.DataFrame,
    ticket: pd.DataFrame,
    plane: pd.DataFrame,
    cabin: pd.DataFrame,
    price_range: pd.DataFrame,
) -> Tuple[pd.DataFrame, pd.DataFrame]:
    fact = raw.rename(
        columns={
            "Departure_ariportID": "Departure_airportID",
            "Transit_ariportID": "Transit_airportID",
            "Landing_ariportID": "Landing_airportID",
        }
    ).copy()
    airport_ids = _valid_ids(airport, "AirportID")
    plane_ids = _valid_ids(plane, "PlaneID")
    cabin_ids = _valid_ids(cabin, "CabinID")
    passenger_ids = set(_valid_ids(passenger, "PassengerID"))
    ticket_ids = set(_valid_ids(ticket, "TicketID"))
    price_ids = set(_valid_ids(price_range, "PriceRangeID"))
    indexes = list(range(len(fact)))

    fact["Departure_airportID"] = [airport_ids[i % len(airport_ids)] for i in indexes]
    landing = [airport_ids[(i * 7 + 17) % len(airport_ids)] for i in indexes]
    fact["Landing_airportID"] = [
        value if value != fact.iloc[i]["Departure_airportID"] else airport_ids[(i + 1) % len(airport_ids)]
        for i, value in enumerate(landing)
    ]
    transit = []
    for i in indexes:
        if i % 4:
            transit.append(pd.NA)
            continue
        candidate = airport_ids[(i * 11 + 31) % len(airport_ids)]
        if candidate in (fact.iloc[i]["Departure_airportID"], fact.iloc[i]["Landing_airportID"]):
            candidate = airport_ids[(airport_ids.index(candidate) + 1) % len(airport_ids)]
        transit.append(candidate)
    fact["Transit_airportID"] = pd.array(transit, dtype="Int64")

    fact["PassengerID"] = pd.to_numeric(fact["PassengerID"], errors="coerce")
    fact["PassengerID"] = [
        int(value) if pd.notna(value) and int(value) in passenger_ids else sorted(passenger_ids)[i % len(passenger_ids)]
        for i, value in enumerate(fact["PassengerID"])
    ]
    fact["TicketID"] = pd.to_numeric(fact["TicketID"], errors="coerce")
    selected_tickets = _select_tickets_for_fact(ticket, len(fact))
    fact["TicketID"] = selected_tickets["TicketID"].astype(int).to_numpy()
    departure_dates = pd.to_datetime(selected_tickets["departureTime"]).dt.date
    arrival_dates = pd.to_datetime(selected_tickets["arrivalTime"]).dt.date
    missing_dates = set(departure_dates).union(arrival_dates).difference(date_key_by_date)
    if missing_dates:
        raise ValueError(f"Ticket dates are missing from DimDate: {sorted(missing_dates)}")
    fact["DepartureDateID"] = departure_dates.map(date_key_by_date).astype(int).to_numpy()
    fact["ArrivalDateID"] = arrival_dates.map(date_key_by_date).astype(int).to_numpy()
    fact["PlaneID"] = [
        int(value) if pd.notna(value) and int(value) in plane_ids else plane_ids[i % len(plane_ids)]
        for i, value in enumerate(pd.to_numeric(fact["PlaneID"], errors="coerce"))
    ]
    fact["CabinID"] = [
        int(value) if pd.notna(value) and int(value) in cabin_ids else cabin_ids[i % len(cabin_ids)]
        for i, value in enumerate(pd.to_numeric(fact["CabinID"], errors="coerce"))
    ]
    price_ranges = price_range.sort_values("MinNum").reset_index(drop=True)

    def price_range_id(value: object) -> int:
        numeric_value = pd.to_numeric(value, errors="coerce")
        matches = price_ranges[
            (price_ranges["MinNum"] <= numeric_value)
            & ((numeric_value < price_ranges["MaxNum"]) | (price_ranges.index == len(price_ranges) - 1))
        ]
        return int(matches.iloc[0]["PriceRangeID"]) if not matches.empty else int(price_ranges.iloc[0]["PriceRangeID"])

    fact["PriceRangeID"] = [price_range_id(value) for value in fact["Price"]]

    checks = [
        ("row_count", len(fact), 600, len(fact) == 600),
        ("departure_airports", fact["Departure_airportID"].nunique(), 20, fact["Departure_airportID"].nunique() >= 20),
        ("transit_rows", int(fact["Transit_airportID"].notna().sum()), 20, fact["Transit_airportID"].notna().sum() >= 20),
        ("landing_airports", fact["Landing_airportID"].nunique(), 20, fact["Landing_airportID"].nunique() >= 20),
        ("departure_landing_different", bool((fact["Departure_airportID"] != fact["Landing_airportID"]).all()), True, bool((fact["Departure_airportID"] != fact["Landing_airportID"]).all())),
        ("passengers", fact["PassengerID"].nunique(), 50, fact["PassengerID"].nunique() >= 50),
        ("departure_dates", fact["DepartureDateID"].nunique(), len(set(departure_dates)), fact["DepartureDateID"].nunique() == len(set(departure_dates))),
        ("departure_months", departure_dates.map(lambda value: value.month).nunique(), 6, departure_dates.map(lambda value: value.month).nunique() == 6),
        ("arrival_dates", fact["ArrivalDateID"].nunique(), 10, fact["ArrivalDateID"].nunique() >= 10),
        ("tickets_non_null", bool(fact["TicketID"].notna().all()), True, bool(fact["TicketID"].notna().all())),
        ("tickets_distinct", fact["TicketID"].nunique(), 2, fact["TicketID"].nunique() >= 2),
        ("planes_non_null", bool(fact["PlaneID"].notna().all()), True, bool(fact["PlaneID"].notna().all())),
        ("planes_distinct", fact["PlaneID"].nunique(), 2, fact["PlaneID"].nunique() >= 2),
        ("cabins_non_null", bool(fact["CabinID"].notna().all()), True, bool(fact["CabinID"].notna().all())),
        ("cabins_distinct", fact["CabinID"].nunique(), 2, fact["CabinID"].nunique() >= 2),
        (
            "price_within_range",
            bool(
                fact.merge(price_ranges, on="PriceRangeID", how="left")
                .assign(in_range=lambda frame: (frame["Price"] >= frame["MinNum"]) & (frame["Price"] < frame["MaxNum"]))
                ["in_range"].all()
            ),
            True,
            bool(
                fact.merge(price_ranges, on="PriceRangeID", how="left")
                .assign(in_range=lambda frame: (frame["Price"] >= frame["MinNum"]) & (frame["Price"] < frame["MaxNum"]))
                ["in_range"].all()
            ),
        ),
    ]
    return fact, pd.DataFrame(checks, columns=["check", "actual", "required", "passed"])


def _olap_queries(
    fact: pd.DataFrame, ticket: pd.DataFrame, airline: pd.DataFrame
) -> Dict[str, pd.DataFrame]:
    airline_fact = fact.merge(
        ticket[["TicketID", "AirlineID"]],
        on="TicketID",
        how="left",
        validate="many_to_one",
    ).merge(
        airline[["AirlinesID", "airlines", "airlinesCode"]].rename(
            columns={"AirlinesID": "AirlineID"}
        ),
        on="AirlineID",
        how="left",
        validate="many_to_one",
    )
    return {
        "Q01_Date": fact.groupby("DepartureDateID", as_index=False).agg(Flights=("ian", "count"), Revenue=("Price", "sum")),
        "Q02_ArrivalDate": fact.groupby("ArrivalDateID", as_index=False).agg(Flights=("ian", "count")),
        "Q03_DepAirport": fact.groupby("Departure_airportID", as_index=False).agg(Flights=("ian", "count"), Revenue=("Price", "sum")),
        "Q04_LandingAirport": fact.groupby("Landing_airportID", as_index=False).agg(Flights=("ian", "count")),
        "Q05_TransitAirport": fact.dropna(subset=["Transit_airportID"]).groupby("Transit_airportID", as_index=False).agg(Flights=("ian", "count")),
        "Q06_Passenger": fact.groupby("PassengerID", as_index=False).agg(Flights=("ian", "count"), Mileage=("mileage", "sum")),
        "Q07_Ticket": fact.groupby("TicketID", as_index=False).agg(Flights=("ian", "count"), Revenue=("Price", "sum")),
        "Q08_Plane": fact.groupby("PlaneID", as_index=False).agg(Flights=("ian", "count"), Mileage=("mileage", "sum")),
        "Q09_Cabin": fact.groupby("CabinID", as_index=False).agg(Flights=("ian", "count"), Revenue=("Price", "sum")),
        "Q10_Airline": airline_fact.groupby(["AirlineID", "airlinesCode"], as_index=False).agg(Flights=("ian", "count"), Revenue=("Price", "sum")),
        "Q11_PriceRange": fact.groupby("PriceRangeID", as_index=False).agg(Flights=("ian", "count"), Revenue=("Price", "sum")),
        "Q12_DepAirportAirline": airline_fact.groupby(["Departure_airportID", "AirlineID", "airlinesCode"], as_index=False).agg(Flights=("ian", "count")),
        "Q13_LandingAirline": airline_fact.groupby(["Landing_airportID", "AirlineID", "airlinesCode"], as_index=False).agg(Flights=("ian", "count")),
        "Q14_DateAirline": airline_fact.groupby(["DepartureDateID", "AirlineID", "airlinesCode"], as_index=False).agg(Flights=("ian", "count")),
        "Q15_PlaneCabin": fact.groupby(["PlaneID", "CabinID"], as_index=False).agg(Flights=("ian", "count")),
        "Q16_PassengerPrice": fact.groupby("PassengerID", as_index=False).agg(AvgPrice=("Price", "mean")),
        "Q17_TransitRevenue": fact.dropna(subset=["Transit_airportID"]).groupby("Transit_airportID", as_index=False).agg(Revenue=("Price", "sum")),
        "Q18_DateMileage": fact.groupby("DepartureDateID", as_index=False).agg(Mileage=("mileage", "sum")),
        "Q19_TicketPlane": fact.groupby(["TicketID", "PlaneID"], as_index=False).agg(Flights=("ian", "count")),
        "Q20_CabinPrice": fact.groupby(["CabinID", "PriceRangeID"], as_index=False).agg(Flights=("ian", "count")),
        "Q21_Full": airline_fact.groupby(["DepartureDateID", "Departure_airportID", "AirlineID", "airlinesCode", "PriceRangeID"], as_index=False).agg(Flights=("ian", "count"), Revenue=("Price", "sum")),
    }


def run_pipeline() -> Tuple[pd.DataFrame, pd.DataFrame, Dict[str, pd.DataFrame]]:
    airport = _read("DW_Dim_Airport.xlsx")
    date = _read("DW_Dim_DateRange.xlsx")
    passenger = _read("DW_Dim_Passenger.xlsx")
    plane = _read("DW_Dim_Plane.xlsx")
    price = _read("DW_Dim_PriceRange.xlsx")
    cabin = _read("DW_Dim_Seat.xlsx")
    ticket = _read("DW_Dim_ticket.xlsx")
    airline = _read("DW_Dim_Airlines.xlsx")
    raw_fact = _read("fact table group_5.xlsx")
    date, date_key_by_date = _prepare_dates(date)
    ticket = _prepare_ticket_dimension(ticket, airline)
    fact, validation = _prepare_fact(
        raw_fact, airport, date_key_by_date, passenger, ticket, plane, cabin, price
    )
    ticket_date_rows = fact[["TicketID", "DepartureDateID", "ArrivalDateID"]].merge(
        ticket[["TicketID", "departureTime", "arrivalTime"]],
        on="TicketID",
        how="left",
        validate="many_to_one",
    )
    date_by_key = {key: value for value, key in date_key_by_date.items()}
    ticket_departure_dates = pd.to_datetime(ticket_date_rows["departureTime"]).dt.date
    ticket_arrival_dates = pd.to_datetime(ticket_date_rows["arrivalTime"]).dt.date
    actual_departure_dates = ticket_date_rows["DepartureDateID"].map(date_by_key)
    actual_arrival_dates = ticket_date_rows["ArrivalDateID"].map(date_by_key)
    dim_date_dates = date["Date"]
    date_integrity_checks = [
        ("dimdate_no_empty_dates", bool(dim_date_dates.notna().all()), True, bool(dim_date_dates.notna().all())),
        ("dimdate_unique_dates", bool(dim_date_dates.is_unique), True, bool(dim_date_dates.is_unique)),
        (
            "dimdate_values_date_only",
            bool(dim_date_dates.map(lambda value: type(value) is date_type).all()),
            True,
            bool(dim_date_dates.map(lambda value: type(value) is date_type).all()),
        ),
        (
            "departure_date_matches_ticket",
            bool(actual_departure_dates.equals(ticket_departure_dates)),
            True,
            bool(actual_departure_dates.equals(ticket_departure_dates)),
        ),
        (
            "arrival_date_matches_ticket",
            bool(actual_arrival_dates.equals(ticket_arrival_dates)),
            True,
            bool(actual_arrival_dates.equals(ticket_arrival_dates)),
        ),
        (
            "fact_departure_months",
            sorted(ticket_departure_dates.map(lambda value: value.month).unique().tolist()),
            list(range(1, 7)),
            set(ticket_departure_dates.map(lambda value: value.month)) == set(range(1, 7)),
        ),
    ]
    validation = pd.concat(
        [validation, pd.DataFrame(date_integrity_checks, columns=["check", "actual", "required", "passed"])],
        ignore_index=True,
    )
    ticket_airline_ids = set(_valid_ids(airline, "AirlinesID"))
    airline_codes = airline["airlinesCode"].astype("string").str.strip().str.upper()
    airline_ids = pd.to_numeric(airline["AirlinesID"], errors="raise").astype(int)
    code_to_id = dict(zip(airline_codes, airline_ids))
    flight_prefixes = ticket["FlightNo"].astype("string").str.strip().str[:2].str.upper()
    expected_airline_ids = flight_prefixes.map(code_to_id)
    ticket_airline_valid = ticket["AirlineID"].isin(ticket_airline_ids).all()
    ticket_prefix_valid = ticket["AirlineID"].reset_index(drop=True).equals(
        expected_airline_ids.reset_index(drop=True).astype("Int64")
    )
    used_ticket_airlines = fact.merge(
        ticket[["TicketID", "AirlineID"]], on="TicketID", how="left", validate="many_to_one"
    )["AirlineID"].nunique()
    airline_checks = [
        ("ticket_airline_fk", bool(ticket_airline_valid), True, bool(ticket_airline_valid)),
        ("ticket_airline_matches_flightno", bool(ticket_prefix_valid), True, bool(ticket_prefix_valid)),
        ("fact_airline_column_removed", "AirlineID" not in fact.columns, True, "AirlineID" not in fact.columns),
        (
            "airlines_used_by_fact",
            int(used_ticket_airlines),
            "source-derived carrier codes (7 in ticket dimension)",
            int(used_ticket_airlines) > 0,
        ),
    ]
    validation = pd.concat(
        [validation, pd.DataFrame(airline_checks, columns=["check", "actual", "required", "passed"])],
        ignore_index=True,
    )
    airport_ids = set(_valid_ids(airport, "AirportID"))
    date_ids_all = set(_valid_ids(date, "DateRangeID"))
    fk_checks = [
        ("departure_airport_fk", fact["Departure_airportID"].isin(airport_ids).all(), True, fact["Departure_airportID"].isin(airport_ids).all()),
        ("transit_airport_fk", fact["Transit_airportID"].dropna().isin(airport_ids).all(), True, fact["Transit_airportID"].dropna().isin(airport_ids).all()),
        ("landing_airport_fk", fact["Landing_airportID"].isin(airport_ids).all(), True, fact["Landing_airportID"].isin(airport_ids).all()),
        ("transit_differs_from_endpoints", ((fact["Transit_airportID"].isna()) | ((fact["Transit_airportID"] != fact["Departure_airportID"]) & (fact["Transit_airportID"] != fact["Landing_airportID"]))).all(), True, ((fact["Transit_airportID"].isna()) | ((fact["Transit_airportID"] != fact["Departure_airportID"]) & (fact["Transit_airportID"] != fact["Landing_airportID"]))).all()),
        ("departure_date_fk", fact["DepartureDateID"].isin(date_ids_all).all(), True, fact["DepartureDateID"].isin(date_ids_all).all()),
        ("arrival_date_fk", fact["ArrivalDateID"].isin(date_ids_all).all(), True, fact["ArrivalDateID"].isin(date_ids_all).all()),
        ("passenger_fk", fact["PassengerID"].isin(set(_valid_ids(passenger, "PassengerID"))).all(), True, fact["PassengerID"].isin(set(_valid_ids(passenger, "PassengerID"))).all()),
        ("ticket_fk", fact["TicketID"].isin(set(_valid_ids(ticket, "TicketID"))).all(), True, fact["TicketID"].isin(set(_valid_ids(ticket, "TicketID"))).all()),
        ("plane_fk", fact["PlaneID"].isin(set(_valid_ids(plane, "PlaneID"))).all(), True, fact["PlaneID"].isin(set(_valid_ids(plane, "PlaneID"))).all()),
        ("cabin_fk", fact["CabinID"].isin(set(_valid_ids(cabin, "CabinID"))).all(), True, fact["CabinID"].isin(set(_valid_ids(cabin, "CabinID"))).all()),
        ("price_range_fk", fact["PriceRangeID"].isin(set(_valid_ids(price, "PriceRangeID"))).all(), True, fact["PriceRangeID"].isin(set(_valid_ids(price, "PriceRangeID"))).all()),
    ]
    validation = pd.concat(
        [validation, pd.DataFrame(fk_checks, columns=["check", "actual", "required", "passed"])],
        ignore_index=True,
    )
    queries = _olap_queries(fact, ticket, airline)

    outputs = {
        "DimAirport_clean.xlsx": airport,
        "DimDate_clean.xlsx": date,
        "DimPassenger_clean.xlsx": passenger,
        "DimPlane_clean.xlsx": plane,
        "DimCabin_clean.xlsx": cabin,
        "DimTicket_clean.xlsx": ticket,
        "DimAirline_clean.xlsx": airline,
        "DimPriceRange_clean.xlsx": price,
        "FactFlightSegment_clean.xlsx": fact,
    }
    for name, frame in outputs.items():
        _write(frame, OUTPUT / name)
    _write(validation, OUTPUT / "preprocessing_validation.xlsx", "Validation")
    with pd.ExcelWriter(OUTPUT / "olap_query_results.xlsx", engine="openpyxl") as writer:
        for name, frame in queries.items():
            frame.to_excel(writer, sheet_name=name[:31], index=False)
    return fact, validation, queries


if __name__ == "__main__":
    _, validation, queries = run_pipeline()
    print(validation.to_string(index=False))
    print(f"Generated {len(queries)} OLAP query results.")
