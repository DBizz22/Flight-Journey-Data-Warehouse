from pathlib import Path
import os
import shutil

import pandas as pd


ROOT = Path(__file__).resolve().parent
DATASET = ROOT / "dataset"
SOURCE = DATASET / "DW_Dim_ticket.xlsx"
TEMP = DATASET / "DW_Dim_ticket_updated.tmp.xlsx"
BACKUP = ROOT.parent / "DW_Dim_ticket_original_backup.xlsx"

if BACKUP.exists():
    raise FileExistsError(f"Backup already exists; choose a different path: {BACKUP}")

tickets = pd.read_excel(SOURCE, sheet_name="Sheet1")
ticket_ids = pd.to_numeric(tickets["TicketID"], errors="raise")
if ticket_ids.isna().any() or ticket_ids.duplicated().any():
    raise ValueError("Source TicketIDs must be populated and unique")

departure = pd.to_datetime(tickets["departureTime"], errors="coerce")
arrival = pd.to_datetime(tickets["arrivalTime"], errors="coerce")
eligible = (
    departure.notna()
    & arrival.notna()
    & departure.dt.year.eq(2021)
    & departure.dt.month.between(1, 6)
    & arrival.dt.year.eq(2021)
)
existing_departure_dates = set(departure.loc[eligible].dt.date)

first_id = int(ticket_ids.max()) + 1
new_tickets = pd.DataFrame(
    [
        [first_id, "2021-01-01 08:00:00", 15, "2021-01-01 10:00:00", "SC9001"],
        [first_id + 1, "2021-01-02 09:00:00", 20, "2021-01-02 11:00:00", "ZH9002"],
        [first_id + 2, "2021-04-22 07:30:00", 10, "2021-04-22 09:30:00", "3U9003"],
    ],
    columns=["TicketID", "departureTime", "delayTime", "arrivalTime", "FlightNo"],
)

new_dates = set(pd.to_datetime(new_tickets["departureTime"]).dt.date)
if new_dates & existing_departure_dates:
    raise ValueError("An added departure date already exists in eligible source tickets")

date_values = pd.to_datetime(
    pd.read_excel(DATASET / "DW_Dim_DateRange.xlsx", usecols=["Date"])["Date"],
    errors="coerce",
).dt.date
if not new_dates.issubset(set(date_values.dropna())):
    raise ValueError("An added departure date is missing from the date dimension")

airline_codes = set(
    pd.read_excel(DATASET / "DW_Dim_Airlines.xlsx")["airlinesCode"]
    .astype("string")
    .str.strip()
    .str.upper()
)
new_codes = set(new_tickets["FlightNo"].str[:2].str.upper())
if not new_codes.issubset(airline_codes):
    raise ValueError("An added FlightNo prefix is missing from the airline dimension")

updated = pd.concat([tickets, new_tickets], ignore_index=True)
if not updated["TicketID"].is_unique:
    raise ValueError("TicketIDs are not unique after appending")

updated.to_excel(TEMP, index=False, sheet_name="Sheet1")
check = pd.read_excel(TEMP, sheet_name="Sheet1", usecols=["TicketID", "FlightNo"])
if len(check) != len(tickets) + len(new_tickets) or not check["TicketID"].is_unique:
    raise ValueError("Temporary workbook failed row-count or TicketID validation")
if not set(new_tickets["TicketID"]).issubset(set(check["TicketID"])):
    raise ValueError("Temporary workbook is missing one or more added TicketIDs")

shutil.copy2(SOURCE, BACKUP)
os.replace(TEMP, SOURCE)

print(f"Original ticket rows: {len(tickets)}")
print(f"Updated ticket rows: {len(check)}")
print(f"Added TicketIDs: {first_id}, {first_id + 1}, {first_id + 2}")
print(f"Backup saved to: {BACKUP}")
print(f"Updated workbook: {SOURCE}")
