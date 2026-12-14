# Flight Journey Data Warehouse

This class project prepares flight data for analysis and models it in a SQL Server Analysis Services multidimensional cube.

## Project contents

- `preprocess_pipeline.py` cleans the Excel source tables, builds the fact table and dimensions, validates the result, and generates OLAP query summaries.
- `Preprocessing.ipynb` and `Preprocessing_executed.ipynb` document the preprocessing work.
- `dataset/` contains the synthetic source workbooks and generated files in `dataset/processed/`.
- `Datawarehouse/FlightDatawarehouseProject/` contains the SSAS project, dimensions, data source, data source view, and cube.
- `Datawarehouse/SQLQuery1.sql` and `Datawarehouse/SQLQuery2.sql` contain SQL Server setup and schema scripts.

## Run the preprocessing pipeline

Use Python 3 and install the required packages:

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install pandas openpyxl
```

From the project root, run:

```powershell
python preprocess_pipeline.py
```

The script reads its source workbooks from `dataset/` and writes cleaned dimensions, the fact table, validation results, and OLAP query summaries to `dataset/processed/`.

## Build and deploy the SSAS project

Open `Datawarehouse/FlightDatawarehouseProject/FlightDatawarehouseProject.slnx` in Visual Studio with the SQL Server Analysis Services Projects extension installed. Configure the relational SQL Server database `flight_journey_db` and its data source for your environment before building or deploying. The checked-in data source uses `localhost` as a portable default; update the connection in the data source and the Development project configuration if your SQL Server is elsewhere.
