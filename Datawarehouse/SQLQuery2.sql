use flight_journey_db;

SELECT *
FROM dbo.Dim_Airline;

ALTER TABLE dbo.Dim_Airline     ALTER COLUMN AirlinesID    INT NOT NULL;

ALTER TABLE dbo.Dim_Airline     ADD CONSTRAINT PK_Dim_Airline     PRIMARY KEY (AirlinesID);

SELECT *
FROM dbo.Dim_Airport;

ALTER TABLE dbo.Dim_Airport ALTER COLUMN AirportID INT NOT NULL;

ALTER TABLE dbo.Dim_Airport     ADD CONSTRAINT PK_Dim_Airport     PRIMARY KEY (AirportID);

SELECT *
FROM dbo.Dim_Date;

ALTER TABLE dbo.Dim_Date ALTER COLUMN DateRangeID INT NOT NULL;

ALTER TABLE dbo.Dim_Date     ADD CONSTRAINT PK_Dim_Date     PRIMARY KEY (DateRangeID);

SELECT *
FROM dbo.Dim_Passenger;

ALTER TABLE dbo.Dim_Passenger ALTER COLUMN PassengerID INT NOT NULL;

ALTER TABLE dbo.Dim_Passenger     ADD CONSTRAINT PK_Dim_Passenger     PRIMARY KEY (PassengerID);

SELECT *
FROM dbo.Dim_Plane;

ALTER TABLE dbo.Dim_Plane ALTER COLUMN PlaneID INT NOT NULL;

ALTER TABLE dbo.Dim_Plane     ADD CONSTRAINT PK_Dim_Plane     PRIMARY KEY (PlaneID);

SELECT *
FROM dbo.Dim_PriceRange;

ALTER TABLE dbo.Dim_PriceRange ALTER COLUMN PriceRangeID INT NOT NULL;

ALTER TABLE dbo.Dim_PriceRange     ADD CONSTRAINT PK_Dim_PriceRange     PRIMARY KEY (PriceRangeID);

SELECT *
FROM dbo.Dim_Ticket;

ALTER TABLE dbo.Dim_Ticket ALTER COLUMN TicketID INT NOT NULL;

ALTER TABLE dbo.Dim_Ticket     ADD CONSTRAINT PK_Dim_Ticket     PRIMARY KEY (TicketID);

ALTER TABLE dbo.Dim_Ticket ALTER COLUMN AirlineID INT NOT NULL;

ALTER TABLE dbo.Dim_Ticket ADD
  CONSTRAINT FK_F_Airline   FOREIGN KEY (AirlineID)        REFERENCES dbo.Dim_Airline(AirlinesID);

SELECT *
FROM dbo.Dim_Cabin;

ALTER TABLE dbo.Dim_Cabin ALTER COLUMN CabinID INT NOT NULL;

ALTER TABLE dbo.Dim_Cabin    ADD CONSTRAINT PK_Dim_Cabin     PRIMARY KEY (CabinID);

SELECT *
FROM dbo.Fact_Flight;

ALTER TABLE dbo.Fact_Flight ALTER COLUMN ian INT NOT NULL;

ALTER TABLE dbo.Fact_Flight     ADD CONSTRAINT PK_Fact_Flight    PRIMARY KEY (ian);

ALTER TABLE dbo.Fact_Flight ALTER COLUMN PriceRangeID INT NOT NULL;
ALTER TABLE dbo.Fact_Flight ALTER COLUMN Departure_airportID INT NOT NULL;
ALTER TABLE dbo.Fact_Flight ALTER COLUMN Transit_airportID INT;
ALTER TABLE dbo.Fact_Flight ALTER COLUMN Landing_airportID INT NOT NULL;
ALTER TABLE dbo.Fact_Flight ALTER COLUMN DepartureDateID INT NOT NULL;
ALTER TABLE dbo.Fact_Flight ALTER COLUMN ArrivalDateID INT NOT NULL;
ALTER TABLE dbo.Fact_Flight ALTER COLUMN PassengerID INT NOT NULL;
ALTER TABLE dbo.Fact_Flight ALTER COLUMN TicketID INT NOT NULL;
ALTER TABLE dbo.Fact_Flight ALTER COLUMN PlaneID INT NOT NULL;
ALTER TABLE dbo.Fact_Flight ALTER COLUMN CabinID INT NOT NULL;

ALTER TABLE dbo.Fact_Flight ADD
  CONSTRAINT FK_F_PriceRange FOREIGN KEY (PriceRangeID)        REFERENCES dbo.Dim_PriceRange(PriceRangeID),
  CONSTRAINT FK_F_DepAirport FOREIGN KEY (Departure_airportID) REFERENCES dbo.Dim_Airport(AirportID),
  CONSTRAINT FK_F_TrAirport  FOREIGN KEY (Transit_airportID)   REFERENCES dbo.Dim_Airport(AirportID),
  CONSTRAINT FK_F_LdAirport  FOREIGN KEY (Landing_airportID)   REFERENCES dbo.Dim_Airport(AirportID),
  CONSTRAINT FK_F_DepDate    FOREIGN KEY (DepartureDateID)     REFERENCES dbo.Dim_Date(DateRangeID),
  CONSTRAINT FK_F_ArrDate    FOREIGN KEY (ArrivalDateID)       REFERENCES dbo.Dim_Date(DateRangeID),
  CONSTRAINT FK_F_Passenger  FOREIGN KEY (PassengerID)         REFERENCES dbo.Dim_Passenger(PassengerID),
  CONSTRAINT FK_F_Ticket     FOREIGN KEY (TicketID)            REFERENCES dbo.Dim_Ticket(TicketID),
  CONSTRAINT FK_F_Plane      FOREIGN KEY (PlaneID)             REFERENCES dbo.Dim_Plane(PlaneID),
  CONSTRAINT FK_F_Cabin      FOREIGN KEY (CabinID)             REFERENCES dbo.Dim_Cabin(CabinID);