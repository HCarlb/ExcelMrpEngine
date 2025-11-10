# Excel Mrp Engine
A simple VBA Powered Mrp Engine for Microsoft Excel

Supports:
* Multi Level Bill of Materials.
* LotSizing Techniques: Lot For Lot, Lot For Lot with Rounding and Fixed Order Quantity.
* Product and Component Scrapping
* SafetyTime Offset and Production Leadtime
* Logging to debug console by Loglevel setting
* Backward Scheduling

Inputs:
* Product masterdata
* Resource masterdata
* Production Calendar
* Routing masterdata
* Bill of Materials / Bill of Process
* Initial Ballance on Hand
* Intial Independent Demands  ( Customer Demand, Forecast )
* Initial Orders  ( Ongoing, Relased, Firmed etc. )

Outputs:
* Planned Orders and Purchase Orders on exact timestamps
* Dependent Demand and Purchasing Requisitions
* Projected Stock
* Capacity Usage of Resources

Tested on Excel 2016 and Excel 365
