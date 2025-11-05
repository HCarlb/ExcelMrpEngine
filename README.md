# Excel Mrp Engine
A simple VBA Powered Mrp Engine for Microsoft Excel

Supports:
* Multi Level Bill of Materials.
* LotSizing Techniques: Lot For Lot, Fixed Order Quantity and Lot Rounding.
* Product and Components Scrapping
* SafetyTime Offset and Production Leadtime
* Logging to debug console by Loglevel setting

Inputs:
* Product masterdata
* Bill of Materials / Bill of Process
* Initial Ballance on Hand
* Intial Independent Demands  ( Customer Demand, Forecast )
* Initial Orders  ( Ongoing, Relased, Firmed etc. )

Outputs:
* Planned Orders
* Dependent Demand and Purchasing Requisitions
* Projected Stock
* Capacity Usage of Resources

Tested on Excel 2016 and Excel 365
