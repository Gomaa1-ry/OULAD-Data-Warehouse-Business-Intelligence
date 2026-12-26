# Visual Studio 2022 / SSIS
Four packages for import into a new SSIS project. Local author metadata has been anonymized.
- Create a new Integration Services Project in Visual Studio 2022 (install the SSIS Projects extension).
- Add the four existing .dtsx packages via Solution Explorer -> SSIS Packages -> Add Existing Package, File System. They must be in the same project for Pkg0's Execute Package Tasks to use project references.
- Set TargetServerVersion, check OLE DB connection to localhost/OULAD_DW (or your SQL instance), verify all CSVs and the Excel file, build.
- Right-click Pkg0_Master.dtsx -> Execute Package.
- Run twice and compare actual fact counts and validation. Use the SQL and DAX checks.
- A .sln/.dtproj/.ispac was not included in the original; build it on Windows after importing. The What-if bonus itself is a Power BI DAX feature, not an SSIS package.
