# ImportExcelFileSQL
TEMPLATE PROJECT - Blazor Server Excel to SQL Bulk Import

- Upload .xlsx or .xls files via Blazor UI
- Parse Excel using EPPlus
- Automatically map Excel headers to SQL columns
- Bulk insert rows using SqlBulkCopy
- Responsive UI with upload feedback

Technologies
- Blazor Server (.NET 7)
- EPPlus 6.3.5
- Microsoft.Data.SqlClient 5.1.0
- SQL Server

Setup 
1. Clone the Repository
git clone https://github.com/yourusername/ExcelUploaderBlazor.git
cd ExcelUploaderBlazor

2. Update Connection String
In appsettings.json:
"ConnectionStrings": {
  "DefaultConnection": "Server=YOUR_SERVER;Database=YOUR_DB;Trusted_Connection=True;"
}

3. Install Dependencies
Use Package Manager Console or CLI:
Install-Package EPPlus -Version 6.3.5
Install-Package Microsoft.Data.SqlClient -Version 5.1.0

4. Run the Application
dotnet run
Navigate to https://localhost:5001/upload to test the upload.

SQL Setup  Table Example
CREATE TABLE YourTable (
    Id INT IDENTITY(1,1) PRIMARY KEY,
    Col1 NVARCHAR(100),
    Col2 NVARCHAR(255),
    Col3 NVARCHAR(50)
);

Ensure column names match Excel headers exactly.

Notes
- Excel headers must match SQL column names
- First row is treated as header
- Max file size: 10MB (adjustable in InputFile)
- Uses SqlBulkCopy for performance

Future Enhancements
- Preview Excel data before import
- Column mapping UI
- Validation and error reporting
- Role-based access control

