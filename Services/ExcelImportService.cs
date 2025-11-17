using OfficeOpenXml;
using Microsoft.Data.SqlClient;
using System.ComponentModel;
using System.Data;


namespace ImportExcelFileSQL.Services
{
    public class ExcelImportService
    {
        private readonly string? _connectionString;

        public ExcelImportService(IConfiguration configuration)
        {
            _connectionString = configuration.GetConnectionString("DefaultConnection");
        }

        public async Task<string> ImportExcelAsync(Stream excelStream, string tableName)
        {
            try
            {
                //ExcelPackage.LicenseContext = LicenseContext.NonCommercial;
                ExcelPackage.LicenseContext = OfficeOpenXml.LicenseContext.NonCommercial;

                using var memoryStream = new MemoryStream();
                await excelStream.CopyToAsync(memoryStream);
                memoryStream.Position = 0;

                using var package = new ExcelPackage(memoryStream);
                var worksheet = package.Workbook.Worksheets[0];
                var rowCount = worksheet.Dimension.Rows;

                using var connection = new SqlConnection(_connectionString);
                await connection.OpenAsync();

                for (int row = 2; row <= rowCount; row++) // Skip header
                {
                    var col1 = worksheet.Cells[row, 1].Text;
                    var col2 = worksheet.Cells[row, 2].Text;
                    var col3 = worksheet.Cells[row, 3].Text;

                    var cmd = new SqlCommand("INSERT INTO @table (TagName, TagDescription, ClientId) VALUES (@col1, @col2, @col3)", connection);
                    cmd.Parameters.AddWithValue("@table", tableName);
                    cmd.Parameters.AddWithValue("@col1", col1);
                    cmd.Parameters.AddWithValue("@col2", col2);
                    cmd.Parameters.AddWithValue("@col3", col3);
                    await cmd.ExecuteNonQueryAsync();
                }

                return "Excel data imported successfully.";
            }
            catch (Exception ex)
            {
                return $"Error: {ex.Message}";
            }
        }
        public async Task<string> BulkImportExcelAsync(Stream excelStream, string tableName)
        {
            try
            {
                ExcelPackage.LicenseContext = OfficeOpenXml.LicenseContext.NonCommercial;

                using var memoryStream = new MemoryStream();
                await excelStream.CopyToAsync(memoryStream);
                memoryStream.Position = 0;

                using var package = new ExcelPackage(memoryStream);
                var worksheet = package.Workbook.Worksheets[0];
                var rowCount = worksheet.Dimension.Rows;
                var colCount = worksheet.Dimension.Columns;

                // Build DataTable from Excel
                var dataTable = new DataTable();

                // Add columns using header row
                for (int col = 1; col <= colCount; col++)
                {
                    var columnName = worksheet.Cells[1, col].Text.Trim();
                    if (string.IsNullOrWhiteSpace(columnName))
                        columnName = $"Column{col}";
                    dataTable.Columns.Add(columnName);
                }

                // Add rows
                for (int row = 2; row <= rowCount; row++)
                {
                    var dataRow = dataTable.NewRow();
                    for (int col = 1; col <= colCount; col++)
                    {
                        dataRow[col - 1] = worksheet.Cells[row, col].Text;
                    }
                    dataTable.Rows.Add(dataRow);
                }

                // Bulk insert
                using var connection = new SqlConnection(_connectionString);
                await connection.OpenAsync();

                using var bulkCopy = new SqlBulkCopy(connection)
                {
                    DestinationTableName = tableName
                };

                foreach (DataColumn column in dataTable.Columns)
                {
                    bulkCopy.ColumnMappings.Add(column.ColumnName, column.ColumnName);
                }

                await bulkCopy.WriteToServerAsync(dataTable);

                return "Excel data imported successfully using SqlBulkCopy.";
            }
            catch (Exception ex)
            {
                return $"Error: {ex.Message}";
            }
        }

    }
}
