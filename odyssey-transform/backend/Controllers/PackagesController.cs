using Microsoft.AspNetCore.Mvc;
using OdysseyTransform.Models;
using OdysseyTransform.Services;
using System.Collections.Generic;
using System.Threading.Tasks;
using Microsoft.Data.SqlClient;
using System.Data;
using System;

namespace OdysseyTransform.Controllers
{
    [ApiController]
    [Route("api/[controller]")]
    public class PackagesController : ControllerBase
    {
        private readonly PackageService _packageService;
        private readonly string _connectionString;

        public PackagesController(PackageService packageService, IConfiguration configuration)
        {
            _packageService = packageService;
            _connectionString = configuration.GetConnectionString("DefaultConnection");
        }

        // GET: api/packages
        [HttpGet]
        public async Task<ActionResult<IEnumerable<Package>>> GetPackages()
        {
            var packages = await _packageService.GetPackagesAsync();
            return Ok(packages);
        }

        // GET: api/packages/{id}/exists
        [HttpGet("{id}/exists")]
        public async Task<ActionResult<bool>> PackageExists(int id)
        {
            var package = await _packageService.GetPackageByIdAsync(id);
            return Ok(package != null);
        }

        // GET: api/packages/{id}/departures
        [HttpGet("{id}/departures")]
        public async Task<ActionResult<IEnumerable<PackageDeparture>>> GetPackageDepartures(int id)
        {
            var departures = await _packageService.GetPackageDeparturesAsync(id);
            return Ok(departures);
        }

        // GET: api/packages/{id}/layout
        [HttpGet("{id}/layout")]
        public async Task<ActionResult<IEnumerable<LayoutDay>>> GetPackageLayout(int id, [FromQuery] string departureDay = "all", [FromQuery] int departureId = 0)
        {
            var layoutItems = await _packageService.GetPackageLayoutItemsAsync(id, departureDay, departureId);
            var layoutDays = _packageService.BuildPackageLayout(layoutItems);
            return Ok(layoutDays);
        }

        // GET: api/packages/{id}/prices
        [HttpGet("{id}/prices")]
        public async Task<ActionResult<IEnumerable<PackagePrice>>> GetPackagePrices(int id)
        {
            var prices = await _packageService.GetPackagePricesAsync(id);
            return Ok(prices);
        }

        // GET: api/packages/layoutItem/{id}
        [HttpGet("layoutItem/{id}")]
        public async Task<ActionResult<LayoutItem>> GetLayoutItem(int id)
        {
            var item = await _packageService.GetLayoutItemByIdAsync(id);
            if (item == null)
            {
                return NotFound();
            }
            return Ok(item);
        }

        // POST: api/packages/{id}/layout
        [HttpPost("{id}/layout")]
        public async Task<ActionResult> SavePackageLayout(int id, [FromBody] LayoutChanges changes)
        {
            if (changes.PackageId != id)
            {
                return BadRequest("Package ID in the URL does not match the package ID in the request body");
            }

            // In a real application, you would get the user ID from authentication
            // For now, we'll use a mock user ID
            string userId = "API_USER";

            var success = await _packageService.SavePackageLayoutChangesAsync(changes, userId);
            if (success)
            {
                return Ok(new { success = true, message = "Layout saved successfully" });
            }
            else
            {
                return BadRequest(new { success = false, message = "Failed to save layout changes" });
            }
        }

        // GET: api/packages/search
        [HttpGet("search")]
        public async Task<ActionResult<IEnumerable<Package>>> SearchPackages([FromQuery] string type, [FromQuery] string query)
        {
            if (string.IsNullOrEmpty(type) || string.IsNullOrEmpty(query))
            {
                return BadRequest("Search type and query are required");
            }

            var packages = await _packageService.SearchPackagesAsync(type, query);
            return Ok(packages);
        }

        // GET: api/packages/schema/tablename
        [HttpGet("schema/{tableName}")]
        public ActionResult<IEnumerable<ColumnInfo>> GetTableSchema(string tableName)
        {
            var columns = new List<ColumnInfo>();

            try
            {
                using (var connection = new SqlConnection(_connectionString))
                {
                    connection.Open();

                    // Get column information from INFORMATION_SCHEMA
                    using (var command = new SqlCommand(
                        "SELECT COLUMN_NAME, DATA_TYPE, CHARACTER_MAXIMUM_LENGTH " +
                        "FROM INFORMATION_SCHEMA.COLUMNS " +
                        "WHERE TABLE_NAME = @TableName " +
                        "ORDER BY ORDINAL_POSITION", connection))
                    {
                        command.Parameters.AddWithValue("@TableName", tableName);

                        using (var reader = command.ExecuteReader())
                        {
                            while (reader.Read())
                            {
                                columns.Add(new ColumnInfo
                                {
                                    Name = reader["COLUMN_NAME"].ToString(),
                                    DataType = reader["DATA_TYPE"].ToString(),
                                    MaxLength = reader["CHARACTER_MAXIMUM_LENGTH"] is DBNull
                                        ? null
                                        : (int?)Convert.ToInt32(reader["CHARACTER_MAXIMUM_LENGTH"])
                                });
                            }
                        }
                    }
                }

                return Ok(columns);
            }
            catch (Exception ex)
            {
                return StatusCode(500, new { error = ex.Message });
            }
        }
    }

    // Class to represent column information
    public class ColumnInfo
    {
        public string Name { get; set; }
        public string DataType { get; set; }
        public int? MaxLength { get; set; }
    }
}