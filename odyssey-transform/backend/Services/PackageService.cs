using System;
using System.Collections.Generic;
using System.Data;
using Microsoft.Data.SqlClient;
using System.Linq;
using System.Threading.Tasks;
using Microsoft.Extensions.Configuration;
using OdysseyTransform.Models;

namespace OdysseyTransform.Services
{
    /// <summary>
    /// Service for managing package operations
    /// </summary>
    public class PackageService
    {
        private readonly string _connectionString;

        public PackageService(IConfiguration configuration)
        {
            _connectionString = configuration.GetConnectionString("OdysseyDatabase");
        }

        /// <summary>
        /// Get all packages
        /// </summary>
        public async Task<IEnumerable<Package>> GetPackagesAsync()
        {
            var packages = new List<Package>();

            using (var connection = new SqlConnection(_connectionString))
            {
                await connection.OpenAsync();

                var query = @"
                    SELECT 
                        package_id, 
                        pckg_description, 
                        pckg_status AS status, 
                        creation_usr AS created_by, 
                        creation_date, 
                        no_days, 
                        default_pckg_code AS web_api, 
                        sage_pckg_code AS sage_code, 
                        pax_days,
                        CASE WHEN EXISTS (
                            SELECT 1 FROM dynamic_pricing_package_config WHERE package_id = package_header.package_id
                        ) THEN 1 ELSE 0 END AS has_dynamic_pricing
                    FROM 
                        package_header
                    ORDER BY 
                        pckg_description";

                using (var command = new SqlCommand(query, connection))
                {
                    using (var reader = await command.ExecuteReaderAsync())
                    {
                        while (await reader.ReadAsync())
                        {
                            packages.Add(new Package
                            {
                                Id = Convert.ToInt32(reader["package_id"]),
                                Description = reader["pckg_description"].ToString(),
                                Status = reader["status"].ToString(),
                                CreatedBy = reader["created_by"].ToString(),
                                CreatedOn = Convert.ToDateTime(reader["creation_date"]),
                                Days = Convert.ToInt32(reader["no_days"]),
                                WebApi = reader["web_api"].ToString(),
                                SageCode = reader["sage_code"].ToString(),
                                PaxDays = reader["pax_days"] != DBNull.Value ? Convert.ToInt32(reader["pax_days"]) : null,
                                HasDynamicPricing = Convert.ToBoolean(reader["has_dynamic_pricing"])
                            });
                        }
                    }
                }
            }

            return packages;
        }

        /// <summary>
        /// Get package by ID
        /// </summary>
        public async Task<Package> GetPackageByIdAsync(int packageId)
        {
            using (var connection = new SqlConnection(_connectionString))
            {
                await connection.OpenAsync();

                var query = @"
                    SELECT 
                        package_id, 
                        pckg_description, 
                        pckg_status AS status, 
                        creation_usr AS created_by, 
                        creation_date, 
                        no_days, 
                        default_pckg_code AS web_api, 
                        sage_pckg_code AS sage_code, 
                        pax_days,
                        CASE WHEN EXISTS (
                            SELECT 1 FROM dynamic_pricing_package_config WHERE package_id = package_header.package_id
                        ) THEN 1 ELSE 0 END AS has_dynamic_pricing
                    FROM 
                        package_header
                    WHERE 
                        package_id = @PackageId";

                using (var command = new SqlCommand(query, connection))
                {
                    command.Parameters.AddWithValue("@PackageId", packageId);

                    using (var reader = await command.ExecuteReaderAsync())
                    {
                        if (await reader.ReadAsync())
                        {
                            return new Package
                            {
                                Id = Convert.ToInt32(reader["package_id"]),
                                Description = reader["pckg_description"].ToString(),
                                Status = reader["status"].ToString(),
                                CreatedBy = reader["created_by"].ToString(),
                                CreatedOn = Convert.ToDateTime(reader["creation_date"]),
                                Days = Convert.ToInt32(reader["no_days"]),
                                WebApi = reader["web_api"].ToString(),
                                SageCode = reader["sage_code"].ToString(),
                                PaxDays = reader["pax_days"] != DBNull.Value ? Convert.ToInt32(reader["pax_days"]) : null,
                                HasDynamicPricing = Convert.ToBoolean(reader["has_dynamic_pricing"])
                            };
                        }
                        else
                        {
                            return null;
                        }
                    }
                }
            }
        }

        /// <summary>
        /// Get departure dates for a package
        /// </summary>
        public async Task<IEnumerable<PackageDeparture>> GetPackageDeparturesAsync(int packageId)
        {
            var departures = new List<PackageDeparture>();

            using (var connection = new SqlConnection(_connectionString))
            {
                await connection.OpenAsync();

                var query = @"
                    SELECT DISTINCT 
                        package_id, 
                        start_date, 
                        end_date, 
                        case when start_date = end_date then 
                            datename(dw, start_date) 
                        else 
                            days_of_week 
                        end as days_of_week
                    FROM 
                        package_price 
                    WHERE 
                        package_id = @PackageId 
                        AND price_config_id > 0
                    ORDER BY 
                        start_date, end_date";

                using (var command = new SqlCommand(query, connection))
                {
                    command.Parameters.AddWithValue("@PackageId", packageId);

                    using (var reader = await command.ExecuteReaderAsync())
                    {
                        while (await reader.ReadAsync())
                        {
                            var startDate = Convert.ToDateTime(reader["start_date"]);
                            departures.Add(new PackageDeparture
                            {
                                Id = departures.Count + 1, // Generate ID for frontend use
                                PackageId = Convert.ToInt32(reader["package_id"]),
                                StartDate = startDate,
                                EndDate = Convert.ToDateTime(reader["end_date"]),
                                DayOfWeek = startDate.DayOfWeek.ToString(),
                                DaysOfWeek = reader["days_of_week"].ToString()
                            });
                        }
                    }
                }

                // If no departures with price_config_id > 0, try with price_config_id = 0
                if (departures.Count == 0)
                {
                    query = @"
                        SELECT DISTINCT 
                            package_id, 
                            start_date, 
                            end_date, 
                            case when start_date = end_date then 
                                datename(dw, start_date) 
                            else 
                                days_of_week 
                            end as days_of_week
                        FROM 
                            package_price 
                        WHERE 
                            package_id = @PackageId 
                            AND price_config_id = 0
                        ORDER BY 
                            start_date, end_date";

                    using (var command = new SqlCommand(query, connection))
                    {
                        command.Parameters.AddWithValue("@PackageId", packageId);

                        using (var reader = await command.ExecuteReaderAsync())
                        {
                            while (await reader.ReadAsync())
                            {
                                var startDate = Convert.ToDateTime(reader["start_date"]);
                                departures.Add(new PackageDeparture
                                {
                                    Id = departures.Count + 1, // Generate ID for frontend use
                                    PackageId = Convert.ToInt32(reader["package_id"]),
                                    StartDate = startDate,
                                    EndDate = Convert.ToDateTime(reader["end_date"]),
                                    DayOfWeek = startDate.DayOfWeek.ToString(),
                                    DaysOfWeek = reader["days_of_week"].ToString()
                                });
                            }
                        }
                    }
                }
            }

            return departures;
        }

        /// <summary>
        /// Get layout items for a package
        /// </summary>
        public async Task<IEnumerable<LayoutItem>> GetPackageLayoutItemsAsync(int packageId, string departureDay = "all", int departureId = 0)
        {
            var layoutItems = new List<LayoutItem>();

            using (var connection = new SqlConnection(_connectionString))
            {
                await connection.OpenAsync();

                string dowFilter = string.Empty;
                if (departureDay != "all" && departureDay != null)
                {
                    // Map departure day to character used in database
                    string dayChar = string.Empty;
                    switch (departureDay.ToLower())
                    {
                        case "sun": dayChar = "S"; break;
                        case "mon": dayChar = "M"; break;
                        case "tue": dayChar = "T"; break;
                        case "wed": dayChar = "W"; break;
                        case "thu": dayChar = "Q"; break;
                        case "fri": dayChar = "F"; break;
                        case "sat": dayChar = "J"; break;
                    }

                    if (!string.IsNullOrEmpty(dayChar))
                    {
                        dowFilter = $" AND (days_of_week = 'SMTWQFJ' OR days_of_week LIKE '%{dayChar}%')";
                    }
                }

                string dateFilter = string.Empty;
                if (departureId > 0)
                {
                    // Get the selected departure date
                    var departures = await GetPackageDeparturesAsync(packageId);
                    var selectedDeparture = departures.FirstOrDefault(d => d.Id == departureId);

                    if (selectedDeparture != null)
                    {
                        // Create filter for items that overlap with the selected date range
                        dateFilter = $@" AND (
                            (start_date = '1900-01-01' AND end_date = '1900-01-01') OR
                            (start_date <= '{selectedDeparture.EndDate:yyyy-MM-dd}' AND 
                             end_date >= '{selectedDeparture.StartDate:yyyy-MM-dd}')
                        )";
                    }
                }

                var query = $@"
                    SELECT 
                        pds.detail_id,
                        pds.package_id,
                        pds.contract_id,
                        pds.supplier_id,
                        s.name AS supplier_name,
                        pds.supplier_type,
                        pds.room_type_id,
                        pds.code1,
                        pds.start_day,
                        pds.start_date,
                        pds.end_date,
                        pds.start_time,
                        pds.no_days,
                        pds.est_cost,
                        pds.item_type,
                        pds.invoice,
                        pds.voucher,
                        pds.pool_code,
                        pds.comments,
                        pds.comments2,
                        pds.non_commission,
                        pds.consolidate_mul AS consolidate,
                        pds.div_pax,
                        pds.air_detail AS air_type,
                        pds.class,
                        pds.flight_no AS flight,
                        pds.extend_stay AS extend,
                        pds.link_id,
                        pds.link_group,
                        pds.link_text,
                        pds.gst_tax,
                        pds.currency_code,
                        pds.days_of_week,
                        CASE 
                            WHEN pds.supplier_type = 0 THEN 
                                'Package: ' + ph.pckg_description + ' (' + pds.item_type + ')'
                            WHEN pds.supplier_type IN (1, 8, 10, 12) THEN 
                                lt.description + ': ' + s.name + ' (' + pds.item_type + ')'
                            ELSE 
                                s.name + ' (' + pds.item_type + ')'
                        END AS item_desc,
                        pds.city_id,
                        c.city_name,
                        pds.office_id,
                        pds.department_id,
                        pds.UTC_offset,
                        pds.price_build,
                        pds.itinerary_id,
                        pds.service_address AS address,
                        pds.use_pckg_comm,
                        pds.layout_desc
                    FROM 
                        package_detail_supplier pds
                    LEFT JOIN 
                        supplier s ON pds.supplier_id = s.supplier_id
                    LEFT JOIN 
                        package_header ph ON pds.contract_id = ph.package_id AND pds.supplier_type = 0
                    LEFT JOIN 
                        lookup lt ON lt.type = 'CONTRACT TYPE' AND lt.id = pds.supplier_type
                    LEFT JOIN 
                        city c ON pds.city_id = c.city_id
                    WHERE 
                        pds.package_id = @PackageId
                        {dowFilter}
                        {dateFilter}
                    ORDER BY 
                        pds.start_day, pds.start_time, pds.detail_id";

                using (var command = new SqlCommand(query, connection))
                {
                    command.Parameters.AddWithValue("@PackageId", packageId);

                    using (var reader = await command.ExecuteReaderAsync())
                    {
                        while (await reader.ReadAsync())
                        {
                            layoutItems.Add(new LayoutItem
                            {
                                Id = Convert.ToInt32(reader["detail_id"]),
                                PackageId = Convert.ToInt32(reader["package_id"]),
                                ContractId = Convert.ToInt32(reader["contract_id"]),
                                SupplierId = Convert.ToInt32(reader["supplier_id"]),
                                SupplierName = reader["supplier_name"].ToString(),
                                SupplierType = Convert.ToInt32(reader["supplier_type"]),
                                RoomTypeId = Convert.ToInt32(reader["room_type_id"]),
                                Code1 = Convert.ToInt32(reader["code1"]),
                                StartDay = Convert.ToInt32(reader["start_day"]),
                                StartDate = Convert.ToDateTime(reader["start_date"]),
                                EndDate = Convert.ToDateTime(reader["end_date"]),
                                StartTime = reader["start_time"].ToString(),
                                NoDays = Convert.ToInt32(reader["no_days"]),
                                EstCost = reader["est_cost"] != DBNull.Value ? Convert.ToDecimal(reader["est_cost"]) : 0,
                                ItemType = reader["item_type"].ToString(),
                                Invoice = Convert.ToBoolean(reader["invoice"]),
                                Voucher = Convert.ToInt32(reader["voucher"]),
                                PoolCode = reader["pool_code"].ToString(),
                                Comments = reader["comments"].ToString(),
                                Comments2 = reader["comments2"].ToString(),
                                NonCommission = Convert.ToSingle(reader["non_commission"]),
                                Consolidate = Convert.ToBoolean(reader["consolidate"]),
                                DivPax = Convert.ToInt32(reader["div_pax"]),
                                AirType = reader["air_type"].ToString(),
                                Class = reader["class"].ToString(),
                                Flight = reader["flight"].ToString(),
                                Extend = Convert.ToBoolean(reader["extend"]),
                                LinkId = reader["link_id"] != DBNull.Value ? Convert.ToSingle(reader["link_id"]) : 0,
                                LinkGroup = reader["link_group"] != DBNull.Value ? Convert.ToInt32(reader["link_group"]) : 0,
                                LinkText = reader["link_text"].ToString(),
                                GstTax = reader["gst_tax"] != DBNull.Value ? Convert.ToDecimal(reader["gst_tax"]) : 0,
                                CurrencyCode = reader["currency_code"].ToString(),
                                DaysOfWeek = reader["days_of_week"].ToString(),
                                ItemDesc = reader["item_desc"].ToString(),
                                CityId = reader["city_id"] != DBNull.Value ? Convert.ToInt32(reader["city_id"]) : 0,
                                CityName = reader["city_name"].ToString(),
                                OfficeId = reader["office_id"] != DBNull.Value ? Convert.ToInt32(reader["office_id"]) : 0,
                                DepartmentId = reader["department_id"] != DBNull.Value ? Convert.ToInt32(reader["department_id"]) : 0,
                                UTCOffset = reader["UTC_offset"] != DBNull.Value ? Convert.ToInt32(reader["UTC_offset"]) : 0,
                                PriceBuild = Convert.ToBoolean(reader["price_build"]),
                                ItineraryId = reader["itinerary_id"].ToString(),
                                Address = reader["address"].ToString(),
                                UsePackageCommission = Convert.ToBoolean(reader["use_pckg_comm"]),
                                LayoutDesc = reader["layout_desc"].ToString()
                            });
                        }
                    }
                }
            }

            return layoutItems;
        }

        /// <summary>
        /// Build the layout hierarchy from layout items
        /// </summary>
        public IEnumerable<LayoutDay> BuildPackageLayout(IEnumerable<LayoutItem> layoutItems, string currentUpgradeGroup = null)
        {
            var days = new List<LayoutDay>();

            // Create pre-accommodations day (Day 0)
            var preAccomDay = new LayoutDay
            {
                Day = 0,
                Name = "Pre Accommodations",
                Type = "day"
            };
            days.Add(preAccomDay);

            // Get days from first layout item with no_days > 0
            var maxDay = layoutItems.Any() ? layoutItems.Max(i => i.StartDay + i.NoDays - 1) : 0;
            var firstItemWithDays = layoutItems.FirstOrDefault(i => i.NoDays > 0);
            int numDays = firstItemWithDays != null ? firstItemWithDays.NoDays : 1;

            // Create regular days
            for (int i = 1; i <= Math.Max(numDays, maxDay); i++)
            {
                var day = new LayoutDay
                {
                    Day = i,
                    Name = $"Day {i}",
                    Type = "day"
                };

                // Check if there's a city for this day
                var cityItems = layoutItems.Where(item =>
                    (item.StartDay <= i && (item.StartDay + item.NoDays - 1) >= i) &&
                    (item.SupplierType == 1 || item.SupplierType == 10 || item.SupplierType == 12) &&
                    !string.IsNullOrEmpty(item.CityName)
                ).ToList();

                if (cityItems.Any())
                {
                    day.CityName = cityItems.First().CityName;
                    day.Name = $"Day {i}   City: {day.CityName}";
                }

                days.Add(day);
            }

            // Create post-accommodations day (Day 99)
            var postAccomDay = new LayoutDay
            {
                Day = 99,
                Name = "Post Accommodations",
                Type = "day"
            };
            days.Add(postAccomDay);

            // Add layout items to respective days
            foreach (var item in layoutItems)
            {
                for (int j = 0; j < Math.Max(1, item.NoDays); j++)
                {
                    int dayIndex = item.StartDay + j;

                    // Find the corresponding day
                    var day = days.FirstOrDefault(d => d.Day == dayIndex);
                    if (day == null) continue;

                    // Create node for the item
                    var node = new LayoutNode
                    {
                        Id = item.Id,
                        Name = item.ItemDesc,
                        SupplierId = item.SupplierId,
                        LinkGroup = item.LinkGroup,
                        LinkId = item.LinkId,
                        IsUpgradeOption = !string.IsNullOrEmpty(currentUpgradeGroup) &&
                                        item.LinkGroup > 0 &&
                                        currentUpgradeGroup == $"(G{item.LinkGroup})"
                    };

                    // Add node to the day children
                    day.Children.Add(node);
                }
            }

            // Sort items within each day by start time
            foreach (var day in days)
            {
                day.Children = day.Children
                    .OrderBy(n => layoutItems.FirstOrDefault(i => i.Id == n.Id)?.StartTime)
                    .ToList();
            }

            return days;
        }

        /// <summary>
        /// Get package price information
        /// </summary>
        public async Task<IEnumerable<PackagePrice>> GetPackagePricesAsync(int packageId)
        {
            var prices = new List<PackagePrice>();

            using (var connection = new SqlConnection(_connectionString))
            {
                await connection.OpenAsync();

                var query = @"
                    SELECT 
                        price_id,
                        package_id,
                        start_date,
                        end_date,
                        'Package: ' + CONVERT(VARCHAR, price_config_id) AS description,
                        adult_price,
                        child_price,
                        single_supp
                    FROM 
                        package_price 
                    WHERE 
                        package_id = @PackageId
                    ORDER BY 
                        start_date, price_config_id";

                using (var command = new SqlCommand(query, connection))
                {
                    command.Parameters.AddWithValue("@PackageId", packageId);

                    using (var reader = await command.ExecuteReaderAsync())
                    {
                        while (await reader.ReadAsync())
                        {
                            prices.Add(new PackagePrice
                            {
                                Id = Convert.ToInt32(reader["price_id"]),
                                PackageId = Convert.ToInt32(reader["package_id"]),
                                StartDate = Convert.ToDateTime(reader["start_date"]),
                                EndDate = Convert.ToDateTime(reader["end_date"]),
                                Description = reader["description"].ToString(),
                                AdultPrice = reader["adult_price"] != DBNull.Value ? Convert.ToDecimal(reader["adult_price"]) : 0,
                                ChildPrice = reader["child_price"] != DBNull.Value ? Convert.ToDecimal(reader["child_price"]) : 0,
                                SingleSupp = reader["single_supp"] != DBNull.Value ? Convert.ToDecimal(reader["single_supp"]) : 0
                            });
                        }
                    }
                }
            }

            return prices;
        }

        /// <summary>
        /// Get a specific layout item by ID
        /// </summary>
        public async Task<LayoutItem> GetLayoutItemByIdAsync(int itemId)
        {
            using (var connection = new SqlConnection(_connectionString))
            {
                await connection.OpenAsync();

                var query = @"
                    SELECT 
                        pds.detail_id,
                        pds.package_id,
                        pds.contract_id,
                        pds.supplier_id,
                        s.name AS supplier_name,
                        pds.supplier_type,
                        pds.room_type_id,
                        pds.code1,
                        pds.start_day,
                        pds.start_date,
                        pds.end_date,
                        pds.start_time,
                        pds.no_days,
                        pds.est_cost,
                        pds.item_type,
                        pds.invoice,
                        pds.voucher,
                        pds.pool_code,
                        pds.comments,
                        pds.comments2,
                        pds.non_commission,
                        pds.consolidate_mul AS consolidate,
                        pds.div_pax,
                        pds.air_detail AS air_type,
                        pds.class,
                        pds.flight_no AS flight,
                        pds.extend_stay AS extend,
                        pds.link_id,
                        pds.link_group,
                        pds.link_text,
                        pds.gst_tax,
                        pds.currency_code,
                        pds.days_of_week,
                        CASE 
                            WHEN pds.supplier_type = 0 THEN 
                                'Package: ' + ph.pckg_description + ' (' + pds.item_type + ')'
                            WHEN pds.supplier_type IN (1, 8, 10, 12) THEN 
                                lt.description + ': ' + s.name + ' (' + pds.item_type + ')'
                            ELSE 
                                s.name + ' (' + pds.item_type + ')'
                        END AS item_desc,
                        pds.city_id,
                        c.city_name,
                        pds.office_id,
                        pds.department_id,
                        pds.UTC_offset,
                        pds.price_build,
                        pds.itinerary_id,
                        pds.service_address AS address,
                        pds.use_pckg_comm,
                        pds.layout_desc
                    FROM 
                        package_detail_supplier pds
                    LEFT JOIN 
                        supplier s ON pds.supplier_id = s.supplier_id
                    LEFT JOIN 
                        package_header ph ON pds.contract_id = ph.package_id AND pds.supplier_type = 0
                    LEFT JOIN 
                        lookup lt ON lt.type = 'CONTRACT TYPE' AND lt.id = pds.supplier_type
                    LEFT JOIN 
                        city c ON pds.city_id = c.city_id
                    WHERE 
                        pds.detail_id = @ItemId";

                using (var command = new SqlCommand(query, connection))
                {
                    command.Parameters.AddWithValue("@ItemId", itemId);

                    using (var reader = await command.ExecuteReaderAsync())
                    {
                        if (await reader.ReadAsync())
                        {
                            return new LayoutItem
                            {
                                Id = Convert.ToInt32(reader["detail_id"]),
                                PackageId = Convert.ToInt32(reader["package_id"]),
                                ContractId = Convert.ToInt32(reader["contract_id"]),
                                SupplierId = Convert.ToInt32(reader["supplier_id"]),
                                SupplierName = reader["supplier_name"].ToString(),
                                SupplierType = Convert.ToInt32(reader["supplier_type"]),
                                RoomTypeId = Convert.ToInt32(reader["room_type_id"]),
                                Code1 = Convert.ToInt32(reader["code1"]),
                                StartDay = Convert.ToInt32(reader["start_day"]),
                                StartDate = Convert.ToDateTime(reader["start_date"]),
                                EndDate = Convert.ToDateTime(reader["end_date"]),
                                StartTime = reader["start_time"].ToString(),
                                NoDays = Convert.ToInt32(reader["no_days"]),
                                EstCost = reader["est_cost"] != DBNull.Value ? Convert.ToDecimal(reader["est_cost"]) : 0,
                                ItemType = reader["item_type"].ToString(),
                                Invoice = Convert.ToBoolean(reader["invoice"]),
                                Voucher = Convert.ToInt32(reader["voucher"]),
                                PoolCode = reader["pool_code"].ToString(),
                                Comments = reader["comments"].ToString(),
                                Comments2 = reader["comments2"].ToString(),
                                NonCommission = Convert.ToSingle(reader["non_commission"]),
                                Consolidate = Convert.ToBoolean(reader["consolidate"]),
                                DivPax = Convert.ToInt32(reader["div_pax"]),
                                AirType = reader["air_type"].ToString(),
                                Class = reader["class"].ToString(),
                                Flight = reader["flight"].ToString(),
                                Extend = Convert.ToBoolean(reader["extend"]),
                                LinkId = reader["link_id"] != DBNull.Value ? Convert.ToSingle(reader["link_id"]) : 0,
                                LinkGroup = reader["link_group"] != DBNull.Value ? Convert.ToInt32(reader["link_group"]) : 0,
                                LinkText = reader["link_text"].ToString(),
                                GstTax = reader["gst_tax"] != DBNull.Value ? Convert.ToDecimal(reader["gst_tax"]) : 0,
                                CurrencyCode = reader["currency_code"].ToString(),
                                DaysOfWeek = reader["days_of_week"].ToString(),
                                ItemDesc = reader["item_desc"].ToString(),
                                CityId = reader["city_id"] != DBNull.Value ? Convert.ToInt32(reader["city_id"]) : 0,
                                CityName = reader["city_name"].ToString(),
                                OfficeId = reader["office_id"] != DBNull.Value ? Convert.ToInt32(reader["office_id"]) : 0,
                                DepartmentId = reader["department_id"] != DBNull.Value ? Convert.ToInt32(reader["department_id"]) : 0,
                                UTCOffset = reader["UTC_offset"] != DBNull.Value ? Convert.ToInt32(reader["UTC_offset"]) : 0,
                                PriceBuild = Convert.ToBoolean(reader["price_build"]),
                                ItineraryId = reader["itinerary_id"].ToString(),
                                Address = reader["address"].ToString(),
                                UsePackageCommission = Convert.ToBoolean(reader["use_pckg_comm"]),
                                LayoutDesc = reader["layout_desc"].ToString()
                            };
                        }
                        else
                        {
                            return null;
                        }
                    }
                }
            }
        }

        /// <summary>
        /// Save changes to a package layout
        /// </summary>
        public async Task<bool> SavePackageLayoutChangesAsync(LayoutChanges changes, string userId)
        {
            using (var connection = new SqlConnection(_connectionString))
            {
                await connection.OpenAsync();

                // Start a transaction
                using (var transaction = connection.BeginTransaction())
                {
                    try
                    {
                        // Process new items
                        foreach (var item in changes.NewItems)
                        {
                            var insertQuery = @"
                                INSERT INTO package_detail_supplier (
                                    package_id, contract_id, supplier_id, room_type_id, code1, 
                                    supplier_type, class, flight_no, start_date, start_time, no_days, est_cost, 
                                    item_type, invoice, voucher, pool_code, comments, non_commission, consolidate_mul, 
                                    div_pax, extend_stay, air_detail, link_id, comments2, start_day, end_date, 
                                    link_group, link_text, gst_tax, currency_code, days_of_week, office_id, department_id, 
                                    UTC_offset, price_build, city_id, itinerary_id, service_address, use_pckg_comm, layout_desc,
                                    creation_date, created_by
                                ) VALUES (
                                    @PackageId, @ContractId, @SupplierId, @RoomTypeId, @Code1,
                                    @SupplierType, @Class, @Flight, @StartDate, @StartTime, @NoDays, @EstCost,
                                    @ItemType, @Invoice, @Voucher, @PoolCode, @Comments, @NonCommission, @Consolidate,
                                    @DivPax, @Extend, @AirType, @LinkId, @Comments2, @StartDay, @EndDate,
                                    @LinkGroup, @LinkText, @GstTax, @CurrencyCode, @DaysOfWeek, @OfficeId, @DepartmentId,
                                    @UTCOffset, @PriceBuild, @CityId, @ItineraryId, @Address, @UsePackageCommission, @LayoutDesc,
                                    GETDATE(), @UserId
                                );
                                
                                -- Record the change
                                INSERT INTO package_detail_supplier_change (
                                    package_id, action_code, usr_id, creation_date,
                                    contract_id, supplier_id, room_type_id, code1,
                                    supplier_type, class, flight_no, start_date, start_time, no_days, est_cost,
                                    item_type, invoice, voucher, pool_code, comments, non_commission, consolidate_mul,
                                    div_pax, extend_stay, air_detail, link_id, comments2, start_day, end_date,
                                    link_group, link_text, gst_tax, currency_code, days_of_week, office_id, department_id,
                                    UTC_offset, price_build, city_id, itinerary_id, service_address, use_pckg_comm, layout_desc
                                ) VALUES (
                                    @PackageId, 'I', @UserId, GETDATE(),
                                    @ContractId, @SupplierId, @RoomTypeId, @Code1,
                                    @SupplierType, @Class, @Flight, @StartDate, @StartTime, @NoDays, @EstCost,
                                    @ItemType, @Invoice, @Voucher, @PoolCode, @Comments, @NonCommission, @Consolidate,
                                    @DivPax, @Extend, @AirType, @LinkId, @Comments2, @StartDay, @EndDate,
                                    @LinkGroup, @LinkText, @GstTax, @CurrencyCode, @DaysOfWeek, @OfficeId, @DepartmentId,
                                    @UTCOffset, @PriceBuild, @CityId, @ItineraryId, @Address, @UsePackageCommission, @LayoutDesc
                                )";

                            using (var command = new SqlCommand(insertQuery, connection, transaction))
                            {
                                AddLayoutItemParameters(command, item, userId);
                                await command.ExecuteNonQueryAsync();
                            }
                        }

                        // Process modified items
                        foreach (var item in changes.ModifiedItems)
                        {
                            var updateQuery = @"
                                UPDATE package_detail_supplier SET
                                    contract_id = @ContractId,
                                    supplier_id = @SupplierId,
                                    room_type_id = @RoomTypeId,
                                    code1 = @Code1,
                                    supplier_type = @SupplierType,
                                    class = @Class,
                                    flight_no = @Flight,
                                    start_date = @StartDate,
                                    start_time = @StartTime,
                                    no_days = @NoDays,
                                    est_cost = @EstCost,
                                    item_type = @ItemType,
                                    invoice = @Invoice,
                                    voucher = @Voucher,
                                    pool_code = @PoolCode,
                                    comments = @Comments,
                                    non_commission = @NonCommission,
                                    consolidate_mul = @Consolidate,
                                    div_pax = @DivPax,
                                    extend_stay = @Extend,
                                    air_detail = @AirType,
                                    link_id = @LinkId,
                                    comments2 = @Comments2,
                                    start_day = @StartDay,
                                    end_date = @EndDate,
                                    link_group = @LinkGroup,
                                    link_text = @LinkText,
                                    gst_tax = @GstTax,
                                    currency_code = @CurrencyCode,
                                    days_of_week = @DaysOfWeek,
                                    office_id = @OfficeId,
                                    department_id = @DepartmentId,
                                    UTC_offset = @UTCOffset,
                                    price_build = @PriceBuild,
                                    city_id = @CityId,
                                    itinerary_id = @ItineraryId,
                                    service_address = @Address,
                                    use_pckg_comm = @UsePackageCommission,
                                    layout_desc = @LayoutDesc,
                                    update_date = GETDATE(),
                                    updated_by = @UserId
                                WHERE
                                    detail_id = @Id;
                                
                                -- Record the change
                                INSERT INTO package_detail_supplier_change (
                                    package_id, action_code, usr_id, creation_date, detail_id,
                                    contract_id, supplier_id, room_type_id, code1,
                                    supplier_type, class, flight_no, start_date, start_time, no_days, est_cost,
                                    item_type, invoice, voucher, pool_code, comments, non_commission, consolidate_mul,
                                    div_pax, extend_stay, air_detail, link_id, comments2, start_day, end_date,
                                    link_group, link_text, gst_tax, currency_code, days_of_week, office_id, department_id,
                                    UTC_offset, price_build, city_id, itinerary_id, service_address, use_pckg_comm, layout_desc
                                ) VALUES (
                                    @PackageId, 'U', @UserId, GETDATE(), @Id,
                                    @ContractId, @SupplierId, @RoomTypeId, @Code1,
                                    @SupplierType, @Class, @Flight, @StartDate, @StartTime, @NoDays, @EstCost,
                                    @ItemType, @Invoice, @Voucher, @PoolCode, @Comments, @NonCommission, @Consolidate,
                                    @DivPax, @Extend, @AirType, @LinkId, @Comments2, @StartDay, @EndDate,
                                    @LinkGroup, @LinkText, @GstTax, @CurrencyCode, @DaysOfWeek, @OfficeId, @DepartmentId,
                                    @UTCOffset, @PriceBuild, @CityId, @ItineraryId, @Address, @UsePackageCommission, @LayoutDesc
                                )";

                            using (var command = new SqlCommand(updateQuery, connection, transaction))
                            {
                                command.Parameters.AddWithValue("@Id", item.Id);
                                AddLayoutItemParameters(command, item, userId);
                                await command.ExecuteNonQueryAsync();
                            }
                        }

                        // Process deleted items
                        foreach (var itemId in changes.DeletedItems)
                        {
                            // First, get the item details to record the deletion
                            var item = await GetLayoutItemByIdAsync(itemId);
                            if (item != null)
                            {
                                var deleteQuery = @"
                                    -- Record the deletion
                                    INSERT INTO package_detail_supplier_change (
                                        package_id, action_code, usr_id, creation_date, detail_id,
                                        contract_id, supplier_id, room_type_id, code1,
                                        supplier_type, class, flight_no, start_date, start_time, no_days, est_cost,
                                        item_type, invoice, voucher, pool_code, comments, non_commission, consolidate_mul,
                                        div_pax, extend_stay, air_detail, link_id, comments2, start_day, end_date,
                                        link_group, link_text, gst_tax, currency_code, days_of_week, office_id, department_id,
                                        UTC_offset, price_build, city_id, itinerary_id, service_address, use_pckg_comm, layout_desc
                                    ) VALUES (
                                        @PackageId, 'D', @UserId, GETDATE(), @Id,
                                        @ContractId, @SupplierId, @RoomTypeId, @Code1,
                                        @SupplierType, @Class, @Flight, @StartDate, @StartTime, @NoDays, @EstCost,
                                        @ItemType, @Invoice, @Voucher, @PoolCode, @Comments, @NonCommission, @Consolidate,
                                        @DivPax, @Extend, @AirType, @LinkId, @Comments2, @StartDay, @EndDate,
                                        @LinkGroup, @LinkText, @GstTax, @CurrencyCode, @DaysOfWeek, @OfficeId, @DepartmentId,
                                        @UTCOffset, @PriceBuild, @CityId, @ItineraryId, @Address, @UsePackageCommission, @LayoutDesc
                                    );
                                    
                                    -- Delete the item
                                    DELETE FROM package_detail_supplier WHERE detail_id = @Id";

                                using (var command = new SqlCommand(deleteQuery, connection, transaction))
                                {
                                    command.Parameters.AddWithValue("@Id", itemId);
                                    AddLayoutItemParameters(command, item, userId);
                                    await command.ExecuteNonQueryAsync();
                                }
                            }
                        }

                        // Commit the transaction
                        transaction.Commit();
                        return true;
                    }
                    catch (Exception)
                    {
                        // Roll back the transaction in case of an error
                        transaction.Rollback();
                        throw;
                    }
                }
            }
        }

        /// <summary>
        /// Helper method to add layout item parameters to a command
        /// </summary>
        private void AddLayoutItemParameters(SqlCommand command, LayoutItem item, string userId)
        {
            command.Parameters.AddWithValue("@PackageId", item.PackageId);
            command.Parameters.AddWithValue("@ContractId", item.ContractId);
            command.Parameters.AddWithValue("@SupplierId", item.SupplierId);
            command.Parameters.AddWithValue("@RoomTypeId", item.RoomTypeId);
            command.Parameters.AddWithValue("@Code1", item.Code1);
            command.Parameters.AddWithValue("@SupplierType", item.SupplierType);
            command.Parameters.AddWithValue("@Class", item.Class ?? (object)DBNull.Value);
            command.Parameters.AddWithValue("@Flight", item.Flight ?? (object)DBNull.Value);
            command.Parameters.AddWithValue("@StartDate", item.StartDate);
            command.Parameters.AddWithValue("@StartTime", item.StartTime);
            command.Parameters.AddWithValue("@NoDays", item.NoDays);
            command.Parameters.AddWithValue("@EstCost", item.EstCost);
            command.Parameters.AddWithValue("@ItemType", item.ItemType);
            command.Parameters.AddWithValue("@Invoice", item.Invoice);
            command.Parameters.AddWithValue("@Voucher", item.Voucher);
            command.Parameters.AddWithValue("@PoolCode", item.PoolCode ?? (object)DBNull.Value);
            command.Parameters.AddWithValue("@Comments", item.Comments ?? (object)DBNull.Value);
            command.Parameters.AddWithValue("@NonCommission", item.NonCommission);
            command.Parameters.AddWithValue("@Consolidate", item.Consolidate);
            command.Parameters.AddWithValue("@DivPax", item.DivPax);
            command.Parameters.AddWithValue("@Extend", item.Extend);
            command.Parameters.AddWithValue("@AirType", item.AirType ?? (object)DBNull.Value);
            command.Parameters.AddWithValue("@LinkId", item.LinkId == 0 ? (object)DBNull.Value : item.LinkId);
            command.Parameters.AddWithValue("@Comments2", item.Comments2 ?? (object)DBNull.Value);
            command.Parameters.AddWithValue("@StartDay", item.StartDay);
            command.Parameters.AddWithValue("@EndDate", item.EndDate);
            command.Parameters.AddWithValue("@LinkGroup", item.LinkGroup == 0 ? (object)DBNull.Value : item.LinkGroup);
            command.Parameters.AddWithValue("@LinkText", item.LinkText ?? (object)DBNull.Value);
            command.Parameters.AddWithValue("@GstTax", item.GstTax);
            command.Parameters.AddWithValue("@CurrencyCode", item.CurrencyCode ?? (object)DBNull.Value);
            command.Parameters.AddWithValue("@DaysOfWeek", item.DaysOfWeek ?? "SMTWQFJ");
            command.Parameters.AddWithValue("@OfficeId", item.OfficeId);
            command.Parameters.AddWithValue("@DepartmentId", item.DepartmentId);
            command.Parameters.AddWithValue("@UTCOffset", item.UTCOffset);
            command.Parameters.AddWithValue("@PriceBuild", item.PriceBuild);
            command.Parameters.AddWithValue("@CityId", item.CityId);
            command.Parameters.AddWithValue("@ItineraryId", item.ItineraryId ?? (object)DBNull.Value);
            command.Parameters.AddWithValue("@Address", item.Address ?? (object)DBNull.Value);
            command.Parameters.AddWithValue("@UsePackageCommission", item.UsePackageCommission);
            command.Parameters.AddWithValue("@LayoutDesc", item.LayoutDesc ?? (object)DBNull.Value);
            command.Parameters.AddWithValue("@UserId", userId);
        }

        /// <summary>
        /// Search for packages based on various criteria
        /// </summary>
        /// <param name="type">The type of search (id, description, creator, status, etc.)</param>
        /// <param name="query">The search query text</param>
        /// <returns>List of packages matching the search criteria</returns>
        public async Task<IEnumerable<Package>> SearchPackagesAsync(string type, string query)
        {
            var packages = new List<Package>();
            string sqlQuery;

            using (var connection = new SqlConnection(_connectionString))
            {
                await connection.OpenAsync();

                // Build the query based on the search type
                switch (type.ToLower())
                {
                    case "id":
                        // Search by package ID (exact match if numeric)
                        if (int.TryParse(query, out int packageId))
                        {
                            sqlQuery = @"
                                SELECT 
                                    package_id, 
                                    pckg_description, 
                                    pckg_status AS status, 
                                    creation_usr AS created_by, 
                                    creation_date, 
                                    no_days, 
                                    default_pckg_code AS web_api, 
                                    sage_pckg_code AS sage_code, 
                                    pax_days,
                                    CASE WHEN EXISTS (
                                        SELECT 1 FROM dynamic_pricing_package_config WHERE package_id = package_header.package_id
                                    ) THEN 1 ELSE 0 END AS has_dynamic_pricing
                                FROM 
                                    package_header
                                WHERE 
                                    package_id = @Query";
                        }
                        else
                        {
                            // No results for non-numeric ID search
                            return packages;
                        }
                        break;

                    case "description":
                        // Search by package description (contains)
                        sqlQuery = @"
                            SELECT 
                                package_id, 
                                pckg_description, 
                                pckg_status AS status, 
                                creation_usr AS created_by, 
                                creation_date, 
                                no_days, 
                                default_pckg_code AS web_api, 
                                sage_pckg_code AS sage_code, 
                                pax_days,
                                CASE WHEN EXISTS (
                                    SELECT 1 FROM dynamic_pricing_package_config WHERE package_id = package_header.package_id
                                ) THEN 1 ELSE 0 END AS has_dynamic_pricing
                            FROM 
                                package_header
                            WHERE 
                                pckg_description LIKE @LikeQuery
                            ORDER BY 
                                pckg_description";
                        break;

                    case "creator":
                        // Search by creator (contains)
                        sqlQuery = @"
                            SELECT 
                                package_id, 
                                pckg_description, 
                                pckg_status AS status, 
                                creation_usr AS created_by, 
                                creation_date, 
                                no_days, 
                                default_pckg_code AS web_api, 
                                sage_pckg_code AS sage_code, 
                                pax_days,
                                CASE WHEN EXISTS (
                                    SELECT 1 FROM dynamic_pricing_package_config WHERE package_id = package_header.package_id
                                ) THEN 1 ELSE 0 END AS has_dynamic_pricing
                            FROM 
                                package_header
                            WHERE 
                                creation_usr LIKE @LikeQuery
                            ORDER BY 
                                pckg_description";
                        break;

                    case "status":
                        // Search by status (contains)
                        sqlQuery = @"
                            SELECT 
                                package_id, 
                                pckg_description, 
                                pckg_status AS status, 
                                creation_usr AS created_by, 
                                creation_date, 
                                no_days, 
                                default_pckg_code AS web_api, 
                                sage_pckg_code AS sage_code, 
                                pax_days,
                                CASE WHEN EXISTS (
                                    SELECT 1 FROM dynamic_pricing_package_config WHERE package_id = package_header.package_id
                                ) THEN 1 ELSE 0 END AS has_dynamic_pricing
                            FROM 
                                package_header
                            WHERE 
                                pckg_status LIKE @LikeQuery
                            ORDER BY 
                                pckg_description";
                        break;

                    case "brand":
                        // Search by brand
                        sqlQuery = @"
                            SELECT 
                                ph.package_id, 
                                ph.pckg_description, 
                                ph.pckg_status AS status, 
                                ph.creation_usr AS created_by, 
                                ph.creation_date, 
                                ph.no_days, 
                                ph.default_pckg_code AS web_api, 
                                ph.sage_pckg_code AS sage_code, 
                                ph.pax_days,
                                CASE WHEN EXISTS (
                                    SELECT 1 FROM dynamic_pricing_package_config WHERE package_id = ph.package_id
                                ) THEN 1 ELSE 0 END AS has_dynamic_pricing
                            FROM 
                                package_header ph
                            JOIN 
                                lookup l ON ph.brand_id = l.id
                            WHERE 
                                l.type = 'BRAND' AND
                                l.description LIKE @LikeQuery
                            ORDER BY 
                                ph.pckg_description";
                        break;

                    case "type":
                        // Search by package type
                        sqlQuery = @"
                            SELECT 
                                ph.package_id, 
                                ph.pckg_description, 
                                ph.pckg_status AS status, 
                                ph.creation_usr AS created_by, 
                                ph.creation_date, 
                                ph.no_days, 
                                ph.default_pckg_code AS web_api, 
                                ph.sage_pckg_code AS sage_code, 
                                ph.pax_days,
                                CASE WHEN EXISTS (
                                    SELECT 1 FROM dynamic_pricing_package_config WHERE package_id = ph.package_id
                                ) THEN 1 ELSE 0 END AS has_dynamic_pricing
                            FROM 
                                package_header ph
                            JOIN 
                                lookup l ON ph.pckg_type = l.id
                            WHERE 
                                l.type = 'PACKAGE TYPE' AND
                                l.description LIKE @LikeQuery
                            ORDER BY 
                                ph.pckg_description";
                        break;

                    case "market":
                        // Search by tour market
                        sqlQuery = @"
                            SELECT 
                                ph.package_id, 
                                ph.pckg_description, 
                                ph.pckg_status AS status, 
                                ph.creation_usr AS created_by, 
                                ph.creation_date, 
                                ph.no_days, 
                                ph.default_pckg_code AS web_api, 
                                ph.sage_pckg_code AS sage_code, 
                                ph.pax_days,
                                CASE WHEN EXISTS (
                                    SELECT 1 FROM dynamic_pricing_package_config WHERE package_id = ph.package_id
                                ) THEN 1 ELSE 0 END AS has_dynamic_pricing
                            FROM 
                                package_header ph
                            JOIN 
                                lookup l ON ph.tour_market_id = l.id
                            WHERE 
                                l.type = 'TOUR MARKET' AND
                                l.description LIKE @LikeQuery
                            ORDER BY 
                                ph.pckg_description";
                        break;

                    case "classification":
                        // Search by tour classification
                        sqlQuery = @"
                            SELECT 
                                ph.package_id, 
                                ph.pckg_description, 
                                ph.pckg_status AS status, 
                                ph.creation_usr AS created_by, 
                                ph.creation_date, 
                                ph.no_days, 
                                ph.default_pckg_code AS web_api, 
                                ph.sage_pckg_code AS sage_code, 
                                ph.pax_days,
                                CASE WHEN EXISTS (
                                    SELECT 1 FROM dynamic_pricing_package_config WHERE package_id = ph.package_id
                                ) THEN 1 ELSE 0 END AS has_dynamic_pricing
                            FROM 
                                package_header ph
                            JOIN 
                                lookup l ON ph.tour_classification_id = l.id
                            WHERE 
                                l.type = 'TOUR CLASSIFICATION' AND
                                l.description LIKE @LikeQuery
                            ORDER BY 
                                ph.pckg_description";
                        break;

                    default:
                        // Default to search by description
                        sqlQuery = @"
                            SELECT 
                                package_id, 
                                pckg_description, 
                                pckg_status AS status, 
                                creation_usr AS created_by, 
                                creation_date, 
                                no_days, 
                                default_pckg_code AS web_api, 
                                sage_pckg_code AS sage_code, 
                                pax_days,
                                CASE WHEN EXISTS (
                                    SELECT 1 FROM dynamic_pricing_package_config WHERE package_id = package_header.package_id
                                ) THEN 1 ELSE 0 END AS has_dynamic_pricing
                            FROM 
                                package_header
                            WHERE 
                                pckg_description LIKE @LikeQuery
                            ORDER BY 
                                pckg_description";
                        break;
                }

                using (var command = new SqlCommand(sqlQuery, connection))
                {
                    // Add parameters based on search type
                    if (type.ToLower() == "id" && int.TryParse(query, out int _))
                    {
                        command.Parameters.AddWithValue("@Query", int.Parse(query));
                    }
                    else
                    {
                        // For text searches, use LIKE with % wildcards
                        command.Parameters.AddWithValue("@LikeQuery", $"%{query}%");
                    }

                    using (var reader = await command.ExecuteReaderAsync())
                    {
                        while (await reader.ReadAsync())
                        {
                            packages.Add(new Package
                            {
                                Id = Convert.ToInt32(reader["package_id"]),
                                Description = reader["pckg_description"].ToString(),
                                Status = reader["status"].ToString(),
                                CreatedBy = reader["created_by"].ToString(),
                                CreatedOn = Convert.ToDateTime(reader["creation_date"]),
                                Days = Convert.ToInt32(reader["no_days"]),
                                WebApi = reader["web_api"].ToString(),
                                SageCode = reader["sage_code"].ToString(),
                                PaxDays = reader["pax_days"] != DBNull.Value ? Convert.ToInt32(reader["pax_days"]) : null,
                                HasDynamicPricing = Convert.ToBoolean(reader["has_dynamic_pricing"])
                            });
                        }
                    }
                }
            }

            return packages;
        }
    }
}