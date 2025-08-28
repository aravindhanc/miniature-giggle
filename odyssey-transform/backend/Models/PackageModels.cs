using System;
using System.Collections.Generic;

namespace OdysseyTransform.Models
{
    /// <summary>
    /// Represents a package in the system
    /// </summary>
    public class Package
    {
        public int Id { get; set; }
        public string Description { get; set; }
        public string Status { get; set; }
        public string CreatedBy { get; set; }
        public DateTime CreatedOn { get; set; }
        public int Days { get; set; }
        public string WebApi { get; set; }
        public string SageCode { get; set; }
        public int? PaxDays { get; set; }
        public bool HasDynamicPricing { get; set; }
    }

    /// <summary>
    /// Represents a departure date for a package
    /// </summary>
    public class PackageDeparture
    {
        public int Id { get; set; }
        public int PackageId { get; set; }
        public DateTime StartDate { get; set; }
        public DateTime EndDate { get; set; }
        public string DayOfWeek { get; set; }
        public string DaysOfWeek { get; set; }
    }

    /// <summary>
    /// Represents a layout item in a package
    /// </summary>
    public class LayoutItem
    {
        public int Id { get; set; }
        public int PackageId { get; set; }
        public int ContractId { get; set; }
        public int SupplierId { get; set; }
        public string SupplierName { get; set; }
        public int SupplierType { get; set; }
        public int RoomTypeId { get; set; }
        public int Code1 { get; set; }
        public int StartDay { get; set; }
        public DateTime StartDate { get; set; }
        public DateTime EndDate { get; set; }
        public string StartTime { get; set; }
        public int NoDays { get; set; }
        public decimal EstCost { get; set; }
        public string ItemType { get; set; }
        public bool Invoice { get; set; }
        public int Voucher { get; set; }
        public string PoolCode { get; set; }
        public string Comments { get; set; }
        public string Comments2 { get; set; }
        public float NonCommission { get; set; }
        public bool Consolidate { get; set; }
        public int DivPax { get; set; }
        public string AirType { get; set; }
        public string Class { get; set; }
        public string Flight { get; set; }
        public bool Extend { get; set; }
        public float LinkId { get; set; }
        public int LinkGroup { get; set; }
        public string LinkText { get; set; }
        public decimal GstTax { get; set; }
        public string CurrencyCode { get; set; }
        public string DaysOfWeek { get; set; }
        public string ItemDesc { get; set; }
        public int CityId { get; set; }
        public int OfficeId { get; set; }
        public int DepartmentId { get; set; }
        public int UTCOffset { get; set; }
        public bool PriceBuild { get; set; }
        public string ItineraryId { get; set; }
        public string Address { get; set; }
        public bool UsePackageCommission { get; set; }
        public string LayoutDesc { get; set; }
        public string CityName { get; set; }
    }

    /// <summary>
    /// Represents a day node in the package layout hierarchy
    /// </summary>
    public class LayoutDay
    {
        public string Type { get; set; } = "day";
        public string Name { get; set; }
        public int Day { get; set; }
        public string CityName { get; set; }
        public List<LayoutNode> Children { get; set; } = new List<LayoutNode>();
    }

    /// <summary>
    /// Represents a node in the package layout hierarchy
    /// </summary>
    public class LayoutNode
    {
        public int Id { get; set; }
        public string Type { get; set; } = "item";
        public string Name { get; set; }
        public int SupplierId { get; set; }
        public int LinkGroup { get; set; }
        public float LinkId { get; set; }
        public bool IsUpgradeOption { get; set; }
        public List<LayoutNode> Children { get; set; } = new List<LayoutNode>();
    }

    /// <summary>
    /// Represents price information for a package
    /// </summary>
    public class PackagePrice
    {
        public int Id { get; set; }
        public int PackageId { get; set; }
        public DateTime StartDate { get; set; }
        public DateTime EndDate { get; set; }
        public string Description { get; set; }
        public decimal AdultPrice { get; set; }
        public decimal ChildPrice { get; set; }
        public decimal SingleSupp { get; set; }
    }

    /// <summary>
    /// Represents changes to be made to a package layout
    /// </summary>
    public class LayoutChanges
    {
        public int PackageId { get; set; }
        public List<LayoutItem> NewItems { get; set; } = new List<LayoutItem>();
        public List<LayoutItem> ModifiedItems { get; set; } = new List<LayoutItem>();
        public List<int> DeletedItems { get; set; } = new List<int>();
    }
}