/**
 * package-management.js - Frontend JavaScript for Package Management
 * This script handles the client-side functionality for the package management interface
 */

// Global state variables
let currentPackageId = null;
let isEditing = false;
let selectedLayoutItems = [];
const API_BASE_URL = 'http://localhost:5000'; // Updated to point to ASP.NET Core API running on port 5000

// DOM ready
$(document).ready(function () {
    // Initialize the UI
    initializeUI();

    // Load initial data
    loadPackages();

    // Set up event listeners
    setupEventListeners();
});

/**
 * Initializes UI components
 */
function initializeUI() {
    // Initialize any third-party components or UI elements
    // For example, initialize tree views, data tables, etc.

    // Disable buttons initially until a package is selected
    $("#pricingMaintenanceBtn").prop("disabled", true);
    $("#saveLayoutBtn").prop("disabled", true);
    $("#discardLayoutBtn").prop("disabled", true);
}

/**
 * Sets up event listeners for UI elements
 */
function setupEventListeners() {
    // Package table row click
    $("#packageTable").on("click", "tbody tr", function () {
        const packageId = $(this).data("id");
        selectPackage(packageId);
    });

    // Departure day radio buttons
    $("input[name='departureDay']").change(function () {
        if (currentPackageId) {
            loadPackageLayout(currentPackageId);
        }
    });

    // Departure dates select
    $("#departureDates").change(function () {
        if (currentPackageId) {
            loadPackageLayout(currentPackageId);
        }
    });

    // Pricing maintenance button
    $("#pricingMaintenanceBtn").click(function () {
        if (currentPackageId) {
            openDynamicPricingMaintenance(currentPackageId);
        }
    });

    // Save layout button
    $("#saveLayoutBtn").click(function () {
        savePackageLayout();
    });

    // Discard layout button
    $("#discardLayoutBtn").click(function () {
        discardPackageLayoutChanges();
    });

    // Context menu for package layout
    setupContextMenu();

    // Layout tree view item click
    $("#packageLayout").on("click", ".tree-item", function (e) {
        e.stopPropagation();
        $(this).toggleClass("selected");
        updateSelectedLayoutItems();
    });

    // Double click on layout item for edit
    $("#packageLayout").on("dblclick", ".tree-item", function (e) {
        e.stopPropagation();
        const itemId = $(this).data("id");
        openModifyLayoutItem(itemId);
    });

    // Find menu item click
    $("#findMenuItem").click(function () {
        openFindPackageModal();
    });

    // Search button in find modal
    $("#searchBtn").click(function () {
        searchPackages();
    });

    // Enter key in search text field
    $("#searchText").keypress(function (e) {
        if (e.which === 13) {
            searchPackages();
        }
    });

    // Click on search result row
    $("#searchResultsBody").on("click", "tr", function () {
        $(this).siblings().removeClass("table-primary");
        $(this).addClass("table-primary");
        $("#selectPackageBtn").prop("disabled", false);
    });

    // Select button in find modal
    $("#selectPackageBtn").click(function () {
        const selectedPackageId = $("#searchResultsBody tr.table-primary").data("id");
        if (selectedPackageId) {
            $("#findPackageModal").modal("hide");
            selectPackage(selectedPackageId);
        }
    });

    // Open menu item click
    $("#openMenuItem").click(function () {
        openOpenPackageModal();
    });

    // Open Package button in the Open Package modal
    $("#openPackageBtn").click(function () {
        openPackageById();
    });

    // Enter key in package ID field
    $("#packageId").keypress(function (e) {
        if (e.which === 13) {
            openPackageById();
        }
    });
}

/**
 * Sets up the context menu for package layout items
 */
function setupContextMenu() {
    // Show context menu on right click
    $("#packageLayout").on("contextmenu", function (e) {
        e.preventDefault();

        const contextMenu = $(".context-menu");
        contextMenu.css({
            display: "block",
            left: e.pageX,
            top: e.pageY
        });

        // Hide menu when clicking elsewhere
        $(document).one("click", function () {
            contextMenu.hide();
        });
    });

    // Context menu item click
    $(".context-menu-item").click(function () {
        const action = $(this).data("action");

        switch (action) {
            case "add":
                openAddLayoutItem();
                break;
            case "delete":
                deleteSelectedLayoutItems();
                break;
            case "modify":
                if (selectedLayoutItems.length === 1) {
                    openModifyLayoutItem(selectedLayoutItems[0]);
                } else {
                    alert("Please select a single layout item to modify.");
                }
                break;
            case "save":
                savePackageLayout();
                break;
            case "discard":
                discardPackageLayoutChanges();
                break;
            case "import":
                openImportLayoutItems();
                break;
        }

        $(".context-menu").hide();
    });
}

/**
 * Updates the array of selected layout items
 */
function updateSelectedLayoutItems() {
    selectedLayoutItems = [];
    $(".tree-item.selected").each(function () {
        selectedLayoutItems.push($(this).data("id"));
    });
}

/**
 * Loads the list of packages from the API
 */
function loadPackages() {
    // Show loading indicator
    $("#packageTable tbody").html("<tr><td colspan='10' class='text-center'>Loading...</td></tr>");

    // API call to get packages
    $.ajax({
        url: `${API_BASE_URL}/api/packages`,
        method: "GET",
        success: function (data) {
            renderPackageTable(data);
        },
        error: function (xhr, status, error) {
            $("#packageTable tbody").html("<tr><td colspan='10' class='text-center text-danger'>Error loading packages</td></tr>");
            console.error("Error loading packages:", error);
        }
    });
}

/**
 * Renders the package table with the provided data
 * @param {Array} packages - The list of packages to display
 */
function renderPackageTable(packages) {
    if (!packages || packages.length === 0) {
        $("#packageTable tbody").html("<tr><td colspan='10' class='text-center'>No packages found</td></tr>");
        return;
    }

    const tableBody = $("#packageTable tbody");
    tableBody.empty();

    packages.forEach(pkg => {
        // Add dynamic pricing indicator
        const hasDynamicPricing = pkg.hasDynamicPricing ?
            '<span class="badge bg-success">Yes</span>' :
            '<span class="badge bg-secondary">No</span>';

        // Create row
        const row = `
            <tr data-id="${pkg.id}">
                <td>${pkg.id}</td>
                <td>${pkg.description}</td>
                <td>${pkg.status}</td>
                <td>${pkg.createdBy}</td>
                <td>${new Date(pkg.createdOn).toLocaleDateString()}</td>
                <td>${pkg.days}</td>
                <td>${pkg.webApi || ''}</td>
                <td>${pkg.sageCode || ''}</td>
                <td>${pkg.paxDays || ''}</td>
                <td>${hasDynamicPricing}</td>
            </tr>
        `;

        tableBody.append(row);
    });
}

/**
 * Selects a package and loads its details
 * @param {number} packageId - The ID of the package to select
 */
function selectPackage(packageId) {
    // Check if already editing
    if (isEditing) {
        if (!confirm("You have unsaved changes. Are you sure you want to switch packages?")) {
            return;
        }
    }

    // Clear previous selection
    $("#packageTable tbody tr").removeClass("table-primary");

    // Highlight selected row
    $(`#packageTable tbody tr[data-id="${packageId}"]`).addClass("table-primary");

    currentPackageId = packageId;
    isEditing = false;

    // Enable the pricing maintenance button
    $("#pricingMaintenanceBtn").prop("disabled", false);

    // Reset buttons
    $("#saveLayoutBtn").prop("disabled", true);
    $("#discardLayoutBtn").prop("disabled", true);

    // Load package details
    loadPackageDepartures(packageId);
    loadPackageLayout(packageId);
    loadPackagePrices(packageId);
}

/**
 * Loads departure dates for the selected package
 * @param {number} packageId - The ID of the package
 */
function loadPackageDepartures(packageId) {
    // Clear current options except "Show All Items"
    const select = $("#departureDates");
    select.find("option:not(:first)").remove();

    // API call to get departure dates
    $.ajax({
        url: `${API_BASE_URL}/api/packages/${packageId}/departures`,
        method: "GET",
        success: function (data) {
            // Add options to select
            data.forEach(dep => {
                let dateText;
                if (dep.startDate === dep.endDate) {
                    dateText = `${dep.startDate} (${dep.dayOfWeek})`;
                } else {
                    dateText = `${dep.startDate} - ${dep.endDate} (${dep.daysOfWeek})`;
                }

                select.append(`<option value="${dep.id}">${dateText}</option>`);
            });

            // Select first option
            select.prop("selectedIndex", 0);
        },
        error: function (xhr, status, error) {
            console.error("Error loading departures:", error);
        }
    });
}

/**
 * Loads package layout
 * @param {number} packageId - The ID of the package
 */
function loadPackageLayout(packageId) {
    const departureDay = $("input[name='departureDay']:checked").val();
    const departureId = $("#departureDates").val();

    // Clear layout
    $("#packageLayout").empty();

    // API call to get package layout
    $.ajax({
        url: `${API_BASE_URL}/api/packages/${packageId}/layout`,
        method: "GET",
        data: {
            departureDay: departureDay,
            departureId: departureId
        },
        success: function (data) {
            renderPackageLayout(data);
        },
        error: function (xhr, status, error) {
            console.error("Error loading package layout:", error);
        }
    });
}

/**
 * Renders the package layout tree view
 * @param {Object} layoutData - The layout data structure
 */
function renderPackageLayout(layoutData) {
    const layoutContainer = $("#packageLayout");

    // Function to recursively build the tree
    function buildTreeNode(node, level) {
        const padding = level * 20;
        const isDay = node.type === 'day';
        const className = isDay ? 'tree-day' : 'tree-item';
        const icon = isDay ? 'folder' : 'file';
        const dataId = node.id ? `data-id="${node.id}"` : '';
        const groupInfo = node.linkGroup ? `(G${node.linkGroup})` : '';
        const linkInfo = node.linkId ? `(L${Math.floor(node.linkId)})` : '';
        const departmentInfo = node.linkId && node.linkId % 1 !== 0 ? `(D${Math.floor(node.linkId * 1000) % 1000})` : '';

        // Apply color formatting
        let colorClass = '';
        if (node.linkGroup && node.supplierId === 0) {
            colorClass = 'text-magenta';
        }
        if (node.isUpgradeOption) {
            colorClass = 'text-primary';
        }

        const html = `
            <div class="tree-node ${className} ${colorClass}" style="padding-left: ${padding}px" ${dataId}>
                <i class="bi bi-${icon}"></i>
                ${node.name || ''} ${groupInfo} ${linkInfo} ${departmentInfo}
            </div>
        `;

        layoutContainer.append(html);

        // Process children
        if (node.children && node.children.length > 0) {
            node.children.forEach(child => {
                buildTreeNode(child, level + 1);
            });
        }
    }

    // Build the tree starting with each day
    layoutData.forEach(day => {
        buildTreeNode(day, 0);
    });
}

/**
 * Loads package prices
 * @param {number} packageId - The ID of the package
 */
function loadPackagePrices(packageId) {
    // Clear current prices
    $("#packagePrices").empty();

    // API call to get package prices
    $.ajax({
        url: `${API_BASE_URL}/api/packages/${packageId}/prices`,
        method: "GET",
        success: function (data) {
            renderPackagePrices(data);
        },
        error: function (xhr, status, error) {
            console.error("Error loading package prices:", error);
        }
    });
}

/**
 * Renders the package prices
 * @param {Array} prices - The package price data
 */
function renderPackagePrices(prices) {
    const priceContainer = $("#packagePrices");

    if (!prices || prices.length === 0) {
        priceContainer.html("<p>No price information available</p>");
        return;
    }

    // Build tree view for prices
    prices.forEach(price => {
        const html = `
            <div class="price-item">
                <div class="price-header">${price.description}</div>
                <div class="price-body">
                    <div>Adult: ${formatCurrency(price.adultPrice)}</div>
                    <div>Child: ${formatCurrency(price.childPrice)}</div>
                    <div>Single: ${formatCurrency(price.singleSupp)}</div>
                </div>
            </div>
        `;

        priceContainer.append(html);
    });
}

/**
 * Formats a number as currency
 * @param {number} amount - The amount to format
 * @returns {string} - Formatted currency string
 */
function formatCurrency(amount) {
    return amount ? new Intl.NumberFormat('en-US', {
        style: 'currency',
        currency: 'USD'
    }).format(amount) : '$0.00';
}

/**
 * Opens the dynamic pricing maintenance page
 * @param {number} packageId - The ID of the package
 */
function openDynamicPricingMaintenance(packageId) {
    // Navigate to the dynamic pricing page
    window.location.href = `/dynamic-pricing.html?packageId=${packageId}`;
}

/**
 * Opens the add layout item modal
 */
function openAddLayoutItem() {
    if (!currentPackageId) return;

    // Enable editing mode
    isEditing = true;

    // Enable save/discard buttons
    $("#saveLayoutBtn").prop("disabled", false);
    $("#discardLayoutBtn").prop("disabled", false);

    // Reset modal form
    // Here you would populate any dropdown lists or other data needed for the form

    // Show modal
    $("#addLayoutModalLabel").text("Add Layout Item");
    $("#addLayoutModal").modal("show");
}

/**
 * Opens the modify layout item modal
 * @param {number} itemId - The ID of the layout item to modify
 */
function openModifyLayoutItem(itemId) {
    if (!currentPackageId) return;

    // Enable editing mode
    isEditing = true;

    // Enable save/discard buttons
    $("#saveLayoutBtn").prop("disabled", false);
    $("#discardLayoutBtn").prop("disabled", false);

    // Load item data
    $.ajax({
        url: `${API_BASE_URL}/api/packages/layoutItem/${itemId}`,
        method: "GET",
        success: function (data) {
            // Populate form with item data
            // Here you would fill in the form fields with the item's data

            // Show modal
            $("#addLayoutModalLabel").text("Modify Layout Item");
            $("#addLayoutModal").modal("show");
        },
        error: function (xhr, status, error) {
            console.error("Error loading layout item:", error);
        }
    });
}

/**
 * Deletes selected layout items
 */
function deleteSelectedLayoutItems() {
    if (!currentPackageId || selectedLayoutItems.length === 0) return;

    if (!confirm("Are you sure you want to delete the selected layout items?")) {
        return;
    }

    // Enable editing mode
    isEditing = true;

    // Enable save/discard buttons
    $("#saveLayoutBtn").prop("disabled", false);
    $("#discardLayoutBtn").prop("disabled", false);

    // Mark items for deletion (they'll be removed on save)
    selectedLayoutItems.forEach(itemId => {
        $(`.tree-item[data-id="${itemId}"]`).addClass("deleted");
    });
}

/**
 * Opens the import layout items dialog
 */
function openImportLayoutItems() {
    if (!currentPackageId) return;

    // This would be implemented as needed
    alert("Import layout items functionality not implemented yet");
}

/**
 * Saves package layout changes
 */
function savePackageLayout() {
    if (!currentPackageId || !isEditing) return;

    // Gather all changes (new, modified, deleted items)
    const changes = {
        packageId: currentPackageId,
        newItems: [], // Would be populated from modal form
        modifiedItems: [], // Would be populated from modal form
        deletedItems: selectedLayoutItems.filter(itemId =>
            $(`.tree-item[data-id="${itemId}"]`).hasClass("deleted")
        )
    };

    // API call to save changes
    $.ajax({
        url: `${API_BASE_URL}/api/packages/${currentPackageId}/layout`,
        method: "POST",
        contentType: "application/json",
        data: JSON.stringify(changes),
        success: function () {
            // Reset editing state
            isEditing = false;

            // Disable buttons
            $("#saveLayoutBtn").prop("disabled", true);
            $("#discardLayoutBtn").prop("disabled", true);

            // Reload package layout
            loadPackageLayout(currentPackageId);

            alert("Package layout saved successfully");
        },
        error: function (xhr, status, error) {
            console.error("Error saving package layout:", error);
            alert("Error saving package layout");
        }
    });
}

/**
 * Discards package layout changes
 */
function discardPackageLayoutChanges() {
    if (!currentPackageId || !isEditing) return;

    // Reset editing state
    isEditing = false;

    // Disable buttons
    $("#saveLayoutBtn").prop("disabled", true);
    $("#discardLayoutBtn").prop("disabled", true);

    // Reload package layout
    loadPackageLayout(currentPackageId);
}

/**
 * Opens the find package modal
 */
function openFindPackageModal() {
    // Reset the form
    $("#searchType").val("description");
    $("#searchText").val("");
    $("#searchResults").hide();
    $("#searchResultsBody").empty();
    $("#selectPackageBtn").prop("disabled", true);

    // Show the modal
    $("#findPackageModal").modal("show");

    // Focus on the search text field
    setTimeout(() => {
        $("#searchText").focus();
    }, 500);
}

/**
 * Searches for packages based on the selected criteria
 */
function searchPackages() {
    const searchType = $("#searchType").val();
    const searchText = $("#searchText").val().trim();

    if (!searchText) {
        alert("Please enter a search term");
        return;
    }

    // Show loading indicator
    $("#searchResultsBody").html("<tr><td colspan='4' class='text-center'>Searching...</td></tr>");
    $("#searchResults").show();

    // Build search query parameters
    const searchParams = {
        type: searchType,
        query: searchText
    };

    // API call to search packages
    $.ajax({
        url: `${API_BASE_URL}/api/packages/search`,
        method: "GET",
        data: searchParams,
        success: function (data) {
            renderSearchResults(data);
        },
        error: function (xhr, status, error) {
            $("#searchResultsBody").html("<tr><td colspan='4' class='text-center text-danger'>Error searching packages</td></tr>");
            console.error("Error searching packages:", error);
        }
    });
}

/**
 * Renders the search results in the modal
 * @param {Array} packages - The list of packages matching the search criteria
 */
function renderSearchResults(packages) {
    const resultsBody = $("#searchResultsBody");
    resultsBody.empty();

    if (!packages || packages.length === 0) {
        resultsBody.html("<tr><td colspan='4' class='text-center'>No packages found matching your search criteria</td></tr>");
        return;
    }

    packages.forEach(pkg => {
        const row = `
            <tr data-id="${pkg.id}">
                <td>${pkg.id}</td>
                <td>${pkg.description}</td>
                <td>${pkg.status}</td>
                <td>${pkg.createdBy}</td>
            </tr>
        `;

        resultsBody.append(row);
    });

    // Disable select button until a row is clicked
    $("#selectPackageBtn").prop("disabled", true);
}

/**
 * Opens the Open Package modal
 */
function openOpenPackageModal() {
    // Reset the input field
    $("#packageId").val("");

    // Show the modal
    $("#openPackageModal").modal("show");

    // Focus on the package ID field
    setTimeout(() => {
        $("#packageId").focus();
    }, 500);
}

/**
 * Opens a package by ID entered in the Open Package modal
 */
function openPackageById() {
    const packageId = $("#packageId").val().trim();

    if (!packageId) {
        alert("Please enter a Package ID");
        return;
    }

    // Check if we're already editing
    if (isEditing) {
        if (!confirm("You have unsaved changes. Are you sure you want to open a different package?")) {
            return;
        }
    }

    // Close the modal
    $("#openPackageModal").modal("hide");

    // Show loading indicator
    $("#packageLayout").html("<div class='text-center'><div class='spinner-border' role='status'></div><div>Loading package...</div></div>");

    // Attempt to load the package
    $.ajax({
        url: `${API_BASE_URL}/api/packages/${packageId}/exists`,
        method: "GET",
        success: function (exists) {
            if (exists) {
                selectPackage(packageId);
            } else {
                alert(`Package with ID ${packageId} not found.`);
                $("#packageLayout").empty();
            }
        },
        error: function (xhr, status, error) {
            console.error("Error checking package existence:", error);
            alert("Error loading package. Please try again.");
            $("#packageLayout").empty();
        }
    });
}