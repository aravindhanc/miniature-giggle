/**
 * Mock API Server for Odyssey Admin Application
 * This server provides stub data for frontend development
 */

const express = require('express');
const cors = require('cors');
const app = express();
const PORT = process.env.PORT || 3000;

// Enable CORS for frontend requests
app.use(cors({
    origin: 'http://localhost:5500',
    methods: ['GET', 'POST', 'PUT', 'DELETE', 'OPTIONS'],
    allowedHeaders: ['Content-Type', 'Authorization']
}));

// Parse JSON request bodies
app.use(express.json());

// Stub data for testing
const mockData = {
    packages: [
        { id: 1001, description: 'European Adventure 2025', status: 'Active', createdBy: 'Admin', createdOn: '2025-01-15', days: 14, webApi: 'EUR2025', sageCode: 'E25', paxDays: 42, hasDynamicPricing: true },
        { id: 1002, description: 'Australia Outback Tour', status: 'Active', createdBy: 'Admin', createdOn: '2025-02-10', days: 10, webApi: 'AUS2025', sageCode: 'A25', paxDays: 30, hasDynamicPricing: false },
        { id: 1003, description: 'Japan Cherry Blossom', status: 'Draft', createdBy: 'John', createdOn: '2025-03-01', days: 7, webApi: 'JPN2025', sageCode: 'J25', paxDays: 21, hasDynamicPricing: true },
    ],
    departures: {
        1001: [
            { id: 101, startDate: '2025-06-15', endDate: '2025-06-15', dayOfWeek: 'Sunday', daysOfWeek: 'Sunday' },
            { id: 102, startDate: '2025-07-01', endDate: '2025-07-15', dayOfWeek: 'Tuesday', daysOfWeek: 'Tue, Wed' },
        ],
        1002: [
            { id: 201, startDate: '2025-08-10', endDate: '2025-08-10', dayOfWeek: 'Saturday', daysOfWeek: 'Saturday' },
        ],
        1003: [
            { id: 301, startDate: '2025-04-01', endDate: '2025-04-07', dayOfWeek: 'Tuesday', daysOfWeek: 'Tue, Wed, Thu' },
        ],
    },
    layouts: {
        1001: [
            {
                type: 'day',
                name: 'Day 1 - Arrival',
                children: [
                    { id: 1, type: 'item', name: 'Airport Transfer', linkGroup: 1, supplierId: 100 },
                    { id: 2, type: 'item', name: 'Hotel Check-in', linkGroup: 1, supplierId: 101 },
                    { id: 3, type: 'item', name: 'Welcome Dinner', isUpgradeOption: false, supplierId: 102 }
                ]
            },
            {
                type: 'day',
                name: 'Day 2 - City Tour',
                children: [
                    { id: 4, type: 'item', name: 'Guided City Tour', linkId: 2, supplierId: 103 },
                    { id: 5, type: 'item', name: 'Museum Visit', linkId: 2.001, supplierId: 104 },
                    { id: 6, type: 'item', name: 'Lunch at Local Restaurant', supplierId: 105 },
                    { id: 7, type: 'item', name: 'Premium Dinner Option', isUpgradeOption: true, supplierId: 106 }
                ]
            }
        ],
        1002: [
            {
                type: 'day',
                name: 'Day 1 - Sydney Arrival',
                children: [
                    { id: 8, type: 'item', name: 'Airport Pickup', linkGroup: 2, supplierId: 200 },
                    { id: 9, type: 'item', name: 'Hotel Check-in', linkGroup: 2, supplierId: 201 }
                ]
            }
        ],
        1003: [
            {
                type: 'day',
                name: 'Day 1 - Tokyo',
                children: [
                    { id: 10, type: 'item', name: 'Airport Transfer', linkGroup: 3, supplierId: 0 },
                    { id: 11, type: 'item', name: 'Hotel Check-in', linkGroup: 3, supplierId: 0 }
                ]
            }
        ]
    },
    prices: {
        1001: [
            { description: 'Standard Package', adultPrice: 2499.99, childPrice: 1999.99, singleSupp: 399.99 },
            { description: 'Premium Package', adultPrice: 3499.99, childPrice: 2799.99, singleSupp: 599.99 }
        ],
        1002: [
            { description: 'Standard Package', adultPrice: 3299.99, childPrice: 2599.99, singleSupp: 499.99 }
        ],
        1003: [
            { description: 'Cherry Blossom Special', adultPrice: 2899.99, childPrice: 2299.99, singleSupp: 599.99 }
        ]
    },
    layoutItems: {
        1: { id: 1, name: 'Airport Transfer', dayId: 1, supplierId: 100, linkGroup: 1, description: 'Private airport transfer' },
        2: { id: 2, name: 'Hotel Check-in', dayId: 1, supplierId: 101, linkGroup: 1, description: '4-star hotel accommodation' },
        // Add more layout items as needed
    }
};

// API Routes

// Get all packages
app.get('/api/packages', (req, res) => {
    res.json(mockData.packages);
});

// Check if a package exists
app.get('/api/packages/:id/exists', (req, res) => {
    const id = parseInt(req.params.id);
    const exists = mockData.packages.some(pkg => pkg.id === id);
    res.json(exists);
});

// Get package departures
app.get('/api/packages/:id/departures', (req, res) => {
    const id = parseInt(req.params.id);
    const departures = mockData.departures[id] || [];
    res.json(departures);
});

// Get package layout
app.get('/api/packages/:id/layout', (req, res) => {
    const id = parseInt(req.params.id);
    // We're ignoring departureDay and departureId for simplicity in the mock
    // In a real implementation, you'd filter based on those parameters
    const layout = mockData.layouts[id] || [];
    res.json(layout);
});

// Get package prices
app.get('/api/packages/:id/prices', (req, res) => {
    const id = parseInt(req.params.id);
    const prices = mockData.prices[id] || [];
    res.json(prices);
});

// Get layout item details
app.get('/api/packages/layoutItem/:id', (req, res) => {
    const id = parseInt(req.params.id);
    const item = mockData.layoutItems[id];
    if (item) {
        res.json(item);
    } else {
        res.status(404).json({ error: 'Layout item not found' });
    }
});

// Save package layout
app.post('/api/packages/:id/layout', (req, res) => {
    const id = parseInt(req.params.id);
    // In a real implementation, you would update the data
    // Here we're just acknowledging the request
    console.log(`Saving layout for package ${id}`, req.body);
    res.json({ success: true, message: 'Layout saved successfully' });
});

// Search packages
app.get('/api/packages/search', (req, res) => {
    const { type, query } = req.query;
    let results = [];

    if (type === 'id') {
        results = mockData.packages.filter(pkg => pkg.id.toString().includes(query));
    } else if (type === 'description') {
        results = mockData.packages.filter(pkg =>
            pkg.description.toLowerCase().includes(query.toLowerCase())
        );
    }

    res.json(results);
});

// Start the server
app.listen(PORT, () => {
    console.log(`Mock API server running on port ${PORT}`);
});