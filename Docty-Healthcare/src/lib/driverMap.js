// Driver maps define where exactly to inject backend payload values into the immutable base templates.

export const doctyDriverMap = {
    // Global Drivers
    branches: 'A.I Revenue Streams - P1!H7',

    // Dynamic Arrays
    services: {
        sheet: 'A.I Revenue Streams - P1',
        startRow: 10,
        maxRows: 195, // Up to row 204
        columns: {
            name: 'F',
            baseUnits: 'H',
            price: 'J'
        }
    },

    expenses: {
        sheet: 'A.IIOPEX',
        startRow: 11,
        maxRows: 190, // Up to row 200
        columns: {
            name: 'E',
            monthlyCost: 'I'
        }
    }
};

export const unitEconDriverMap = {
    roles: {
        sheet: 'Unit Economics',
        startRow: 6,
        maxRows: 15,
        columns: {
            name: 'B',
            minSalary: 'C',
            maxSalary: 'D',
            avgSalary: 'E', // Note: Avg is usually calculated, but we can inject if user specifies
            stdHours: 'F',
            output: 'G'
        }
    },
    marketing: {
        sheet: 'Marketing Costs',
        startRow: 7,
        maxRows: 10,
        columns: {
            channel: 'C',
            spend: 'D',
            leads: 'E'
        }
    }
};
