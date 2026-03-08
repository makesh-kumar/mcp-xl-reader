import ExcelJS from "exceljs";

async function createRelationalDummyExcel() {
    const workbook = new ExcelJS.Workbook();

    // --- Sheet 1: Regions ---
    const regionsSheet = workbook.addWorksheet("Regions");
    regionsSheet.columns = [
        { header: "RegionID", key: "id", width: 10 },
        { header: "RegionName", key: "name", width: 20 },
    ];
    const regions = [
        { id: "NA", name: "North America" },
        { id: "EU", name: "Europe" },
        { id: "AP", name: "Asia Pacific" },
        { id: "LA", name: "Latin America" },
    ];
    regions.forEach(r => regionsSheet.addRow(r));

    // --- Sheet 2: Customers ---
    const customersSheet = workbook.addWorksheet("Customers");
    customersSheet.columns = [
        { header: "CustomerID", key: "id", width: 15 },
        { header: "CompanyName", key: "name", width: 25 },
        { header: "ContactEmail", key: "email", width: 25 },
        { header: "RegionID", key: "regionId", width: 15 }, // FK to Regions
    ];
    const customers = [
        { id: "CUST-001", name: "Acme Corp", email: "contact@acme.com", regionId: "NA" },
        { id: "CUST-002", name: "Globex Inc", email: "info@globex.eu", regionId: "EU" },
        { id: "CUST-003", name: "Soylent Corp", email: "sales@soylent.test", regionId: "NA" },
        { id: "CUST-004", name: "Initech", email: "admin@initech.net", regionId: "AP" },
        { id: "CUST-005", name: "Umbrella Corp", email: "bio@umbrella.org", regionId: "EU" },
        { id: "CUST-006", name: "Weyland-Yutani", email: "build@weyland.com", regionId: "AP" },
        { id: "CUST-007", name: "Stark Industries", email: "tony@stark.com", regionId: "NA" },
    ];
    customers.forEach(c => customersSheet.addRow(c));

    // --- Sheet 3: Employees ---
    const employeesSheet = workbook.addWorksheet("Employees");
    employeesSheet.columns = [
        { header: "EmployeeID", key: "id", width: 15 },
        { header: "FullName", key: "name", width: 20 },
        { header: "Title", key: "title", width: 20 },
        { header: "ManagerID", key: "managerId", width: 15 }, // FK to Employees (Self)
        { header: "HireDate", key: "hiredate", width: 15 },
    ];
    const employees = [
        { id: "E-100", name: "Michael Scott", title: "Regional Manager", managerId: null, hiredate: new Date("2010-03-01") },
        { id: "E-101", name: "Dwight Schrute", title: "Asst. to Regional Manager", managerId: "E-100", hiredate: new Date("2012-05-14") },
        { id: "E-102", name: "Jim Halpert", title: "Sales Rep", managerId: "E-100", hiredate: new Date("2013-09-01") },
        { id: "E-103", name: "Pam Beesly", title: "Office Administrator", managerId: "E-100", hiredate: new Date("2013-08-15") },
        { id: "E-104", name: "Stanley Hudson", title: "Sales Rep", managerId: "E-100", hiredate: new Date("2008-01-22") },
    ];
    employees.forEach(e => employeesSheet.addRow(e));

    // --- Sheet 4: Products ---
    const productsSheet = workbook.addWorksheet("Products");
    productsSheet.columns = [
        { header: "ProductID", key: "id", width: 15 },
        { header: "ProductName", key: "name", width: 25 },
        { header: "Category", key: "category", width: 15 },
        { header: "UnitPrice", key: "price", width: 15 },
    ];
    const products = [
        { id: "P-01", name: "Laptop Pro", category: "Electronics", price: 1500.00 },
        { id: "P-02", name: "Wireless Mouse", category: "Accessories", price: 45.50 },
        { id: "P-03", name: "Mechanical Keyboard", category: "Accessories", price: 120.00 },
        { id: "P-04", name: "27in 4K Monitor", category: "Electronics", price: 450.00 },
        { id: "P-05", name: "USB-C Hub", category: "Accessories", price: 35.00 },
        { id: "P-06", name: "Ergonomic Chair", category: "Furniture", price: 300.00 },
        { id: "P-07", name: "Standing Desk", category: "Furniture", price: 600.00 },
    ];
    products.forEach(p => productsSheet.addRow(p));

    // --- Sheet 5: Orders ---
    const ordersSheet = workbook.addWorksheet("Orders");
    ordersSheet.columns = [
        { header: "OrderID", key: "id", width: 15 },
        { header: "CustomerID", key: "customerId", width: 15 }, // FK to Customers
        { header: "EmployeeID", key: "employeeId", width: 15 }, // FK to Employees
        { header: "OrderDate", key: "orderDate", width: 20 },
        { header: "Status", key: "status", width: 15 },
    ];
    const orders = [
        { id: "ORD-1001", customerId: "CUST-001", employeeId: "E-102", orderDate: new Date("2024-01-10T10:30:00Z"), status: "Shipped" },
        { id: "ORD-1002", customerId: "CUST-002", employeeId: "E-101", orderDate: new Date("2024-01-12T14:15:00Z"), status: "Processing" },
        { id: "ORD-1003", customerId: "CUST-005", employeeId: "E-104", orderDate: new Date("2024-01-15T09:00:00Z"), status: "Delivered" },
        { id: "ORD-1004", customerId: "CUST-007", employeeId: "E-103", orderDate: new Date("2024-01-20T11:45:00Z"), status: "Pending" },
        { id: "ORD-1005", customerId: "CUST-001", employeeId: "E-102", orderDate: new Date("2024-02-01T16:20:00Z"), status: "Processing" },
    ];
    orders.forEach(o => ordersSheet.addRow(o));

    // --- Sheet 6: OrderDetails ---
    const orderDetailsSheet = workbook.addWorksheet("OrderDetails");
    orderDetailsSheet.columns = [
        { header: "OrderID", key: "orderId", width: 15 }, // FK to Orders
        { header: "ProductID", key: "productId", width: 15 }, // FK to Products
        { header: "Quantity", key: "qty", width: 10 },
        { header: "UnitPrice", key: "price", width: 15 },
        { header: "SubTotal", key: "subtotal", width: 15 }, // Formula
    ];

    const orderDetails = [
        { orderId: "ORD-1001", productId: "P-01", qty: 5, price: 1500.00 },
        { orderId: "ORD-1001", productId: "P-02", qty: 10, price: 45.50 },
        { orderId: "ORD-1002", productId: "P-06", qty: 2, price: 300.00 },
        { orderId: "ORD-1003", productId: "P-04", qty: 1, price: 450.00 },
        { orderId: "ORD-1004", productId: "P-07", qty: 5, price: 600.00 },
        { orderId: "ORD-1004", productId: "P-03", qty: 5, price: 120.00 },
        { orderId: "ORD-1005", productId: "P-01", qty: 2, price: 1500.00 },
        { orderId: "ORD-1005", productId: "P-05", qty: 2, price: 35.00 },
    ];

    orderDetails.forEach((od, i) => {
        // Add row data
        orderDetailsSheet.addRow({
            orderId: od.orderId,
            productId: od.productId,
            qty: od.qty,
            price: od.price,
        });
        // Add formula for SubTotal (C * D)
        const rowNum = i + 2; // header is row 1
        orderDetailsSheet.getCell(`E${rowNum}`).value = {
            formula: `C${rowNum}*D${rowNum}`,
            result: od.qty * od.price
        };
    });

    // --- Sheet 7: CustomerFeedback ---
    const feedbackSheet = workbook.addWorksheet("CustomerFeedback");
    feedbackSheet.columns = [
        { header: "FeedbackID", key: "id", width: 15 },
        { header: "CustomerID", key: "customerId", width: 15 }, // FK to Customers
        { header: "Rating (1-5)", key: "rating", width: 15 },
        { header: "Comments", key: "comments", width: 40 },
    ];
    const feedbacks = [
        { id: "FB-01", customerId: "CUST-001", rating: 5, comments: "Excellent service!" },
        { id: "FB-02", customerId: "CUST-005", rating: 4, comments: "Good products, fast delivery." },
        { id: "FB-03", customerId: "CUST-002", rating: 2, comments: "Order delayed by 2 weeks." },
    ];
    feedbacks.forEach(f => feedbackSheet.addRow(f));


    // Format Headers for all sheets
    workbook.worksheets.forEach(ws => {
        const headerRow = ws.getRow(1);
        headerRow.font = { bold: true };
        headerRow.alignment = { horizontal: "center" };
        headerRow.commit();
    });

    const filePath = "relational_dummy_data.xlsx";
    await workbook.xlsx.writeFile(filePath);
    console.log(`Created highly relational dummy file at: ${filePath}`);
}

createRelationalDummyExcel().catch(console.error);
