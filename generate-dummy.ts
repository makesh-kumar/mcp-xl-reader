import ExcelJS from "exceljs";

async function createDummyExcel() {
    const workbook = new ExcelJS.Workbook();

    // Sheet 1: Employee Data
    const employeeSheet = workbook.addWorksheet("Employees");
    employeeSheet.columns = [
        { header: "ID", key: "id", width: 10 },
        { header: "Name", key: "name", width: 20 },
        { header: "Department", key: "dept", width: 15 },
        { header: "Salary", key: "salary", width: 15 },
        { header: "Hire Date", key: "hireDate", width: 15 },
    ];

    employeeSheet.addRow({ id: 101, name: "Alice Smith", dept: "Engineering", salary: 120000, hireDate: new Date("2021-03-15") });
    employeeSheet.addRow({ id: 102, name: "Bob Johnson", dept: "Sales", salary: 85000, hireDate: new Date("2020-11-01") });
    employeeSheet.addRow({ id: 103, name: "Charlie Brown", dept: "Marketing", salary: 90000, hireDate: new Date("2022-07-22") });
    employeeSheet.addRow({ id: 104, name: "Diana Prince", dept: "Engineering", salary: 135000, hireDate: new Date("2019-05-10") });
    employeeSheet.addRow({ id: 105, name: "Evan Wright", dept: "HR", salary: 75000, hireDate: new Date("2023-01-15") });

    // Add some styling to headers
    employeeSheet.getRow(1).font = { bold: true };
    employeeSheet.getRow(1).alignment = { horizontal: "center" };

    // Sheet 2: Inventory Let's add formulas
    const inventorySheet = workbook.addWorksheet("Inventory");
    inventorySheet.columns = [
        { header: "SKU", key: "sku", width: 15 },
        { header: "Item Name", key: "name", width: 25 },
        { header: "Qty", key: "qty", width: 10 },
        { header: "Unit Price", key: "price", width: 15 },
        { header: "Total Value", key: "total", width: 15 },
    ];

    inventorySheet.addRow({ sku: "TECH-001", name: "Laptop", qty: 45, price: 1200 });
    inventorySheet.addRow({ sku: "TECH-002", name: "Monitor", qty: 120, price: 300 });
    inventorySheet.addRow({ sku: "TECH-003", name: "Keyboard", qty: 250, price: 80 });
    inventorySheet.addRow({ sku: "OFFC-001", name: "Desk Chair", qty: 30, price: 250 });
    inventorySheet.addRow({ sku: "OFFC-002", name: "Standing Desk", qty: 15, price: 500 });

    // Add formulas for Total Value
    for (let i = 2; i <= 6; i++) {
        const row = inventorySheet.getRow(i);
        row.getCell("total").value = { formula: `C${i}*D${i}`, result: Number(row.getCell("qty").value) * Number(row.getCell("price").value) };
    }

    inventorySheet.getRow(1).font = { bold: true };

    // Sheet 3: Empty Sheet with a few random cells
    const scratchSheet = workbook.addWorksheet("Scratchpad");
    scratchSheet.getCell("B2").value = "Hello World";
    scratchSheet.getCell("D5").value = 42;
    scratchSheet.getCell("E5").value = { formula: "D5*2", result: 84 };

    const filePath = "dummy_data.xlsx";
    await workbook.xlsx.writeFile(filePath);
    console.log(`Created dummy file at: ${filePath}`);
}

createDummyExcel().catch(console.error);
