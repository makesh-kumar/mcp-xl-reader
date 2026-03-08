#!/usr/bin/env node
import { Server } from "@modelcontextprotocol/sdk/server/index.js";
import { StdioServerTransport } from "@modelcontextprotocol/sdk/server/stdio.js";
import { CallToolRequestSchema, ListToolsRequestSchema } from "@modelcontextprotocol/sdk/types.js";
import ExcelJS from "exceljs";
import fs from "fs/promises";
import path from "path";

// Initialize the server
const server = new Server(
    {
        name: "mcp-excel-server",
        version: "1.0.0",
    },
    {
        capabilities: {
            tools: {},
        },
    }
);

// Helper for security and file existence check
async function validateFilePath(filePath: string) {
    const absolutePath = path.resolve(filePath);

    try {
        const stats = await fs.stat(absolutePath);
        if (!stats.isFile()) {
            throw new Error(`Path exists but is not a file: ${absolutePath}`);
        }
    } catch (error: any) {
        if (error.code === 'ENOENT') {
            throw new Error(`File Not Found: ${absolutePath}`);
        } else if (error.code === 'EACCES') {
            throw new Error(`Permission Denied: ${absolutePath}`);
        }
        throw error;
    }

    // Security warning log internally, could restrict paths here if ALLOWED_DIRECTORIES is set
    const allowedDirectories = process.env.ALLOWED_DIRECTORIES ? process.env.ALLOWED_DIRECTORIES.split(',') : [];
    if (allowedDirectories.length > 0) {
        const isAllowed = allowedDirectories.some(dir => absolutePath.startsWith(path.resolve(dir)));
        if (!isAllowed) {
            throw new Error(`Security Violation: Access to ${absolutePath} is not within allowed directories.`);
        }
    }

    return absolutePath;
}

// Helper for security check when creating new files (bypasses existence check)
async function validateNewFilePath(filePath: string) {
    const absolutePath = path.resolve(filePath);

    const allowedDirectories = process.env.ALLOWED_DIRECTORIES ? process.env.ALLOWED_DIRECTORIES.split(',') : [];
    if (allowedDirectories.length > 0) {
        const isAllowed = allowedDirectories.some(dir => absolutePath.startsWith(path.resolve(dir)));
        if (!isAllowed) {
            throw new Error(`Security Violation: Access to ${absolutePath} is not within allowed directories.`);
        }
    }

    return absolutePath;
}

// Helper for security and directory existence check
async function validateDirectoryPath(directoryPath: string) {
    const absolutePath = path.resolve(directoryPath);

    try {
        const stats = await fs.stat(absolutePath);
        if (!stats.isDirectory()) {
            throw new Error(`Path exists but is not a directory: ${absolutePath}`);
        }
    } catch (error: any) {
        if (error.code === 'ENOENT') {
            throw new Error(`Directory Not Found: ${absolutePath}`);
        } else if (error.code === 'EACCES') {
            throw new Error(`Permission Denied: ${absolutePath}`);
        }
        throw error;
    }

    const allowedDirectories = process.env.ALLOWED_DIRECTORIES ? process.env.ALLOWED_DIRECTORIES.split(',') : [];
    if (allowedDirectories.length > 0) {
        const isAllowed = allowedDirectories.some(dir => absolutePath.startsWith(path.resolve(dir)));
        if (!isAllowed) {
            throw new Error(`Security Violation: Access to ${absolutePath} is not within allowed directories.`);
        }
    }

    return absolutePath;
}

// Helper to format cell values properly
function formatCellValue(cell: ExcelJS.Cell): string | number | boolean | null {
    if (cell.value === null || cell.value === undefined) {
        return null;
    }
    switch (cell.type) {
        case ExcelJS.ValueType.Null:
        case ExcelJS.ValueType.Merge:
            return null;
        case ExcelJS.ValueType.Number:
        case ExcelJS.ValueType.String:
        case ExcelJS.ValueType.Boolean:
            return cell.value as number | string | boolean;
        case ExcelJS.ValueType.Date:
            return (cell.value as Date).toISOString();
        case ExcelJS.ValueType.Hyperlink:
            return (cell.value as ExcelJS.CellHyperlinkValue).text || (cell.value as ExcelJS.CellHyperlinkValue).hyperlink;
        case ExcelJS.ValueType.Formula:
            const formulaVal = cell.value as ExcelJS.CellFormulaValue;
            if (formulaVal.result instanceof Date) {
                return formulaVal.result.toISOString();
            }
            if (formulaVal.result && typeof (formulaVal.result as any).error !== "undefined") {
                return String((formulaVal.result as any).error);
            }
            return (formulaVal.result as string | number | boolean | null) ?? null;
        case ExcelJS.ValueType.RichText:
            return (cell.value as ExcelJS.CellRichTextValue).richText.map(rt => rt.text).join("");
        case ExcelJS.ValueType.SharedString:
            return String(cell.value);
        case ExcelJS.ValueType.Error:
            return (cell.value as ExcelJS.CellErrorValue).error?.toString() || "ERROR";
        default:
            return String(cell.value);
    }
}

// Convert an entire row to a JSON primitive representation
function rowToJson(row: ExcelJS.Row): any[] {
    const rowData: any[] = [];
    row.eachCell({ includeEmpty: true }, (cell, colNumber) => {
        // Fill gaps with null
        while (rowData.length < colNumber - 1) {
            rowData.push(null);
        }
        rowData.push(formatCellValue(cell));
    });
    return rowData;
}

server.setRequestHandler(ListToolsRequestSchema, async () => {
    return {
        tools: [
            {
                name: "list_sheets",
                description: "Returns an array of worksheet names available in the workbook.",
                inputSchema: {
                    type: "object",
                    properties: {
                        filePath: { type: "string", description: "Absolute or relative path to the .xlsx file." }
                    },
                    required: ["filePath"]
                }
            },
            {
                name: "find_excel_files",
                description: "Finds all .xlsx files in a given directory. If directoryPath is omitted, it automatically searches the allowed directories or current working directory.",
                inputSchema: {
                    type: "object",
                    properties: {
                        directoryPath: { type: "string", description: "Absolute path to the directory to search (optional)." }
                    }
                }
            },
            {
                name: "read_spreadsheet",
                description: "Returns JSON representation of rows. Streams using worksheet.eachRow for memory efficiency.",
                inputSchema: {
                    type: "object",
                    properties: {
                        filePath: { type: "string" },
                        sheetName: { type: "string" },
                        limit: { type: "number", default: 100 }
                    },
                    required: ["filePath"]
                }
            },
            {
                name: "search_spreadsheet",
                description: "Performs a filtered search based on a columnName and queryValue and returns matching rows.",
                inputSchema: {
                    type: "object",
                    properties: {
                        filePath: { type: "string" },
                        sheetName: { type: "string" },
                        columnName: { type: "string", description: "The letter of the column (e.g., 'A', 'B') or header string if first row acts as header." },
                        queryValue: { type: "string", description: "The value to search for." },
                        limit: { type: "number", default: 100 }
                    },
                    required: ["filePath", "columnName", "queryValue"]
                }
            },
            {
                name: "update_cell",
                description: "Updates the local file and saves changes by setting a new cell value.",
                inputSchema: {
                    type: "object",
                    properties: {
                        filePath: { type: "string" },
                        sheetName: { type: "string" },
                        cellAddress: { type: "string", description: "The alphanumeric cell address, e.g., 'B2'." },
                        newValue: { type: "string", description: "The new value to write into the cell." }
                    },
                    required: ["filePath", "cellAddress", "newValue"]
                }
            },
            {
                name: "add_worksheet_with_data",
                description: "Creates a new worksheet in an existing workbook and populates it with an array of JSON rows. Great for generating summary reports.",
                inputSchema: {
                    type: "object",
                    properties: {
                        filePath: { type: "string" },
                        sheetName: { type: "string", description: "Name of the new sheet to create." },
                        columns: {
                            type: "array",
                            items: {
                                type: "object",
                                properties: {
                                    header: { type: "string" },
                                    key: { type: "string" }
                                }
                            },
                            description: "Array of column definitions, e.g., [{header: 'Name', key: 'name'}]"
                        },
                        rows: {
                            type: "array",
                            items: { type: "object" },
                            description: "Array of JSON objects representing the rows to insert."
                        }
                    },
                    required: ["filePath", "sheetName", "columns", "rows"]
                }
            },
            {
                name: "create_new_workbook",
                description: "Creates a brand new Excel workbook file. If filePath is omitted, it creates the file in the same directory as the reference file.",
                inputSchema: {
                    type: "object",
                    properties: {
                        filePath: { type: "string", description: "Absolute path where the new .xlsx file should be created (optional if referenceFilePath provided)." },
                        referenceFilePath: { type: "string", description: "Path to an existing file to use as directory reference (optional)." },
                        fileName: { type: "string", description: "Name of the new file (e.g., 'report.xlsx'). Required if referenceFilePath is used." },
                        sheetName: { type: "string", description: "Name of the first sheet.", default: "Sheet1" },
                        columns: {
                            type: "array",
                            items: {
                                type: "object",
                                properties: {
                                    header: { type: "string" },
                                    key: { type: "string" }
                                }
                            },
                            description: "Array of column definitions, e.g., [{header: 'Name', key: 'name'}]"
                        },
                        rows: {
                            type: "array",
                            items: { type: "object" },
                            description: "Array of JSON objects representing the rows to insert."
                        }
                    },
                    required: ["columns", "rows"]
                }
            }
        ]
    };
});

server.setRequestHandler(CallToolRequestSchema, async (request) => {
    const { name, arguments: args } = request.params;

    if (!args || typeof args !== 'object') {
        return {
            isError: true,
            content: [{ type: "text", text: "Invalid arguments provided." }]
        };
    }

    if (name !== "find_excel_files" && name !== "create_new_workbook") {
        if (!args.filePath) {
            return {
                isError: true,
                content: [{ type: "text", text: "Missing required filePath parameter." }]
            };
        }
    } else if (name === "create_new_workbook") {
        // Path validation handled within the case statement
    }

    let absolutePath: string = "";

    try {
        if (name === "create_new_workbook") {
            // Path validation handled within the case statement
            if (args.filePath) {
                absolutePath = await validateNewFilePath((args as any).filePath);
            }
        } else if (name !== "find_excel_files") {
            absolutePath = await validateFilePath((args as any).filePath);
        }
    } catch (error: any) {
        return {
            isError: true,
            content: [{ type: "text", text: error.message }]
        };
    }

    try {
        const workbook = new ExcelJS.Workbook();

        switch (name) {
            case "find_excel_files": {
                let directoriesToSearch: string[] = [];
                if (args && (args as any).directoryPath) {
                    directoriesToSearch.push(await validateDirectoryPath((args as any).directoryPath));
                } else {
                    const allowedDirectories = process.env.ALLOWED_DIRECTORIES ? process.env.ALLOWED_DIRECTORIES.split(',') : [];
                    if (allowedDirectories.length > 0) {
                        for (const dir of allowedDirectories) {
                            try {
                                directoriesToSearch.push(await validateDirectoryPath(dir.trim()));
                            } catch (e) {
                                // ignore invalid ones
                            }
                        }
                    } else {
                        // fallback to current working directory
                        directoriesToSearch.push(process.cwd());
                    }
                }

                if (directoriesToSearch.length === 0) {
                    return {
                        isError: true,
                        content: [{ type: "text", text: "No valid directories to search." }]
                    };
                }

                const allExcelFiles: string[] = [];
                for (const dir of directoriesToSearch) {
                    try {
                        const files = await fs.readdir(dir, { recursive: true, withFileTypes: true });
                        const excelFiles = files
                            .filter(dirent => dirent.isFile() && dirent.name.toLowerCase().endsWith('.xlsx'))
                            .map(dirent => {
                                const d = dirent as any;
                                const parentPath = d.parentPath || d.path || dir;
                                return path.resolve(parentPath, dirent.name);
                            });
                        allExcelFiles.push(...excelFiles);
                    } catch (e) {
                        // Skip if one directory fails
                    }
                }

                return {
                    content: [{ type: "text", text: JSON.stringify(allExcelFiles, null, 2) }]
                };
            }

            case "list_sheets": {
                await workbook.xlsx.readFile(absolutePath);
                const sheets = workbook.worksheets.map(ws => ws.name);
                return {
                    content: [{ type: "text", text: JSON.stringify(sheets, null, 2) }]
                };
            }

            case "read_spreadsheet": {
                const { sheetName, limit = 100 } = args as any;
                await workbook.xlsx.readFile(absolutePath);

                let ws: ExcelJS.Worksheet;
                if (sheetName) {
                    const fetchedWs = workbook.getWorksheet(sheetName);
                    if (!fetchedWs) throw new Error(`Worksheet ${sheetName} not found.`);
                    ws = fetchedWs;
                } else {
                    ws = workbook.worksheets[0];
                    if (!ws) throw new Error("No worksheets found in the workbook.");
                }

                const rows: any[] = [];
                let count = 0;

                ws.eachRow((row, rowNumber) => {
                    if (count < limit) {
                        rows.push({ rowNumber, data: rowToJson(row) });
                        count++;
                    }
                });

                return {
                    content: [{ type: "text", text: JSON.stringify(rows, null, 2) }]
                };
            }

            case "search_spreadsheet": {
                const { sheetName, columnName, queryValue, limit = 100 } = args as any;
                await workbook.xlsx.readFile(absolutePath);

                let ws: ExcelJS.Worksheet;
                if (sheetName) {
                    const fetchedWs = workbook.getWorksheet(sheetName);
                    if (!fetchedWs) throw new Error(`Worksheet ${sheetName} not found.`);
                    ws = fetchedWs;
                } else {
                    ws = workbook.worksheets[0];
                    if (!ws) throw new Error("No worksheets found in the workbook.");
                }

                const matches: any[] = [];
                let count = 0;
                let isAlphaCol = /^[A-Z]+$/i.test(columnName);

                ws.eachRow((row, rowNumber) => {
                    if (count >= limit) return;

                    let matchesQuery = false;
                    if (isAlphaCol) {
                        const cell = row.getCell(columnName);
                        const val = formatCellValue(cell);
                        if (String(val).toLowerCase().includes(String(queryValue).toLowerCase())) {
                            matchesQuery = true;
                        }
                    } else {
                        // Assume it's a header string mismatch - check all cells
                        // For simplicity and to be robust, if columnName is not a letter, 
                        // maybe we map the first row. 
                        // In large files first row headers might be easier to resolve once.
                        // But let's just search the whole row if it's not alphabetic or we don't know the index.
                        // If they provided a header name, we should find its index from row 1.
                        let colIndex = -1;
                        const headerRow = ws.getRow(1);
                        headerRow.eachCell({ includeEmpty: true }, (c, idx) => {
                            if (String(formatCellValue(c)).toLowerCase() === String(columnName).toLowerCase()) {
                                colIndex = idx;
                            }
                        });

                        if (colIndex !== -1) {
                            const cell = row.getCell(colIndex);
                            const val = formatCellValue(cell);
                            if (String(val).toLowerCase().includes(String(queryValue).toLowerCase())) {
                                matchesQuery = true;
                            }
                        } else {
                            // Fallback: search anywhere
                            row.eachCell({ includeEmpty: true }, (c) => {
                                if (String(formatCellValue(c)).toLowerCase().includes(String(queryValue).toLowerCase())) {
                                    matchesQuery = true;
                                }
                            });
                        }
                    }

                    if (matchesQuery) {
                        matches.push({ rowNumber, data: rowToJson(row) });
                        count++;
                    }
                });

                return {
                    content: [{ type: "text", text: JSON.stringify(matches, null, 2) }]
                };
            }

            case "update_cell": {
                const { sheetName, cellAddress, newValue } = args as any;
                await workbook.xlsx.readFile(absolutePath);

                let ws: ExcelJS.Worksheet;
                if (sheetName) {
                    const fetchedWs = workbook.getWorksheet(sheetName);
                    if (!fetchedWs) throw new Error(`Worksheet ${sheetName} not found.`);
                    ws = fetchedWs;
                } else {
                    ws = workbook.worksheets[0];
                    if (!ws) throw new Error("No worksheets found in the workbook.");
                }

                const cell = ws.getCell(cellAddress);

                // Ensure new value is applied. If it looks like a number, cast it?
                // Let's just set it as string or number appropriately
                const numVal = Number(newValue);
                if (!isNaN(numVal) && String(newValue).trim() !== "") {
                    cell.value = numVal;
                } else {
                    cell.value = newValue;
                }

                await workbook.xlsx.writeFile(absolutePath);

                return {
                    content: [{ type: "text", text: `Successfully updated cell ${cellAddress} to ${newValue}` }]
                };
            }

            case "add_worksheet_with_data": {
                const { sheetName, columns, rows } = args as any;
                await workbook.xlsx.readFile(absolutePath);

                // Check if sheet exists to avoid crashing
                if (workbook.getWorksheet(sheetName)) {
                    throw new Error(`A worksheet named '${sheetName}' already exists in this file.`);
                }

                const ws = workbook.addWorksheet(sheetName);

                // Set columns
                if (Array.isArray(columns)) {
                    ws.columns = columns.map(col => ({
                        header: col.header,
                        key: col.key,
                        width: 20 // Default reasonable width
                    }));
                }

                // Add data rows
                if (Array.isArray(rows)) {
                    rows.forEach(rowData => {
                        ws.addRow(rowData);
                    });
                }

                // Make the header bold to look professional
                const headerRow = ws.getRow(1);
                headerRow.font = { bold: true };
                headerRow.commit();

                await workbook.xlsx.writeFile(absolutePath);

                return {
                    content: [{ type: "text", text: `Successfully generated new reporting sheet '${sheetName}' with ${rows.length} rows of data and saved it to the file.` }]
                };
            }
            case "create_new_workbook": {
                let finalFilePath = absolutePath;
                const { sheetName = "Sheet1", columns, rows, referenceFilePath, fileName } = args as any;

                // Handle path resolution
                if (!args.filePath) {
                    if (!referenceFilePath || !fileName) {
                        return {
                            isError: true,
                            content: [{ type: "text", text: "Either provide 'filePath' OR both 'referenceFilePath' and 'fileName'." }]
                        };
                    }
                    try {
                        const refPath = await validateFilePath((args as any).referenceFilePath);
                        const refDir = path.dirname(refPath);
                        finalFilePath = path.join(refDir, fileName);
                    } catch (error: any) {
                        return {
                            isError: true,
                            content: [{ type: "text", text: error.message }]
                        };
                    }
                }

                try {
                    const stats = await fs.stat(finalFilePath);
                    if (stats) {
                        throw new Error(`File already exists at '${finalFilePath}'. Use add_worksheet_with_data or update_cell to modify it, or use a different file path.`);
                    }
                } catch (e: any) {
                    if (e.code !== 'ENOENT') {
                        throw e;
                    }
                }

                const newWorkbook = new ExcelJS.Workbook();
                const ws = newWorkbook.addWorksheet(sheetName);

                // Set columns
                if (Array.isArray(columns)) {
                    ws.columns = columns.map(col => ({
                        header: col.header,
                        key: col.key,
                        width: 20
                    }));
                }

                // Add data rows
                if (Array.isArray(rows)) {
                    rows.forEach(rowData => {
                        ws.addRow(rowData);
                    });
                }

                // Make the header bold
                const headerRow = ws.getRow(1);
                headerRow.font = { bold: true };
                headerRow.commit();

                await newWorkbook.xlsx.writeFile(finalFilePath);

                return {
                    content: [{ type: "text", text: `Successfully created new workbook '${finalFilePath}' with sheet '${sheetName}' containing ${rows?.length || 0} rows of data.` }]
                };
            }

            default:
                throw new Error(`Unknown tool: ${name}`);
        }
    } catch (error: any) {
        return {
            isError: true,
            content: [{ type: "text", text: `Error processing Excel file: ${error.message}` }]
        };
    }
});

async function run() {
    const transport = new StdioServerTransport();
    await server.connect(transport);
    console.error("MCP Excel Server running on stdio");
}

run().catch((error) => {
    console.error("Failed to start server", error);
    process.exit(1);
});