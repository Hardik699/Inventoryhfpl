import { useEffect, useMemo, useRef, useState } from "react";
import { Link, useNavigate } from "react-router-dom";
import { ArrowUpFromLine, Check, Download, FileSpreadsheet, LoaderCircle, PackagePlus, Pencil, Plus } from "lucide-react";
import InventoryLayout from "@/components/InventoryLayout";

type Product = {
  productId: string;
  name: string;
  addToWebsiteData?: boolean;
  websiteName?: string;
  odooId?: string;
};

const salesHeaders = ["ID", "Dispatch Date", "Source Document", "Customer", "Warehouse", "Order Type", "Delivery Date", "Salesperson", "Order Lines/Product", "Order Lines/Quantity", "Order Lines/Unit"];
const customerFields = [["Display Name", "Booking Name"], ["Street", "Address"], ["Area", "Area"], ["Zone", "Zone"], ["Contact Type", "Customer Type"], ["Email", "Email"], ["Phone", "Mobile Number"], ["GSTIN", "GST IN"]] as const;
const customerHeaders = customerFields.map(([header]) => header);
const sourceHeaders = ["Dispatch Date", "Source Document", "Customer", "Warehouse", "Order Type", "Delivery Date", "Salesperson", "Order Lines/Quantity"];
const orderHeaders = ["Dispatch Date", "Source Document", "Customer", "Warehouse", "Order Type", "Delivery Date", "Salesperson"];
const exportSalesperson = "HANURAM FOODS PRIVATE LIMITED";
const normalizeHeader = (header: string) => header.trim().toLowerCase().replace(/[^a-z0-9]/g, "");
const normalizeProductName = (name: string) => name.toLocaleLowerCase().replace(/\bgrams?\b|\bgms?\b/g, "g").replace(/[^a-z0-9]/g, "");
const isTotalDiscount = (name: string) => normalizeProductName(name) === "totaldiscount";
const warehouseNames: Record<string, string> = {
  [normalizeProductName("GIDC-MAKARPURA")]: "Vimal Fire",
  [normalizeProductName("Kachiya Patel Wadi")]: "Kachiya Patel Wadi",
  [normalizeProductName("HanuRam Foods - Chakli Circle")]: "Chakli Circle",
  [normalizeProductName("HanuRam Foods Pvt. Ltd")]: "Makarpura",
};
const headerAliases: Record<string, string[]> = {
  "Dispatch Date": ["Dispatch Date", "Manual Dispatch Date", "Booking Date"],
  "Source Document": ["Source Document", "Booking Number"],
  Customer: ["Customer", "Booking Name", "Customer Name"],
  Warehouse: ["Warehouse", "Address"],
  "Order Type": ["Order Type", "Delivery Type"],
  Salesperson: ["Salesperson", "Created By"],
  "Order Lines/Product": ["Order Lines/Product", "Product Name", "Product"],
  "Order Lines/Quantity": ["Order Lines/Quantity", "Quantity", "Qnty", "Qty"],
  "Order Lines/Unit": ["Order Lines/Unit", "Unit"],
};

type ProductGroup = { name: string; quantityIndex: number };

function findHeaderIndex(headers: string[], target: string): number {
  for (const alias of headerAliases[target] ?? [target]) {
    const index = headers.findIndex((header) => normalizeHeader(header) === normalizeHeader(alias));
    if (index >= 0) return index;
  }
  return -1;
}

function excelDate(value: string): Date | string {
  const match = /^(\d{1,2})[/-](\d{1,2})[/-](\d{4})$/.exec(value.trim());
  if (!match) return value;
  return new Date(Date.UTC(Number(match[3]), Number(match[2]) - 1, Number(match[1])));
}

function excelNumber(value: string): number | string {
  const trimmed = value.trim();
  if (!trimmed) return "";
  const number = Number(trimmed);
  return Number.isFinite(number) ? number : value;
}

type WorkbookData = {
  fileName: string;
  headers: string[];
  rows: string[][];
  rowNumbers: number[];
  productGroups: ProductGroup[];
  chargeGroups: ProductGroup[];
};

const panelClass = "rounded-2xl border border-[#6A7D97]/30 bg-white p-5 shadow-sm sm:p-6";
const inputClass = "h-10 rounded-lg border border-[#6A7D97]/30 bg-white px-3 text-[13px] text-[#020B1F] outline-none focus:border-[#2563EB]";

function cellText(value: unknown): string {
  if (value === null || value === undefined) return "";
  if (value instanceof Date) return `${String(value.getDate()).padStart(2, "0")}/${String(value.getMonth() + 1).padStart(2, "0")}/${value.getFullYear()}`;
  if (typeof value === "object") {
    const cellValue = value as { text?: unknown; richText?: unknown; result?: unknown };
    if (typeof cellValue.text === "string") return cellValue.text;
    if (Array.isArray(cellValue.richText)) return cellValue.richText.map((part) => typeof part === "object" && part !== null && "text" in part ? String((part as { text?: unknown }).text ?? "") : "").join("");
    if ("result" in cellValue) return cellText(cellValue.result);
  }
  return String(value);
}

function isDateValue(value: string) {
  return /^(?:\d{1,2}[/-]\d{1,2}[/-]\d{2,4}|\d{4}-\d{1,2}-\d{1,2})$/.test(value.trim());
}

function findProductColumn(headers: string[], rows: string[][], products: Product[]): number | null {
  const namedColumn = headers.findIndex((header) => /product|item|sku|article|商品/i.test(header));
  if (namedColumn >= 0) {
    const values = rows.map((row) => row[namedColumn]?.trim() ?? "").filter(Boolean);
    if (!values.length || values.filter(isDateValue).length / values.length < 0.6) return namedColumn;
  }

  const knownValues = new Set(products.flatMap((product) => [product.name, product.websiteName, product.odooId].map((value) => value?.trim().toLocaleLowerCase() ?? "")).filter(Boolean));
  if (!knownValues.size) return null;
  let bestColumn = -1;
  let bestMatches = 0;
  rows[0]?.forEach((_, columnIndex) => {
    const values = rows.map((row) => row[columnIndex]?.trim() ?? "").filter(Boolean);
    const matches = values.filter((value) => knownValues.has(value.toLocaleLowerCase())).length;
    if (matches > bestMatches) {
      bestMatches = matches;
      bestColumn = columnIndex;
    }
  });
  return bestColumn >= 0 ? bestColumn : null;
}

export default function ExcelConverter() {
  const navigate = useNavigate();
  const fileInput = useRef<HTMLInputElement>(null);
  const [products, setProducts] = useState<Product[]>([]);
  const [workbook, setWorkbook] = useState<WorkbookData | null>(null);
  const [productColumn, setProductColumn] = useState<number | null>(null);
  const [productMappings, setProductMappings] = useState<Record<string, string>>({});
  const [loadingProducts, setLoadingProducts] = useState(true);
  const [readingFile, setReadingFile] = useState(false);
  const [error, setError] = useState("");
  const [unmatchedProducts, setUnmatchedProducts] = useState<string[]>([]);

  useEffect(() => {
    let active = true;
    fetch("/api/inventory/products", { credentials: "same-origin" })
      .then(async (response) => {
        if (response.status === 401) {
          navigate("/", { replace: true });
          return [] as Product[];
        }
        if (!response.ok) throw new Error("Couldn't load products.");
        return await response.json() as Product[];
      })
      .then((items) => { if (active) setProducts(items); })
      .catch((loadError) => { if (active) setError(loadError instanceof Error ? loadError.message : "Couldn't load products."); })
      .finally(() => { if (active) setLoadingProducts(false); });
    return () => { active = false; };
  }, [navigate]);

  const productNames = useMemo(() => {
    if (!workbook) return [];
    const groupedNames = [...workbook.productGroups, ...workbook.chargeGroups]
      .filter((group) => workbook.rows.some((row) => isTotalDiscount(group.name) ? Number(row[group.quantityIndex]) !== 0 : Number(row[group.quantityIndex]) > 0))
      .map((group) => group.name);
    const explicitNames = productColumn === null ? [] : workbook.rows.map((row) => row[productColumn]?.trim() ?? "").filter(Boolean);
    return [...new Set([...groupedNames, ...explicitNames])].sort((a, b) => a.localeCompare(b));
  }, [workbook, productColumn]);

  const mappedCount = productNames.filter((name) => {
    const product = products.find((item) => item.productId === productMappings[name]);
    return product?.addToWebsiteData === true && Boolean(product.websiteName?.trim() && product.odooId?.trim());
  }).length;

  async function readFile(file?: File) {
    if (!file) return;
    setError("");
    setUnmatchedProducts([]);
    setWorkbook(null);
    setProductMappings({});
    if (file.size > 10 * 1024 * 1024) {
      setError("Excel file must be 10 MB or smaller.");
      return;
    }
    setReadingFile(true);
    try {
      const { default: ExcelJS } = await import("exceljs");
      const excel = new ExcelJS.Workbook();
      await excel.xlsx.load(await file.arrayBuffer());
      const sheet = excel.worksheets[0];
      if (!sheet || sheet.rowCount < 2) throw new Error("The first sheet must include a header row and at least one data row.");
      if (sheet.rowCount > 20001) throw new Error("This file exceeds the 20,000 row limit.");
      let headerRowNumber = 0;
      let headers: string[] = [];
      let bestHeaderScore = 0;
      const columnCount = sheet.columnCount;
      for (let rowNumber = 1; rowNumber <= sheet.rowCount; rowNumber += 1) {
        const headerRow = sheet.getRow(rowNumber);
        const candidate = Array.from({ length: columnCount }, (_, index) => cellText(headerRow.getCell(index + 1).value).trim() || `Column ${index + 1}`);
        const score = sourceHeaders.filter((header) => findHeaderIndex(candidate, header) >= 0).length;
        if (score > bestHeaderScore) {
          bestHeaderScore = score;
          headerRowNumber = rowNumber;
          headers = candidate;
        }
      }
      if (bestHeaderScore < 4) {
        const missingHeaders = sourceHeaders.filter((header) => findHeaderIndex(headers, header) < 0);
        const detectedHeaders = headers.filter((header) => !/^Column \\d+$/.test(header));
        throw new Error(`Couldn’t identify the sales header row. Missing columns: ${missingHeaders.join(", ")}. Detected: ${detectedHeaders.join(", ") || "no column names"}.`);
      }
      const explicitProductColumn = findHeaderIndex(headers, "Order Lines/Product");
      const productHeaderRow = headerRowNumber > 1 ? sheet.getRow(headerRowNumber - 1) : null;
      const productGroups = explicitProductColumn >= 0 ? [] : headers.flatMap((header, columnIndex) => {
        if (!["qnty", "qty", "quantity"].includes(normalizeHeader(header))) return [];
        const name = productHeaderRow ? cellText(productHeaderRow.getCell(columnIndex + 1).value).trim() : "";
        return name ? [{ name, quantityIndex: columnIndex }] : [];
      });
      const chargeGroups = headers.flatMap((header, columnIndex) => {
        const normalizedHeader = normalizeHeader(header);
        const name = normalizedHeader.startsWith("shippingcharge") ? "Shipping Charge"
          : normalizedHeader.startsWith("conveniencecharge") || normalizedHeader.startsWith("convincharge") ? "Convenience Charges"
            : normalizedHeader.startsWith("totaldiscount") ? "Total Discount"
              : normalizedHeader.startsWith("extracharge") ? "Extra Charge"
                : normalizedHeader.startsWith("packagingcharge") ? "Packaging Charge" : "";
        return name && !productGroups.some((group) => normalizeProductName(group.name) === normalizeProductName(name)) ? [{ name, quantityIndex: columnIndex }] : [];
      });
      const rows: string[][] = [];
      const rowNumbers: number[] = [];
      sheet.eachRow((row, rowNumber) => {
        if (rowNumber <= headerRowNumber) return;
        rows.push(Array.from({ length: columnCount }, (_, index) => cellText(row.getCell(index + 1).value)));
        rowNumbers.push(rowNumber);
      });
      if (rows.length === 0) throw new Error("No data rows found below the sales header row.");
      const productColumn = productGroups.length ? null : explicitProductColumn >= 0 ? explicitProductColumn : findProductColumn(headers, rows, products);
      if (explicitProductColumn < 0 && !productGroups.length && headers.some((header) => ["qnty", "qty", "quantity"].includes(normalizeHeader(header)))) {
        throw new Error("Found quantity columns, but no product names in the row above them. Make sure each product group has a name above its Qnty column.");
      }
      setProductColumn(productColumn);
      setWorkbook({ fileName: file.name, headers, rows, rowNumbers, productGroups, chargeGroups });
    } catch (readError) {
      setError(readError instanceof Error ? readError.message : "Couldn't read this Excel file.");
    } finally {
      setReadingFile(false);
      if (fileInput.current) fileInput.current.value = "";
    }
  }

  function applySuggestedProducts(names: string[]) {
    setProductMappings((current) => {
      const next = { ...current };
      for (const name of names) {
        const normalizedName = normalizeProductName(name);
        const matches = products.filter((item) => item.addToWebsiteData === true && item.odooId?.trim() && [item.websiteName, item.odooId, item.name].some((value) => value && normalizeProductName(value) === normalizedName));
        if (matches.length === 1) next[name] = matches[0].productId;
      }
      return next;
    });
  }

  useEffect(() => {
    if (products.length && productNames.length) applySuggestedProducts(productNames);
  }, [products, productNames]);

  async function downloadSalesData() {
    if (!workbook) return;
    setError("");
    setUnmatchedProducts([]);
    if (productColumn === null && workbook.productGroups.length === 0 && workbook.chargeGroups.length === 0) {
      setError("Choose the product column before exporting.");
      return;
    }
    const headerIndexes = new Map(sourceHeaders.map((header) => [normalizeHeader(header), findHeaderIndex(workbook.headers, header)]));
    const missingHeaders = sourceHeaders.filter((header) => headerIndexes.get(normalizeHeader(header)) === -1);
    if (missingHeaders.length) {
      setError(`Required columns are missing from the master workbook: ${missingHeaders.join(", ")}.`);
      return;
    }

    const orderIndexes = new Map(orderHeaders.map((header) => [header, headerIndexes.get(normalizeHeader(header))!]));
    const bookingDateIndex = workbook.headers.findIndex((header) => normalizeHeader(header) === normalizeHeader("Booking Date"));
    const productIndex = headerIndexes.get(normalizeHeader("Order Lines/Product")) ?? findHeaderIndex(workbook.headers, "Order Lines/Product");
    const quantityIndex = headerIndexes.get(normalizeHeader("Order Lines/Quantity"))!;
    const orderValues = new Map(orderHeaders.map((header) => [header, ""]));
    const exportRows: (string | number | Date)[][] = [];
    const missingProducts: string[] = [];
    let activeSourceDocument = "";
    let orderHasExportedLine = false;
    let nextOrderId = 1;

    workbook.rows.forEach((row, index) => {
      const sourceDocument = row[orderIndexes.get("Source Document")!]?.trim() ?? "";
      if (sourceDocument && sourceDocument !== activeSourceDocument) {
        activeSourceDocument = sourceDocument;
        orderHasExportedLine = false;
        for (const header of orderHeaders) orderValues.set(header, "");
      }
      for (const header of orderHeaders) {
        const value = header === "Dispatch Date"
          ? row[orderIndexes.get(header)!]?.trim() || row[bookingDateIndex]?.trim() || ""
          : row[orderIndexes.get(header)!]?.trim() ?? "";
        if (value) orderValues.set(header, value);
      }
      const productLines = [
        ...(workbook.productGroups.length
          ? workbook.productGroups.map((group) => ({ name: group.name, quantity: excelNumber(row[group.quantityIndex] ?? "") })).filter((line) => typeof line.quantity === "number" && (isTotalDiscount(line.name) ? line.quantity !== 0 : line.quantity > 0))
          : productColumn === null ? [] : [{ name: row[productColumn]?.trim() ?? "", quantity: excelNumber(row[quantityIndex] ?? "") }].filter((line) => line.name && line.quantity !== "")),
        ...workbook.chargeGroups.map((group) => ({ name: group.name, quantity: excelNumber(row[group.quantityIndex] ?? "") })).filter((line) => typeof line.quantity === "number" && (isTotalDiscount(line.name) ? line.quantity !== 0 : line.quantity > 0)),
      ];
      for (const line of productLines) {
        const selected = products.find((product) => product.productId === productMappings[line.name]);
        if (!selected?.addToWebsiteData || !selected.websiteName?.trim() || !selected.odooId?.trim()) {
          missingProducts.push(`Excel row ${workbook.rowNumbers[index]}: ${line.name}`);
          continue;
        }
        const sourceWarehouse = orderValues.get("Warehouse")!;
        const orderType = orderValues.get("Order Type")!;
        const warehouse = /pickup/i.test(orderType)
          ? warehouseNames[normalizeProductName(sourceWarehouse)] ?? sourceWarehouse
          : /delivery/i.test(orderType) ? "Kachiya Patel Wadi" : "";
        const exportedQuantity = isTotalDiscount(line.name) && typeof line.quantity === "number" ? -Math.abs(line.quantity) : line.quantity;
        exportRows.push([
          orderHasExportedLine ? "" : nextOrderId,
          orderHasExportedLine ? "" : excelDate(orderValues.get("Dispatch Date")!),
          orderHasExportedLine ? "" : orderValues.get("Source Document")!,
          orderHasExportedLine ? "" : orderValues.get("Customer")!,
          orderHasExportedLine ? "" : warehouse,
          orderHasExportedLine ? "" : orderValues.get("Order Type")!,
          orderHasExportedLine ? "" : excelDate(orderValues.get("Delivery Date")!),
          orderHasExportedLine ? "" : exportSalesperson,
          selected.odooId.trim(),
          exportedQuantity,
          "Units",
        ]);
        if (!orderHasExportedLine) nextOrderId += 1;
        orderHasExportedLine = true;
      }
    });

    if (missingProducts.length) {
      setUnmatchedProducts(missingProducts);
      setError(`Export stopped: ${missingProducts.length} product line${missingProducts.length === 1 ? "" : "s"} need a Website name and Odoo ID match. Review the item names below.`);
      return;
    }
    if (!exportRows.length) {
      setError("No product lines were found to export.");
      return;
    }

    try {
      const { default: ExcelJS } = await import("exceljs");
      const output = new ExcelJS.Workbook();
      const sheet = output.addWorksheet("Sales Data");
      sheet.addRow(salesHeaders);
      exportRows.forEach((row) => sheet.addRow(row));
      sheet.getRow(1).font = { bold: true };
      sheet.columns = [{ width: 8 }, { width: 16 }, { width: 22 }, { width: 32 }, { width: 28 }, { width: 20 }, { width: 16 }, { width: 34 }, { width: 22 }, { width: 20 }, { width: 18 }];
      for (const header of ["Dispatch Date", "Delivery Date"]) {
        const columnIndex = salesHeaders.indexOf(header) + 1;
        sheet.getColumn(columnIndex).numFmt = "dd/mm/yyyy";
      }
      const buffer = await output.xlsx.writeBuffer();
      const blob = new Blob([buffer], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
      const url = URL.createObjectURL(blob);
      const anchor = document.createElement("a");
      anchor.href = url;
      anchor.download = "Sales Data.xlsx";
      anchor.click();
      window.setTimeout(() => URL.revokeObjectURL(url), 1000);
    } catch (exportError) {
      setError(exportError instanceof Error ? exportError.message : "Couldn't export sales data.");
    }
  }

  async function downloadCustomerData() {
    if (!workbook) return;
    setError("");
    setUnmatchedProducts([]);
    const sourceIndexes = customerFields.map(([, source]) => workbook.headers.findIndex((header) => normalizeHeader(header) === normalizeHeader(source)));
    const missingFields: string[] = customerFields.filter(([, source], index) => source !== "Mobile Number" && sourceIndexes[index] < 0).map(([, source]) => source);
    const alternatePhoneIndex = workbook.headers.findIndex((header) => normalizeHeader(header) === normalizeHeader("Alternate Number"));
    const phoneIndex = sourceIndexes[6];
    if (phoneIndex < 0 && alternatePhoneIndex < 0) missingFields.push("Mobile Number or Alternate Number");
    if (missingFields.length) {
      setError(`Customer export is missing columns: ${missingFields.join(", ")}.`);
      return;
    }

    const customerRows = new Map<string, string[]>();
    for (const row of workbook.rows) {
      const name = row[sourceIndexes[0]]?.trim() ?? "";
      const key = normalizeProductName(name);
      if (!key) continue;
      const values = customerFields.map(([, source], index) => source === "Mobile Number"
        ? row[phoneIndex]?.trim() || row[alternatePhoneIndex]?.trim() || ""
        : row[sourceIndexes[index]]?.trim() ?? "");
      const existing = customerRows.get(key);
      if (!existing) customerRows.set(key, values);
      else values.forEach((value, index) => { if (!existing[index] && value) existing[index] = value; });
    }
    if (!customerRows.size) {
      setError("No customer names were found in the Booking Name column.");
      return;
    }

    try {
      const { default: ExcelJS } = await import("exceljs");
      const output = new ExcelJS.Workbook();
      const sheet = output.addWorksheet("Customer Data");
      sheet.addRow(customerHeaders);
      customerRows.forEach((row) => sheet.addRow(row));
      sheet.getRow(1).font = { bold: true };
      sheet.columns = [{ width: 36 }, { width: 48 }, { width: 20 }, { width: 18 }, { width: 18 }, { width: 32 }, { width: 20 }, { width: 22 }];
      const buffer = await output.xlsx.writeBuffer();
      const blob = new Blob([buffer], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
      const url = URL.createObjectURL(blob);
      const anchor = document.createElement("a");
      anchor.href = url;
      anchor.download = "Customer Data.xlsx";
      anchor.click();
      window.setTimeout(() => URL.revokeObjectURL(url), 1000);
    } catch (exportError) {
      setError(exportError instanceof Error ? exportError.message : "Couldn't export customer data.");
    }
  }

  return (
    <InventoryLayout>
      <section className="space-y-6 p-4 sm:p-6 lg:p-8">
        <div className="flex flex-wrap items-end justify-between gap-4">
          <div>
            <p className="text-[10px] font-semibold uppercase tracking-[0.2em] text-[#2563EB]">Transactions</p>
            <h2 className="mt-2 text-[28px] font-semibold tracking-[-0.04em] sm:text-[34px]">Website Order Converter</h2>
            <p className="mt-2 text-[13px] text-[#6A7D97]">Upload an order workbook and match product names to your saved product codes.</p>
          </div>
          <Link to="/dashboard/products/new" className="inline-flex h-10 items-center gap-2 rounded-lg bg-[#2563EB] px-4 text-[13px] font-medium text-white hover:bg-[#1d4ed8]"><Plus size={16} /> Add product</Link>
        </div>

        {error && <div role="alert" className="rounded-xl border border-[#e58b7e]/40 bg-[#e58b7e]/10 px-4 py-3 text-[13px] text-[#b4493a]"><p>{error}</p>{unmatchedProducts.length > 0 && <ul className="mt-2 max-h-48 list-inside list-disc space-y-1 overflow-y-auto">{unmatchedProducts.map((item) => <li key={item}>{item}</li>)}</ul>}</div>}

        <div className={panelClass}>
          <div className="flex flex-wrap items-center justify-between gap-4">
            <div>
              <h3 className="text-[16px] font-semibold">1. Upload your Excel file</h3>
              <p className="mt-1 text-[12px] text-[#6A7D97]">The workbook is read in your browser. Product names are detected from the column or repeated product groups.</p>
            </div>
            <input ref={fileInput} type="file" className="sr-only" accept=".xlsx,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" onChange={(event) => void readFile(event.target.files?.[0])} />
            <button type="button" disabled={readingFile || loadingProducts} onClick={() => fileInput.current?.click()} className="inline-flex h-10 items-center gap-2 rounded-lg bg-[#2563EB] px-4 text-[13px] font-medium text-white hover:bg-[#1d4ed8] disabled:cursor-not-allowed disabled:opacity-50">
              {readingFile || loadingProducts ? <LoaderCircle size={16} className="animate-spin" /> : <ArrowUpFromLine size={16} />}
              {readingFile ? "Reading workbook…" : loadingProducts ? "Loading products…" : workbook ? "Choose another file" : "Upload Excel"}
            </button>
          </div>
          {workbook && <div className="mt-4 flex flex-wrap items-center gap-3 rounded-xl bg-[#F1F5F9] p-3 text-[13px]">
            <FileSpreadsheet size={18} className="text-[#2563EB]" />
            <span className="max-w-full break-all font-medium">{workbook.fileName}</span>
            <span className="text-[#6A7D97]">{workbook.rows.length.toLocaleString()} rows</span>
            {workbook.productGroups.length ? <span className="ml-auto text-[12px] font-medium">Detected {workbook.productGroups.length} product groups</span> : <label className="ml-auto flex items-center gap-2 text-[12px] font-medium">
              Product name column
              <select value={productColumn ?? ""} onChange={(event) => { setProductColumn(event.target.value === "" ? null : Number(event.target.value)); setProductMappings({}); }} className={inputClass}>
                <option value="">Choose a column</option>
                {workbook.headers.map((header, index) => <option key={`${header}-${index}`} value={index}>{header}</option>)}
              </select>
            </label>}
          </div>}
        </div>

        {workbook && productColumn === null && workbook.productGroups.length === 0 && <p className="rounded-xl border border-[#F5C15D]/40 bg-[#F5C15D]/10 px-4 py-3 text-[13px] text-[#8a6418]">Choose the column that contains product names to continue. We couldn’t safely identify it from this workbook.</p>}

        {workbook && (productColumn !== null || workbook.productGroups.length > 0) && <>
          <div className={panelClass}>
            <div className="flex flex-wrap items-start justify-between gap-4">
              <div>
                <h3 className="text-[16px] font-semibold">2. Match products to codes</h3>
                <p className="mt-1 text-[12px] text-[#6A7D97]">Match each detected product name to its Website Name and Odoo ID. The Odoo ID will be exported.</p>
              </div>
              <Link to="/dashboard/products" className="inline-flex h-10 items-center gap-2 rounded-lg border border-[#6A7D97]/30 px-3 text-[12px] font-medium hover:bg-[#F1F5F9]"><Pencil size={14} /> Manage products</Link>
            </div>
            <div className="mt-4 overflow-x-auto rounded-xl border border-[#6A7D97]/25">
              <table className="w-full min-w-[600px] text-left text-[13px]">
                <thead className="bg-[#F1F5F9] text-[11px] uppercase tracking-wide text-[#6A7D97]"><tr><th className="px-4 py-3 font-semibold">Uploaded product name</th><th className="px-4 py-3 font-semibold">Saved product</th><th className="px-4 py-3 font-semibold">Odoo ID</th><th className="px-4 py-3 text-right font-semibold">Action</th></tr></thead>
                <tbody>{productNames.map((name) => {
                  const selected = products.find((product) => product.productId === productMappings[name]);
                  return <tr key={name} className="border-t border-[#6A7D97]/20">
                    <td className="max-w-[260px] truncate px-4 py-3 font-medium" title={name}>{name}</td>
                    <td className="px-4 py-3">
                      <select value={productMappings[name] ?? ""} onChange={(event) => setProductMappings((current) => ({ ...current, [name]: event.target.value }))} className={`${inputClass} w-full max-w-[300px]`}>
                        <option value="">Select a product</option>
                        {products.filter((product) => product.addToWebsiteData === true).map((product) => <option key={product.productId} value={product.productId}>{product.websiteName || product.name}{product.odooId ? ` · ${product.odooId}` : " · no Odoo ID"}</option>)}
                      </select>
                    </td>
                    <td className="px-4 py-3 tabular-nums">{selected?.odooId || <span className="text-[#b4493a]">No Odoo ID assigned</span>}</td>
                    <td className="px-4 py-3 text-right">{selected ? <Link to={`/dashboard/products/${encodeURIComponent(selected.productId)}/edit`} className="inline-flex h-9 items-center gap-1.5 rounded-lg px-2 text-[12px] font-medium text-[#2563EB] hover:bg-[#2563EB]/10"><Pencil size={13} /> Edit</Link> : <Link to="/dashboard/products/new" className="inline-flex h-9 items-center gap-1.5 rounded-lg px-2 text-[12px] font-medium text-[#2563EB] hover:bg-[#2563EB]/10"><PackagePlus size={14} /> Add</Link>}</td>
                  </tr>;
                })}</tbody>
              </table>
            </div>
            <p className="mt-3 inline-flex items-center gap-2 text-[12px] text-[#6A7D97]"><Check size={15} className="text-[#2563EB]" /> {mappedCount} of {productNames.length} product names are matched with an Odoo ID.</p>
          </div>

          <div className={panelClass}>
            <div>
              <h3 className="text-[16px] font-semibold">3. Download converted data</h3>
              <p className="mt-1 text-[12px] text-[#6A7D97]">Download sales rows or the customer list using your supplied formats.</p>
            </div>
            <div className="mt-4 grid gap-3 sm:grid-cols-2">
              <button type="button" onClick={() => void downloadSalesData()} disabled={!workbook} className="flex min-h-16 items-center justify-between rounded-xl border border-[#6A7D97]/25 px-4 text-left hover:border-[#2563EB]/50 disabled:cursor-not-allowed disabled:opacity-50"><span><span className="block text-[13px] font-semibold">Sales data</span><span className="mt-1 block text-[11px] text-[#6A7D97]">Export one row per product line</span></span><Download size={17} /></button><button type="button" onClick={() => void downloadCustomerData()} disabled={!workbook} className="flex min-h-16 items-center justify-between rounded-xl border border-[#6A7D97]/25 px-4 text-left hover:border-[#2563EB]/50 disabled:cursor-not-allowed disabled:opacity-50"><span><span className="block text-[13px] font-semibold">Customer data</span><span className="mt-1 block text-[11px] text-[#6A7D97]">One row per unique Booking Name</span></span><Download size={17} /></button>
            </div>
          </div>
        </>}
      </section>
    </InventoryLayout>
  );
}
