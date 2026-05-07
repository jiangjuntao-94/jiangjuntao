#!/usr/bin/env node
import fs from "node:fs/promises";
import path from "node:path";
import { pathToFileURL } from "node:url";
import { createRequire } from "node:module";

const SHEET_CONFIGS = {
  cost: {
    match: /融资成本明细/,
    judgmentCell: "AB1",
    monthStartCol: 12,
    amountCol: "D",
    rateCol: "E",
    startCol: "B",
    endCol: "C",
    requiredIndexes: [0, 1, 2, 3, 4],
    formula(row) {
      return (
        `=$D${row}*$E${row}*MAX(0,` +
        `MIN($C${row},DATE(YEAR($AB$1),COLUMN()-10,1))-` +
        `MAX($B${row},DATE(YEAR($AB$1),COLUMN()-11,1)))/365`
      );
    },
  },
  income: {
    match: /资金收益明细/,
    judgmentCell: "AB1",
    monthStartCol: 15,
    amountCol: "D",
    rateCol: "H",
    startCol: "F",
    endCol: "G",
    requiredIndexes: [0, 3, 5, 6, 7],
    formula(row) {
      return (
        `=$D${row}*$H${row}*MAX(0,` +
        `MIN($G${row},DATE(YEAR($AB$1),COLUMN()-13,1))-` +
        `MAX($F${row},DATE(YEAR($AB$1),COLUMN()-14,1)))/365*10000`
      );
    },
  },
};

function parseArgs(argv) {
  const args = {
    sheets: ["cost", "income"],
    maxRows: 1000,
    dryRun: false,
  };
  for (let i = 2; i < argv.length; i += 1) {
    const arg = argv[i];
    if (arg === "--dry-run") {
      args.dryRun = true;
    } else if (arg.startsWith("--")) {
      const key = arg.slice(2).replace(/-([a-z])/g, (_, c) => c.toUpperCase());
      const value = argv[i + 1];
      if (!value || value.startsWith("--")) {
        throw new Error(`Missing value for ${arg}`);
      }
      args[key] = value;
      i += 1;
    }
  }
  if (!args.input) throw new Error("Missing --input <workbook.xlsx>");
  if (typeof args.sheets === "string") {
    args.sheets = args.sheets.split(",").map((s) => s.trim()).filter(Boolean);
  }
  args.maxRows = Number(args.maxRows || 1000);
  if (!Number.isInteger(args.maxRows) || args.maxRows < 1) {
    throw new Error("--max-rows must be a positive integer");
  }
  return args;
}

async function loadArtifactTool(nodeModulesPath) {
  try {
    return await import("@oai/artifact-tool");
  } catch (directError) {
    if (!nodeModulesPath) {
      throw new Error(
        `Unable to import @oai/artifact-tool directly. Pass --node-modules from load_workspace_dependencies. ${directError.message}`,
      );
    }
    const requireFromDeps = createRequire(path.join(path.resolve(nodeModulesPath), "package.json"));
    const resolved = requireFromDeps.resolve("@oai/artifact-tool");
    return await import(pathToFileURL(resolved).href);
  }
}

function excelSerialToUtcDate(value) {
  const excelEpoch = Date.UTC(1899, 11, 30);
  return new Date(excelEpoch + Number(value) * 24 * 60 * 60 * 1000);
}

function monthFromCellValue(value) {
  if (value instanceof Date) return value.getUTCMonth() + 1;
  if (typeof value === "number") return excelSerialToUtcDate(value).getUTCMonth() + 1;
  if (typeof value === "string" && value.trim()) {
    const parsed = new Date(value);
    if (!Number.isNaN(parsed.getTime())) return parsed.getMonth() + 1;
    const match = value.match(/(\d{1,2})\s*月/);
    if (match) return Number(match[1]);
  }
  throw new Error(`Cannot determine month from judgment date value: ${value}`);
}

function columnName(oneBasedIndex) {
  let n = oneBasedIndex;
  let name = "";
  while (n > 0) {
    const remainder = (n - 1) % 26;
    name = String.fromCharCode(65 + remainder) + name;
    n = Math.floor((n - 1) / 26);
  }
  return name;
}

function hasValue(value) {
  return value !== null && value !== undefined && value !== "";
}

function valuesAddress(maxRows) {
  return `A1:AB${maxRows}`;
}

async function main() {
  const args = parseArgs(process.argv);
  const { FileBlob, SpreadsheetFile } = await loadArtifactTool(args.nodeModules);

  const inputPath = path.resolve(args.input);
  const outputPath = path.resolve(
    args.output || path.join(process.cwd(), "interest_auto_output", `${path.basename(inputPath, ".xlsx")}_interest_auto.xlsx`),
  );

  const input = await FileBlob.load(inputPath);
  const workbook = await SpreadsheetFile.importXlsx(input);
  const results = [];

  const worksheets = workbook.worksheets.items;
  for (const sheetKey of args.sheets) {
    const config = SHEET_CONFIGS[sheetKey];
    if (!config) throw new Error(`Unknown sheet key: ${sheetKey}`);

    const sheet = worksheets.find((ws) => config.match.test(ws.name));
    if (!sheet) {
      results.push({ sheetKey, status: "missing" });
      continue;
    }

    const judgmentValue = sheet.getRange(config.judgmentCell).values[0][0];
    const month = monthFromCellValue(judgmentValue);
    if (month < 1 || month > 12) {
      throw new Error(`${sheet.name}!${config.judgmentCell} resolved to invalid month ${month}`);
    }

    const targetColIndex = config.monthStartCol + month - 1;
    const targetColumn = columnName(targetColIndex);
    const values = sheet.getRange(valuesAddress(args.maxRows)).values;
    const updatedRows = [];

    for (let i = 1; i < values.length; i += 1) {
      const rowNumber = i + 1;
      const row = values[i];
      if (config.requiredIndexes.every((idx) => hasValue(row[idx]))) {
        const formula = config.formula(rowNumber);
        if (!args.dryRun) sheet.getRange(`${targetColumn}${rowNumber}`).formulas = [[formula]];
        updatedRows.push(rowNumber);
      }
    }

    const errors = args.dryRun
      ? { ndjson: "" }
      : await workbook.inspect({
          kind: "match",
          sheetId: sheet.name,
          range: `${targetColumn}1:${targetColumn}${args.maxRows}`,
          searchTerm: "#REF!|#DIV/0!|#VALUE!|#NAME\\?|#N/A",
          options: { useRegex: true, maxResults: 100 },
        });

    results.push({
      sheetKey,
      sheetName: sheet.name,
      judgmentCell: config.judgmentCell,
      judgmentValue,
      month,
      targetColumn,
      updatedRowCount: updatedRows.length,
      updatedRows,
      targetErrors: errors.ndjson,
    });
  }

  if (!args.dryRun) {
    await fs.mkdir(path.dirname(outputPath), { recursive: true });
    const exported = await SpreadsheetFile.exportXlsx(workbook);
    await exported.save(outputPath);
  }

  console.log(JSON.stringify({ inputPath, outputPath: args.dryRun ? null : outputPath, results }, null, 2));
}

main().catch((error) => {
  console.error(error.stack || error.message);
  process.exit(1);
});
