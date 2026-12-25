/** Extract every populated source cell and candidate master/recipe record. No database writes. */
import { createHash } from "node:crypto";
import { existsSync, mkdirSync, readFileSync, writeFileSync } from "node:fs";
import path from "node:path";
import ExcelJS from "exceljs";

const source = path.resolve(process.argv[2] ?? "Billing(2).xlsx");
const out = path.resolve(process.argv[3] ?? "migration-output");
mkdirSync(out, { recursive: true });
const rulesFile = path.join(out, "extraction-rules.json");
if (!existsSync(rulesFile)) throw new Error(`Missing local extraction rules: ${rulesFile}`);
const rules = JSON.parse(readFileSync(rulesFile, "utf8")) as Record<string, Record<string, string> | string>;
for (const key of ["stockAliases", "approvedRecipeMaterials", "productAliases", "ingredientAliases", "aliases", "finishedIngredientPattern"]) {
  if (!rules[key]) throw new Error(`Missing ${key} in ${rulesFile}`);
}
const workbook = new ExcelJS.Workbook();
await workbook.xlsx.readFile(source);
const hash = createHash("sha256").update(readFileSync(source)).digest("hex");
type Ref = { sheet: string; row: number; cell: string; sourceValue: string };
const ref = (sheet: ExcelJS.Worksheet, row: number, column: string): Ref => ({
  sheet: sheet.name, row, cell: `${column}${row}`, sourceValue: sheet.getCell(`${column}${row}`).text.trim(),
});
const clean = (value: string) => value.normalize("NFC").replace(/\s+/g, " ").trim();
const name = (value: string) => clean(value).replace(/^\d{1,2}\s*[.\-)]+\s*/, "");
const json = (file: string, value: unknown) => writeFileSync(path.join(out, file), JSON.stringify(value, null, 2) + "\n");

const cells: { source: Ref; formula?: string; cachedResult?: unknown; error?: string }[] = [];
for (const sheet of workbook.worksheets) {
  sheet.eachRow((row, rowNumber) => row.eachCell((cell) => {
    const value = cell.value as { formula?: string; sharedFormula?: string; result?: unknown; error?: string } | null;
    cells.push({ source: ref(sheet, rowNumber, cell.address.replace(/[0-9]/g, "")),
      ...(value && typeof value === "object" && (value.formula || value.sharedFormula) ? {
        formula: value.formula ?? `shared:${value.sharedFormula}`,
        cachedResult: value.result,
        ...(String(value.result).startsWith("#") ? { error: String(value.result) } : {}),
      } : {}),
      ...(value && typeof value === "object" && value.error ? { error: value.error } : {}),
    });
  }));
}
json("source-cells.json", { workbook: path.basename(source), sha256: hash, sheets: workbook.worksheets.map((s) => s.name), cells });

const stocks = workbook.getWorksheet("Stocks")!;
const materials: { name: string; category: string; source: Ref; importable: boolean; review?: string }[] = [];
for (let row = 4; row <= 29; row++) {
  const sourceRef = ref(stocks, row, "B");
  if (sourceRef.sourceValue) materials.push({ name: clean(sourceRef.sourceValue), category: "Flours, grains and pulses", source: sourceRef, importable: true });
}
const stockAliases = rules.stockAliases as Record<string, string>;
const materialNames = new Set(materials.map((m) => m.name.toLocaleLowerCase()));
for (const [column, ranges, category] of [
  ["L", [[4, 15], [19, 26]], "Spices and ingredients"],
  ["T", [[4, 16], [19, 20]], "Dried vegetables and powders"],
] as const) {
  for (const [first, last] of ranges) for (let row = first!; row <= last!; row++) {
    const sourceRef = ref(stocks, row, column);
    const value = clean(sourceRef.sourceValue);
    if (value && !/^(employee|dried vegitables|total)$/i.test(value)) {
      const canonical = stockAliases[value] ?? value;
      const duplicate = materialNames.has(canonical.toLocaleLowerCase());
      materials.push({ name: canonical, category, source: sourceRef, importable: !duplicate,
        ...(duplicate ? { review: `Duplicate Stocks listing of ${canonical}; one master record is enough.` } : {}) });
      materialNames.add(canonical.toLocaleLowerCase());
    }
  }
}

const excluded = /^(?:total|all|dried|dry|products?|no|grams|marketing|allowances?\b|allawances?\b|employee\b|salary\b|electricity\b|transport\b|shipping\b|packet\b|packets\b|gst\b)/i;
const finishedIngredient = new RegExp(rules.finishedIngredientPattern as string, "i");
const approvedRecipeMaterials = rules.approvedRecipeMaterials as Record<string, string>;
const recipeSections: { sheet: string; row: number; source: Ref; name: string; ingredients: { name: string; grams: number | null; source: Ref; quantitySource: Ref; issue?: string }[] }[] = [];
const skipped: { source: Ref; reason: string }[] = cells.filter((c) => /\b(gst|marketing|employee|allowance|allawance|margin|billing|cash in hand|transport|shipping)\b/i.test(c.source.sourceValue))
  .map((c) => ({ source: c.source, reason: "Unsupported billing, tax, labour, marketing or overhead data." }));
for (const sheetName of ["Product", "Reviced Product", "Print"]) {
  const sheet = workbook.getWorksheet(sheetName)!;
  const starts: number[] = [];
  sheet.eachRow((row, n) => {
    const b = clean(row.getCell("B").text);
    const c = clean(row.getCell("C").text);
    if (/^\d{1,2}\s*[.\-)]+\s*[^\d]/.test(b) && c === b) starts.push(n);
  });
  for (let index = 0; index < starts.length; index++) {
    const first = starts[index]!;
    const last = Math.min(starts[index + 1] ?? sheet.rowCount + 1, first + 50);
    const section = { sheet: sheet.name, row: first, source: ref(sheet, first, "B"), name: name(sheet.getCell(`B${first}`).text), ingredients: [] as typeof recipeSections[number]["ingredients"] };
    for (let n = first + 1; n < last; n++) {
      const label = clean(sheet.getCell(`B${n}`).text);
      if (/^total$/i.test(label)) break;
      if (!label || excluded.test(label) || /^\d+(?:\.\d+)?$/.test(label)) continue;
      const number = sheet.getCell(`C${n}`).value;
      const grams = typeof number === "number" ? number : null;
      const issue = /cover|containar|container|pouch|bottle/i.test(label)
        ? "Packaging count is unconfirmed; GRAMS is not a piece count."
        : grams === null || grams <= 0 ? "Missing or nonpositive per-packet grams." : undefined;
      section.ingredients.push({ name: label, grams, source: ref(sheet, n, "B"), quantitySource: ref(sheet, n, "C"), ...(issue ? { issue } : {}) });
      if (!issue && !materials.some((m) => m.name.toLocaleLowerCase() === label.toLocaleLowerCase())) {
        if (finishedIngredient.test(label)) skipped.push({ source: ref(sheet, n, "B"), reason: "Finished product reference, not a raw material." });
        else {
          const canonical = approvedRecipeMaterials[label] ?? label;
          const approved = Boolean(approvedRecipeMaterials[label]) && !materials.some((m) => m.name.toLocaleLowerCase() === canonical.toLocaleLowerCase());
          materials.push({ name: canonical, category: "Recipe ingredient", source: ref(sheet, n, "B"), importable: approved,
            ...(!approved ? { review: "Recipe-only name needs alias and unit review." } : {}) });
        }
      }
    }
    recipeSections.push(section);
  }
}
const dashboard = workbook.getWorksheet("DASHBOARD")!;
const products: { name: string; source: Ref; price?: { source: Ref; value: string }; issue: string }[] = [];
for (const [sheet, column, first, last, priceColumn] of [
  [dashboard, "A", 7, 15, "E"], [dashboard, "A", 25, 33, "B"], [dashboard, "B", 41, 49, "C"],
  [stocks, "B", 34, 40, "C"],
] as const) {
  for (let row = first; row <= last; row++) {
    const sourceRef = ref(sheet, row, column);
    if (sourceRef.sourceValue) products.push({ name: name(sourceRef.sourceValue), source: sourceRef,
      price: sheet === dashboard && row < 40 ? { source: ref(sheet, row, priceColumn), value: ref(sheet, row, priceColumn).sourceValue } : undefined,
      issue: "Packet size and price type need confirmation.", });
  }
}
for (const section of recipeSections) products.push({ name: section.name, source: section.source, issue: "Packet size and recipe identity need confirmation." });

const rawBalances = Array.from({ length: 26 }, (_, i) => i + 4).filter((row) => clean(stocks.getCell(`B${row}`).text)).map((row) => ({
  material: ref(stocks, row, "B"), quantity: ref(stocks, row, "C"), unitHeader: ref(stocks, 3, "C"),
  candidateKg: typeof stocks.getCell(`C${row}`).value === "number" ? stocks.getCell(`C${row}`).value : null,
  issue: "Physical count and cutover date unconfirmed; blank is not zero.",
}));
const finishedBalances = Array.from({ length: 9 }, (_, i) => i + 25).map((row) => ({
  product: ref(dashboard, row, "A"), packed: ref(dashboard, row, "C"),
  issue: "Packed is not confirmed physical available stock.",
}));

const productAliases = rules.productAliases as Record<string, string>;
const key = (v: string) => name(productAliases[clean(v)] ?? v).toLocaleLowerCase().replace(/[^\p{L}\p{M}\p{N}]+/gu, " ").trim();
const ingredientAliases = rules.ingredientAliases as Record<string, string>;
const ingredientKey = (v: string) => clean(ingredientAliases[clean(v)] ?? v).toLocaleLowerCase().replace(/[^\p{L}\p{M}\p{N}]+/gu, " ").trim();
const catalogue = new Map<string, { canonicalName: string; occurrences: typeof products; issue: string }>();
for (const candidate of products) {
  const normalized = key(candidate.name);
  const found = catalogue.get(normalized);
  if (found) found.occurrences.push(candidate);
  else catalogue.set(normalized, { canonicalName: productAliases[clean(candidate.name)] ?? candidate.name,
    occurrences: [candidate], issue: "Verify packet size, product identity and price type before import." });
}
json("product-catalogue.json", [...catalogue.values()]);
const byName = new Map<string, typeof recipeSections>();
for (const section of recipeSections) byName.set(key(section.name), [...(byName.get(key(section.name)) ?? []), section]);
const comparisons: { product: string; sections: string[]; differences: string[] }[] = [];
for (const [product, sections] of byName) if (sections.length > 1) {
  const signatures = sections.map((s) => new Map(s.ingredients.map((i) => [ingredientKey(i.name), i.grams])));
  const names = [...new Set(signatures.flatMap((m) => [...m.keys()]))].sort();
  const differences = names.filter((n) => new Set(signatures.map((m) => m.has(n) ? m.get(n) : "missing")).size > 1)
    .map((n) => `${n}: ${signatures.map((m, i) => `${sections[i]!.sheet}=${m.has(n) ? m.get(n) ?? "blank" : "missing"}`).join(", ")}`);
  comparisons.push({ product, sections: sections.map((s) => `${s.sheet}!B${s.row}`), differences });
}

json("raw-materials.json", materials);
const aliases = rules.aliases as Record<string, string>;
json("bilingual-alias-mapping.json", materials.filter((m) => m.importable).map((m) => ({
  canonical: m.name, sourceAlias: m.source.sourceValue, englishAlias: aliases[m.name] ?? (/^[\x00-\x7F]+$/.test(m.name) ? m.name : null), source: m.source,
  status: "proposed-alias-pending-client-review",
})));
json("products.json", products);
json("recipes.json", recipeSections);
json("candidate-opening-raw-stock.json", rawBalances);
json("candidate-opening-finished-stock.json", finishedBalances);
json("recipe-comparisons.json", comparisons);
json("skipped-unsupported.json", skipped);
const pending = [
  ...materials.filter((m) => !m.importable).map((m) => ({ source: m.source, question: m.review })),
  ...products.map((p) => ({ source: p.source, question: p.issue })),
  ...recipeSections.flatMap((s) => s.ingredients.filter((i) => i.issue).map((i) => ({ source: i.source, question: i.issue }))),
  ...rawBalances.map((b) => ({ source: b.quantity, question: b.issue })),
  ...finishedBalances.map((b) => ({ source: b.packed, question: b.issue })),
];
json("pending-confirmation.json", pending);
const manifestFile = path.join(out, "reviewed-manifest.json");
if (!existsSync(manifestFile)) json("reviewed-manifest.json", {
  workbookSha256: hash, approvedMaterials: materials.filter((m) => m.importable).map((m) => ({
    name: m.name, category: m.category, source: m.source, dimension: "MASS", baseUnit: "g", purchaseUnit: "kg", minimumStock: null,
  })),
  approvedProducts: [], approvedRecipes: [], approvedRawStock: [], approvedFinishedStock: [],
});
const summary = { workbookSha256: hash, sheets: workbook.worksheets.map((s) => s.name), populatedCells: cells.length,
  cachedFormulaErrors: cells.filter((c) => c.error).length, rawMaterialCandidates: materials.length,
  approvedRawMaterialCandidates: materials.filter((m) => m.importable).length, productOccurrences: products.length,
  productCatalogueCandidates: catalogue.size, recipeSectionsBySheet: Object.fromEntries(["Product", "Reviced Product", "Print"].map((s) => [s, recipeSections.filter((r) => r.sheet === s).length])),
  recipeSections: recipeSections.length, recipeIngredientRows: recipeSections.reduce((n, s) => n + s.ingredients.length, 0),
  candidateRawBalances: rawBalances.length, explicitRawQuantities: rawBalances.filter((b) => b.candidateKg !== null).length,
  explicitRawKg: rawBalances.reduce((n, b) => n + (typeof b.candidateKg === "number" ? b.candidateKg : 0), 0), candidateFinishedBalances: finishedBalances.length,
  pendingItems: pending.length };
json("summary.json", summary);
writeFileSync(path.join(out, "migration-report.md"), `# Billing workbook migration review\n\nSource: ${path.basename(source)}\n\nSHA-256: \`${hash}\`\n\n${Object.entries(summary).map(([k, v]) => `- ${k}: ${Array.isArray(v) ? v.join(", ") : typeof v === "object" ? JSON.stringify(v) : v}`).join("\n")}\n\nAll extracted records retain sheet, row, cell and source value in the JSON files. Approved raw material masters have a zero minimum threshold, meaning no alert configured, not zero physical stock. Product packet sizes, price types, current recipes, ingredient aliases and physical opening stock remain unconfirmed. No stock or finished goods are approved for posting.\n\n## Questions requiring confirmation\n\n${pending.map((p) => `- ${p.source.sheet}!${p.source.cell} (${JSON.stringify(p.source.sourceValue)}): ${p.question}`).join("\n")}\n\n## Cached formula errors\n\n${cells.filter((c) => c.error).map((c) => `- ${c.source.sheet}!${c.source.cell}: ${c.error}; source ${JSON.stringify(c.source.sourceValue)}`).join("\n")}\n\n## Unsupported source data\n\n${skipped.map((s) => `- ${s.source.sheet}!${s.source.cell} (${JSON.stringify(s.source.sourceValue)}): ${s.reason}`).join("\n")}\n`);
console.log(JSON.stringify(summary));
