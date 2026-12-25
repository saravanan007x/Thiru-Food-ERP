/** Apply reviewed workbook master data through the same services as the UI. */
import "dotenv/config";
import { createHash, randomBytes } from "node:crypto";
import { readFileSync } from "node:fs";
import path from "node:path";
import { spawnSync } from "node:child_process";
import pg from "pg";
import type { Actor } from "@/lib/auth/actor";

type Ref = { sheet: string; row: number; cell: string; sourceValue: string };
type Material = { name: string; category: string; source: Ref; dimension: "MASS"; baseUnit: "g"; purchaseUnit: "kg"; minimumStock: null };
type Manifest = { workbookSha256: string; approvedMaterials: Material[]; approvedProducts: unknown[]; approvedRecipes: unknown[]; approvedRawStock: unknown[]; approvedFinishedStock: unknown[] };

const apply = process.argv.includes("--apply");
const isolated = process.argv.includes("--isolated");
const root = path.resolve(import.meta.dirname, "..");
const workbookFile = path.join(root, "Billing(2).xlsx");
const manifestFile = path.join(root, "migration-output", "reviewed-manifest.json");
const manifest = JSON.parse(readFileSync(manifestFile, "utf8")) as Manifest;
const sourceHash = createHash("sha256").update(readFileSync(workbookFile)).digest("hex");
if (sourceHash !== manifest.workbookSha256) throw new Error("Workbook has changed since review. Re-extract and approve a new manifest.");
if ([manifest.approvedProducts, manifest.approvedRecipes, manifest.approvedRawStock, manifest.approvedFinishedStock].some((items) => items.length)) {
  throw new Error("This importer only supports approved raw-material masters. Other approved records need a reviewed implementation.");
}
const sourceRows = JSON.parse(readFileSync(path.join(root, "migration-output", "raw-materials.json"), "utf8")) as { name: string; source: Ref; importable: boolean }[];
for (const material of manifest.approvedMaterials) {
  if (!(["Stocks", "Product", "Reviced Product", "Print"].includes(material.source.sheet)) ||
      !["B", "L", "T"].some((column) => material.source.cell === `${column}${material.source.row}`) ||
      !sourceRows.some((row) => row.importable && row.name === material.name && row.source.cell === material.source.cell && row.source.sourceValue === material.source.sourceValue) ||
      material.dimension !== "MASS" || material.baseUnit !== "g" || material.purchaseUnit !== "kg" || material.minimumStock !== null) {
    throw new Error(`Unreviewed material entry: ${material.source.sheet}!${material.source.cell}`);
  }
}
if (new Set(manifest.approvedMaterials.map((m) => m.name.toLocaleLowerCase())).size !== manifest.approvedMaterials.length) {
  throw new Error("Duplicate approved material names in manifest.");
}
const liveUrl = process.env.DATABASE_URL;
if (!liveUrl) throw new Error("DATABASE_URL is missing.");
const target = new URL(liveUrl);
const liveName = decodeURIComponent(target.pathname.slice(1));
if (isolated) target.pathname = `/${liveName}_migration_test`;
if (apply && !isolated && !process.argv.some((arg) => arg.startsWith("--backup="))) {
  throw new Error("Live apply needs --backup=<path to completed backup>.");
}
if (apply && !isolated) {
  const backupArg = process.argv.find((arg) => arg.startsWith("--backup="))!;
  const { existsSync } = await import("node:fs");
  const backup = path.resolve(backupArg.slice("--backup=".length));
  if (!existsSync(path.join(backup, "backup.json"))) throw new Error("Backup proof is missing or incomplete.");
}

if (isolated && apply) {
  const maintenance = new URL(liveUrl);
  maintenance.pathname = "/postgres";
  const client = new pg.Client({ connectionString: maintenance.toString() });
  await client.connect();
  try {
    const name = decodeURIComponent(target.pathname.slice(1));
    const found = await client.query("SELECT 1 FROM pg_database WHERE datname = $1", [name]);
    if (!found.rowCount) await client.query(`CREATE DATABASE ${client.escapeIdentifier(name)}`);
  } finally { await client.end(); }
  for (const args of [["prisma", "migrate", "deploy"], ["tsx", "prisma/seed.ts"]]) {
    const command = process.platform === "win32" ? "npx.cmd" : "npx";
    const result = spawnSync(command, args, { cwd: root, env: { ...process.env, DATABASE_URL: target.toString() }, stdio: "inherit", shell: process.platform === "win32" });
    if (result.status !== 0) throw new Error(`${args.join(" ")} failed for isolated database.`);
  }
}
process.env.DATABASE_URL = target.toString();
const { db } = await import("@/lib/db");
const { createMaterial, createMaterialInput } = await import("@/modules/raw-materials/service");
const { hashPassword } = await import("@/lib/auth/password");
try {
  const identity = await db.$queryRawUnsafe<{ database: string }[]>("SELECT current_database() AS database");
  const database = identity[0]?.database;
  if (database !== decodeURIComponent(target.pathname.slice(1))) throw new Error("Database identity mismatch.");
  let owner = await db.user.findFirst({ where: { role: "OWNER" }, orderBy: { createdAt: "asc" } });
  if (!owner && isolated && apply) {
    owner = await db.user.create({ data: { name: "Migration Test Owner", username: "migration-test-owner",
      passwordHash: await hashPassword(randomBytes(24).toString("base64url")), role: "OWNER" } });
  }
  if (!owner) throw new Error("No owner account exists in the target database.");
  const actor: Actor = { userId: owner.id, name: owner.name, username: owner.username, role: "OWNER", employeeId: null };
  const units = await db.measurementUnit.findMany({ where: { code: { in: ["g", "kg"] } } });
  const grams = units.find((u) => u.code === "g");
  const kg = units.find((u) => u.code === "kg");
  if (!grams || !kg || grams.dimension !== "MASS" || kg.dimension !== "MASS") throw new Error("Mass units are missing.");
  const existing = await db.rawMaterial.findMany({ select: { materialName: true } });
  const seen = new Set(existing.map((m) => m.materialName.toLocaleLowerCase()));
  let created = 0, duplicates = 0;
  for (const material of manifest.approvedMaterials) {
    if (seen.has(material.name.toLocaleLowerCase())) { duplicates++; continue; }
    if (apply) {
      await createMaterial(actor, createMaterialInput.parse({ materialName: material.name, category: material.category,
        description: null, dimension: material.dimension, minimumStock: "0", minimumStockUnitId: grams.id,
        defaultPurchaseUnitId: kg.id }));
      created++;
    }
    seen.add(material.name.toLocaleLowerCase());
  }
  console.log(JSON.stringify({ mode: apply ? "apply" : "dry-run", database, isolated, sourceHash,
    approvedMaterials: manifest.approvedMaterials.length, created, duplicates, wouldCreate: apply ? 0 : manifest.approvedMaterials.length - duplicates,
    products: 0, recipes: 0, rawStockPosted: 0, finishedStockPosted: 0 }));
} finally { await db.$disconnect(); }
