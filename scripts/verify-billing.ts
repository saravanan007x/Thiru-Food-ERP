/** Verify manifest coverage and ledgers without changing the database. */
import "dotenv/config";
import { readFileSync, writeFileSync } from "node:fs";
import path from "node:path";
import { createPrismaClient } from "@/lib/db";
import { findDiscrepancies } from "@/services/reconciliation.service";

const root = path.resolve(import.meta.dirname, "..");
const manifest = JSON.parse(readFileSync(path.join(root, "migration-output", "reviewed-manifest.json"), "utf8")) as {
  approvedMaterials: { name: string }[];
};
const url = new URL(process.env.DATABASE_URL!);
if (process.argv.includes("--isolated")) url.pathname += "_migration_test";
const db = createPrismaClient(url.toString());
try {
  const [identity, materials, owners, employees, products, recipes, batches, movements, finishedMovements, audit, discrepancies] = await Promise.all([
    db.$queryRawUnsafe<{ database: string }[]>("SELECT current_database() AS database"),
    db.rawMaterial.findMany({ select: { materialName: true, materialCode: true, baseUnit: { select: { code: true } } } }),
    db.user.count({ where: { role: "OWNER" } }), db.user.count({ where: { role: "EMPLOYEE" } }),
    db.product.count(), db.recipeVersion.count(), db.materialBatch.count(), db.materialStockMovement.count(),
    db.finishedGoodsMovement.count(), db.auditLog.count({ where: { action: "MATERIAL_CREATED" } }), findDiscrepancies(db),
  ]);
  const names = new Set(materials.map((m) => m.materialName.toLocaleLowerCase()));
  const missing = manifest.approvedMaterials.filter((m) => !names.has(m.name.toLocaleLowerCase())).map((m) => m.name);
  const wrongUnits = materials.filter((m) => manifest.approvedMaterials.some((a) => a.name === m.materialName) && m.baseUnit.code !== "g");
  const result = { database: identity[0]?.database, approvedMaterials: manifest.approvedMaterials.length, totalMaterials: materials.length,
    missing, wrongUnits: wrongUnits.map((m) => m.materialName), owners, employees, products, recipes, batches,
    materialMovements: movements, finishedMovements, materialCreatedAuditEvents: audit, reconciliationDiscrepancies: discrepancies };
  writeFileSync(path.join(root, "migration-output", process.argv.includes("--isolated") ? "isolated-verification.json" : "live-verification.json"), JSON.stringify(result, null, 2) + "\n");
  console.log(JSON.stringify(result));
  if (missing.length || wrongUnits.length || discrepancies.length || owners < 1) process.exitCode = 1;
} finally { await db.$disconnect(); }
