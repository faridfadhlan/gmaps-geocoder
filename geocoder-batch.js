#!/usr/bin/env bun
/**
 * Geocoder Batch - Proses file Excel untuk mendapatkan koordinat
 *
 * Cara pakai:
 *   1. Letakkan file Excel di folder yang sama dengan executable ini
 *   2. Edit config.txt — isi nama file input (dan opsi lainnya jika perlu)
 *   3. Jalankan: ./geocoder-batch
 *
 * Compile ke executable:
 *   bun build --compile geocoder-batch.js --outfile geocoder-batch
 */

import axios from "axios";
import * as XLSX from "xlsx";
import { existsSync, readFileSync, writeFileSync } from "fs";
import path from "path";

// ─── Konfigurasi ────────────────────────────────────────────────────────────

const DEFAULT_DELAY_MS = 1500;            // jeda antar request (ms)
const ADDRESS_COLUMN   = "alamat";        // nama kolom alamat (case-insensitive)
const LAT_COLUMN       = "latitude";
const LON_COLUMN       = "longitude";

// ─── Google Maps Scraper ─────────────────────────────────────────────────────

const generate_url = (name) => {
  return `https://www.google.com/search?tbm=map&authuser=0&hl=en&gl=id&pb=!4m9!1m3!1d12468.178272757299!2d109.3259524!3d-0.0457705!2m0!3m2!1i1366!2i150!4f13.1!7i20!10b1!12m8!1m1!18b1!2m3!5m1!6e2!20e3!10b1!16b1!19m4!2m3!1i360!2i120!4i8!20m57!2m2!1i203!2i100!3m2!2i4!5b1!6m6!1m2!1i86!2i86!1m2!1i408!2i240!7m42!1m3!1e1!2b0!3e3!1m3!1e2!2b1!3e2!1m3!1e2!2b0!3e3!1m3!1e3!2b0!3e3!1m3!1e8!2b0!3e3!1m3!1e3!2b1!3e2!1m3!1e9!2b1!3e2!1m3!1e10!2b0!3e3!1m3!1e10!2b1!3e2!1m3!1e10!2b0!3e4!2b1!4b1!9b0!22m6!1sx3t1Xqy-FpmS9QOt87b4AQ%3A1!2s1i%3A0%2Ct%3A11886%2Cp%3Ax3t1Xqy-FpmS9QOt87b4AQ%3A1!7e81!12e5!17sx3t1Xqy-FpmS9QOt87b4AQ%3A39!18e15!24m46!1m12!13m6!2b1!3b1!4b1!6i1!8b1!9b1!18m4!3b1!4b1!5b1!6b1!2b1!5m5!2b1!3b1!5b1!6b1!7b1!10m1!8e3!14m1!3b1!17b1!20m2!1e3!1e6!24b1!25b1!26b1!30m1!2b1!36b1!43b1!52b1!55b1!56m2!1b1!3b1!65m5!3m4!1m3!1m2!1i224!2i298!26m4!2m3!1i80!2i92!4i8!30m0!34m9!3b1!4b1!6b1!8m1!1b1!9b1!12b1!14b1!20b1!37m1!1e81!42b1!47m0!49m1!3b1!50m3!2e2!3m1!1b1!65m0&q=${name}&oq=${name}&gs_l=maps.3..38l5.31065.37605.1.41298.41.40.0.0.0.0.236.3380.22j12j1.39.0....0...1ac.1.64.maps..2.35.3379.0..38i69k1j38i377k1j38i376k1j38i72k1.82.&tch=1&ech=1&psi=x3t1Xqy-FpmS9QOt87b4AQ.1584757701227.1`;
};

const coordRegex = /(-?\d+(\.\d+)?),\s*(-?\d+(\.\d+)?)/g;

/**
 * Mencari koordinat untuk satu keyword.
 * @returns {{ lat: string, lon: string } | null}
 */
async function getCoordinates(keyword) {
  try {
    const url = generate_url(encodeURI(keyword));
    const response = await axios.get(url, {
      responseType: "text",
      headers: {
        "User-Agent":
          "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 " +
          "(KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36",
      },
      timeout: 15000,
    });

    const matches = response.data.match(coordRegex);
    if (!matches) return null;

    for (const m of matches) {
      const [latStr, lonStr] = m.split(",").map((s) => s.trim());
      const latParts = latStr.split(".");
      const lonParts = lonStr.split(".");
      if (
        latParts.length > 1 && lonParts.length > 1 &&
        latParts[1].length > 5 && lonParts[1].length > 5
      ) {
        return { lat: latStr, lon: lonStr };
      }
    }
    return null;
  } catch (err) {
    return null;
  }
}

// ─── Helpers ─────────────────────────────────────────────────────────────────

function sleep(ms) {
  return new Promise((resolve) => setTimeout(resolve, ms));
}

/**
 * Temukan folder dasar: prioritaskan folder executable,
 * fallback ke folder script (mode dev) atau cwd.
 */
function getBaseDir() {
  // Saat compiled, process.execPath menunjuk ke binary itu sendiri
  const execDir = path.dirname(process.execPath);
  const configInExecDir = path.join(execDir, "config.txt");
  if (existsSync(configInExecDir)) return execDir;

  // Mode dev (bun geocoder-batch.js) atau cwd
  const cwdConfig = path.join(process.cwd(), "config.txt");
  if (existsSync(cwdConfig)) return process.cwd();

  // Default: folder executable
  return execDir;
}

/**
 * Baca konfigurasi dari config.txt.
 * Format: key=value, baris kosong dan # diabaikan.
 */
function readConfig(baseDir) {
  const configPath = path.join(baseDir, "config.txt");

  if (!existsSync(configPath)) {
    console.error(`\n❌  File config.txt tidak ditemukan di: ${baseDir}`);
    console.error("   Buat file config.txt dengan isi minimal:\n");
    console.error("   input=nama_file.xlsx\n");
    process.exit(1);
  }

  const lines  = readFileSync(configPath, "utf8").split(/\r?\n/);
  const config = {};

  for (const line of lines) {
    const trimmed = line.trim();
    if (!trimmed || trimmed.startsWith("#")) continue;
    const eqIdx = trimmed.indexOf("=");
    if (eqIdx === -1) continue;
    const key = trimmed.slice(0, eqIdx).trim().toLowerCase();
    const val = trimmed.slice(eqIdx + 1).trim();
    config[key] = val;
  }

  return {
    input : config["input"]  || null,
    output: config["output"] || null,
    delay : parseInt(config["delay"] || DEFAULT_DELAY_MS, 10) || DEFAULT_DELAY_MS,
    sheet : parseInt(config["sheet"] || "0", 10) || 0,
  };
}

function findAddressColumn(headers) {
  return headers.find((h) => h?.toString().toLowerCase() === ADDRESS_COLUMN);
}

// ─── Progress bar sederhana ───────────────────────────────────────────────────

function printProgress(current, total, label) {
  const pct   = Math.round((current / total) * 100);
  const filled = Math.round(pct / 5);
  const bar   = "█".repeat(filled) + "░".repeat(20 - filled);
  process.stdout.write(`\r[${bar}] ${pct}% (${current}/${total}) ${label.slice(0, 40).padEnd(40)}`);
}

// ─── Main ─────────────────────────────────────────────────────────────────────

async function main() {
  const baseDir = getBaseDir();
  const args    = readConfig(baseDir);

  // Validasi input
  if (!args.input) {
    console.error("\n❌  Kunci 'input' tidak ditemukan di config.txt.");
    console.error("   Tambahkan baris: input=nama_file.xlsx");
    process.exit(1);
  }

  // Semua path relatif terhadap folder baseDir
  const inputPath = path.isAbsolute(args.input)
    ? args.input
    : path.join(baseDir, args.input);

  if (!existsSync(inputPath)) {
    console.error(`\n❌  File input tidak ditemukan: ${inputPath}`);
    console.error(`   Pastikan file Excel ada di folder yang sama dengan aplikasi ini.`);
    process.exit(1);
  }

  // Tentukan path output
  let outputPath;
  if (args.output) {
    outputPath = path.isAbsolute(args.output)
      ? args.output
      : path.join(baseDir, args.output);
  } else {
    const ext  = path.extname(inputPath);
    const base = path.basename(inputPath, ext);
    outputPath = path.join(baseDir, `${base}_geocoded${ext}`);
  }

  console.log(`\n📂  Input  : ${inputPath}`);
  console.log(`💾  Output : ${outputPath}`);
  console.log(`⏱️   Delay  : ${args.delay}ms`);

  // Baca file Excel
  const workbook  = XLSX.read(readFileSync(inputPath), { type: "buffer" });
  const sheetName = workbook.SheetNames[args.sheet];
  if (!sheetName) {
    console.error(`\n❌  Sheet ke-${args.sheet} tidak ditemukan di file Excel.`);
    process.exit(1);
  }

  console.log(`📋  Sheet  : "${sheetName}"\n`);

  const sheet = workbook.Sheets[sheetName];
  const rows  = XLSX.utils.sheet_to_json(sheet, { defval: "" });

  if (rows.length === 0) {
    console.error("❌  Sheet kosong atau tidak ada data.");
    process.exit(1);
  }

  // Cari kolom 'alamat'
  const headers    = Object.keys(rows[0]);
  const addrColumn = findAddressColumn(headers);

  if (!addrColumn) {
    console.error(`❌  Kolom "${ADDRESS_COLUMN}" tidak ditemukan.`);
    console.error(`   Kolom yang tersedia: ${headers.join(", ")}`);
    process.exit(1);
  }

  console.log(`🔑  Kolom alamat: "${addrColumn}"`);
  console.log(`📊  Total baris : ${rows.length}\n`);

  // Proses setiap baris
  let found = 0, notFound = 0;
  const results = [];

  for (let i = 0; i < rows.length; i++) {
    const row     = rows[i];
    const keyword = row[addrColumn]?.toString().trim();

    printProgress(i + 1, rows.length, keyword || "(kosong)");

    let lat = "", lon = "";
    if (keyword) {
      const coords = await getCoordinates(keyword);
      if (coords) {
        lat = coords.lat;
        lon = coords.lon;
        found++;
      } else {
        notFound++;
      }
    } else {
      notFound++;
    }

    results.push({ ...row, [LAT_COLUMN]: lat, [LON_COLUMN]: lon });

    // Jeda sebelum request berikutnya (kecuali baris terakhir)
    if (i < rows.length - 1 && keyword) {
      await sleep(args.delay);
    }
  }

  process.stdout.write("\n\n");

  // Tulis file output
  const newSheet   = XLSX.utils.json_to_sheet(results);
  const newWorkbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(newWorkbook, newSheet, sheetName);
  writeFileSync(outputPath, XLSX.write(newWorkbook, { type: "buffer", bookType: "xlsx" }));

  console.log(`✅  Selesai!`);
  console.log(`   Ditemukan   : ${found} lokasi`);
  console.log(`   Tidak ada   : ${notFound} lokasi`);
  console.log(`   Output file : ${outputPath}\n`);
}

main().catch((err) => {
  console.error("\n❌  Error tidak terduga:", err.message);
  process.exit(1);
});
