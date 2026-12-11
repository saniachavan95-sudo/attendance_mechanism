import dotenv from "dotenv";
import { readFile } from "node:fs/promises";
import { importVerifiedMeetRoster } from "../server/storage.js";

dotenv.config();
const input = process.argv[2];
if (!input) {
  console.error("Usage: node scripts/import-meet-roster.js <verified-roster.json>");
  console.error('Each row needs personId, employeeName, and externalIdentityRef (users/<number>).');
  process.exitCode = 1;
} else {
  try {
    const roster = JSON.parse((await readFile(input, "utf8")).replace(/^\uFEFF/, ""));
    const { added, linked, unchanged } = await importVerifiedMeetRoster(roster);
    console.log(`Added ${added}, linked ${linked}, and kept ${unchanged} existing mappings.`);
  } catch (error) {
    console.error(error.message);
    process.exitCode = 1;
  }
}
