import { createHash, randomBytes, scrypt as scryptCallback, timingSafeEqual } from "node:crypto";
import { promisify } from "node:util";

const scrypt = promisify(scryptCallback);
const SCRYPT_OPTIONS = {
  N: 32768,
  r: 8,
  p: 1,
  maxmem: 64 * 1024 * 1024,
};
const HASH_LENGTH = 64;

export async function hashPassword(password) {
  const salt = randomBytes(16);
  const hash = await scrypt(password, salt, HASH_LENGTH, SCRYPT_OPTIONS);
  return `scrypt$${salt.toString("base64")}$${hash.toString("base64")}`;
}

export async function verifyPassword(password, storedHash) {
  const [algorithm, saltValue, hashValue, ...extra] = String(storedHash ?? "").split("$");
  if (algorithm !== "scrypt" || !saltValue || !hashValue || extra.length > 0) return false;

  const salt = Buffer.from(saltValue, "base64");
  const expected = Buffer.from(hashValue, "base64");
  if (salt.length !== 16 || expected.length !== HASH_LENGTH) return false;

  const actual = await scrypt(password, salt, HASH_LENGTH, SCRYPT_OPTIONS);
  return timingSafeEqual(actual, expected);
}

export function hashSessionToken(token) {
  return createHash("sha256").update(token).digest("hex");
}
