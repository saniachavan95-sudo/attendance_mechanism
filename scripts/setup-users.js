import dotenv from "dotenv";
import { createInterface } from "node:readline";
import { hashPassword } from "../server/passwords.js";
import { ensureStorage, readUsers, writeUsers } from "../server/storage.js";

dotenv.config();

const addOwner = process.argv.includes("--add-owner");
const resetExisting = process.argv.includes("--reset");

function promptLine(question) {
  return new Promise((resolve) => {
    const readline = createInterface({ input: process.stdin, output: process.stdout });
    readline.question(question, (answer) => {
      readline.close();
      resolve(answer.trim());
    });
  });
}

function promptSecret(question) {
  const input = process.stdin;
  if (!input.isTTY || typeof input.setRawMode !== "function") {
    throw new Error("Run account setup from an interactive terminal so passwords can be entered without echo.");
  }

  return new Promise((resolve, reject) => {
    let value = "";
    process.stdout.write(question);
    input.setRawMode(true);
    input.resume();
    input.setEncoding("utf8");

    const finish = (error) => {
      input.setRawMode(false);
      input.pause();
      input.removeListener("data", onData);
      process.stdout.write("\n");
      if (error) reject(error);
      else resolve(value);
    };
    const onData = (key) => {
      if (key === "\u0003") {
        finish(new Error("Account setup was cancelled."));
      } else if (key === "\r" || key === "\n") {
        finish();
      } else if (key === "\u007f" || key === "\b") {
        value = value.slice(0, -1);
      } else if (key >= " " && key.length === 1) {
        value += key;
      }
    };
    input.on("data", onData);
  });
}

async function collectAccount(role) {
  const label = role === "hr" ? "HR" : role === "owner" ? "Owner" : "Admin";
  let username = "";
  while (!/^[a-zA-Z0-9._-]{2,32}$/.test(username)) {
    username = await promptLine(`${label} username (2-32 letters, numbers, . _ or -): `);
    if (!/^[a-zA-Z0-9._-]{2,32}$/.test(username)) {
      process.stdout.write("Use 2-32 letters, numbers, dots, underscores, or hyphens.\n");
    }
  }

  let password = "";
  let confirmation = "";
  while (!password || password.length > 256 || password !== confirmation) {
    password = await promptSecret(`${label} password: `);
    confirmation = await promptSecret("Confirm password: ");
    if (!password) process.stdout.write("Enter a password.\n");
    else if (password.length > 256) process.stdout.write("Use no more than 256 characters.\n");
    else if (password !== confirmation) process.stdout.write("Passwords did not match. Try again.\n");
  }

  return {
    username: username.toLowerCase(),
    role,
    passwordHash: await hashPassword(password),
  };
}

try {
  await ensureStorage();
  const existingUsers = await readUsers();
  if (addOwner) {
    if (!["hr", "admin"].every((role) => existingUsers.some((user) => user.role === role))) {
      throw new Error("Set up the HR and Admin accounts before adding the Owner account.");
    }
    if (existingUsers.some((user) => user.role === "owner")) throw new Error("An Owner account already exists.");
    const owner = await collectAccount("owner");
    if (existingUsers.some((user) => user.username === owner.username)) throw new Error("Choose a distinct Owner username.");
    await writeUsers([...existingUsers, owner]);
    process.stdout.write("\nOwner account created. Restart Daymark to enable the role restrictions.\n");
    process.exit(0);
  }
  if (existingUsers.length !== 0 && !resetExisting) {
    throw new Error("Accounts already exist. To replace both accounts, stop the server and run npm run setup:users -- --reset.");
  }

  if (resetExisting && existingUsers.length !== 0) {
    process.stdout.write("Replace the existing HR and admin accounts. Generated workbooks will be kept.\n");
  }
  process.stdout.write("Create the two Daymark accounts. Passwords are hidden and only password hashes are stored.\n\n");
  const hr = await collectAccount("hr");
  let admin = await collectAccount("admin");
  while (admin.username === hr.username) {
    process.stdout.write("The two usernames must be different.\n");
    admin = await collectAccount("admin");
  }

  await writeUsers([hr, admin, ...existingUsers.filter((user) => user.role === "owner" && user.username !== hr.username && user.username !== admin.username)]);
  process.stdout.write("\nCreated one HR account and one admin account.\n");
} catch (error) {
  process.stderr.write(`${error.message}\n`);
  process.exitCode = 1;
}
