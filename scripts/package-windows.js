import { spawnSync } from "node:child_process";
import { promises as fs } from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { build } from "esbuild";

const scriptDirectory = path.dirname(fileURLToPath(import.meta.url));
const projectDirectory = path.resolve(scriptDirectory, "..");
const releaseDirectory = path.join(projectDirectory, "release");
const zipPath = path.join(releaseDirectory, "DaymarkAttendance.zip");

await fs.access(path.join(projectDirectory, "dist", "index.html"));
await fs.mkdir(releaseDirectory, { recursive: true });
const resolvedRelease = await fs.realpath(releaseDirectory);
const stagingDirectory = await fs.mkdtemp(path.join(resolvedRelease, ".daymark-package-"));
const packageDirectory = path.join(stagingDirectory, "app");
const stagedArchive = path.join(stagingDirectory, "setup.zip");
try {
  await Promise.all(["server", "scripts", "runtime", "node_modules", "dist"].map((directory) =>
    fs.mkdir(path.join(packageDirectory, directory), { recursive: true }),
  ));
  await Promise.all([
    fs.cp(path.join(projectDirectory, "dist", "assets"), path.join(packageDirectory, "dist", "assets"), { recursive: true }),
    ...["index.html", "attendance-template.xlsx", "simplified-report-template.xlsx"].map((name) =>
      fs.copyFile(path.join(projectDirectory, "dist", name), path.join(packageDirectory, "dist", name)),
    ),
    fs.cp(path.join(projectDirectory, "node_modules", "dotenv"), path.join(packageDirectory, "node_modules", "dotenv"), { recursive: true }),
    fs.copyFile(process.execPath, path.join(packageDirectory, "runtime", "node.exe")),
    ...["Start-Daymark.bat", "Start-Daymark-HR.bat"].map((name) =>
      fs.copyFile(path.join(projectDirectory, name), path.join(packageDirectory, name)),
    ),
    fs.copyFile(path.join(projectDirectory, "Setup-Daymark-Accounts.bat"), path.join(packageDirectory, "Setup-Daymark-Accounts.bat")),
    fs.copyFile(path.join(projectDirectory, "PORTABLE-README.txt"), path.join(packageDirectory, "README.txt")),
  ]);

  await Promise.all([
    build({
      entryPoints: [path.join(projectDirectory, "server", "index.js")],
      outfile: path.join(packageDirectory, "server", "server.bundle.mjs"),
      bundle: true,
      platform: "node",
      format: "esm",
      target: "node22",
      // Daymark opens local Excel files and does not use the optional S3 reader.
      external: ["dotenv", "@aws-sdk/client-s3"],
      banner: {
        js: "import { createRequire as __createRequire } from 'node:module'; const require = __createRequire(import.meta.url);",
      },
    }),
    build({
      entryPoints: [path.join(projectDirectory, "scripts", "setup-users.js")],
      outfile: path.join(packageDirectory, "scripts", "setup-users.bundle.mjs"),
      bundle: true,
      platform: "node",
      format: "esm",
      target: "node22",
      external: ["dotenv"],
    }),
  ]);

  const quotePowerShell = (value) => "'" + value.replace(/'/g, "''") + "'";
  const command = "$ErrorActionPreference = 'Stop'\n" +
    "Add-Type -AssemblyName System.IO.Compression.FileSystem\n" +
    "[System.IO.Compression.ZipFile]::CreateFromDirectory(" + quotePowerShell(packageDirectory) + ", " +
    quotePowerShell(stagedArchive) + ", [System.IO.Compression.CompressionLevel]::Optimal, $false)";
  const archiveResult = spawnSync("powershell.exe", ["-NoProfile", "-NonInteractive", "-Command", command], {
    encoding: "utf8",
  });
  if (archiveResult.status !== 0) {
    throw new Error(archiveResult.stderr || archiveResult.error?.message || "Could not create the Windows ZIP package.");
  }

  await fs.rename(stagedArchive, zipPath);
  const archive = await fs.stat(zipPath);
  console.log("Created " + zipPath + " (" + Math.ceil(archive.size / (1024 * 1024)) + " MB).");
} finally {
  const resolvedStaging = await fs.realpath(stagingDirectory);
  if (path.dirname(resolvedStaging) !== resolvedRelease || !path.basename(resolvedStaging).startsWith(".daymark-package-")) {
    throw new Error("The packaging folder resolved outside the release directory.");
  }
  await fs.rm(resolvedStaging, { recursive: true, force: true });
}
