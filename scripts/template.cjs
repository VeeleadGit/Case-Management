#!/usr/bin/env node
// Sets the repo and version everywhere they are needed, rebuilds infra/azuredeploy.json, and prints the links.
// Usage: node scripts/template.cjs <owner>/<repo> <tag>
//   example: node scripts/template.cjs contoso/case-mail-template v1.0.0
// Then: commit, push, create the tag; the release workflow does the rest.
const fs = require("fs");
const { execFileSync } = require("child_process");

const [repo, tag] = process.argv.slice(2);
if (!/^[\w.-]+\/[\w.-]+$/.test(repo || "") || !/^v\d+\.\d+\.\d+$/.test(tag || "")) {
  console.error("Usage: node scripts/template.cjs <owner>/<repo> <vX.Y.Z>");
  process.exit(1);
}
const repoName = repo.split("/")[1];
const before = JSON.parse(fs.readFileSync("infra/release.json", "utf8"));
const editJson = (file, change) => {
  const json = JSON.parse(fs.readFileSync(file, "utf8"));
  change(json);
  fs.writeFileSync(file, JSON.stringify(json, null, 2) + "\n");
};
editJson("infra/release.json", (r) => Object.assign(r, { repo, tag }));
editJson("installer/installer.config.json", (c) => Object.assign(c, {
  templateVersion: tag,
  templateUrl: `https://raw.githubusercontent.com/${repo}/${tag}/infra/azuredeploy.json`,
}));
execFileSync("az", ["bicep", "build", "--file", "infra/main.bicep", "--outfile", "infra/azuredeploy.json"], { stdio: "inherit", shell: true });

// Keep the links in the README and the docs in step.
for (const file of ["README.md", ...fs.readdirSync("docs").filter((f) => f.endsWith(".md")).map((f) => `docs/${f}`)]) {
  const text = fs.readFileSync(file, "utf8");
  const next = text
    .split(before.repo).join(repo)
    .split(encodeURIComponent(before.repo)).join(encodeURIComponent(repo))
    .split(before.tag).join(tag);
  if (next !== text) fs.writeFileSync(file, next);
}

const owner = repo.split("/")[0].toLowerCase();
console.log("\nSetup page (the SPFx Azure setup button opens this, with ?site=<site address>&tenant=<tenant id>):");
console.log(`https://${owner}.github.io/${repoName}/installer/`);
