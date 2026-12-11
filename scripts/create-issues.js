'use strict';
// Creates one GitHub issue per "## " section of docs/BACKLOG.md, with its labels.
// Needs the GitHub CLI, logged in: `gh auth login`. Safe to run again: issues whose
// title already exists (open or closed) are skipped.
//
//   node scripts/create-issues.js            create the issues
//   node scripts/create-issues.js --dry-run  only list what would be created
const fs = require('node:fs');
const path = require('node:path');
const { execFileSync } = require('node:child_process');

const dryRun = process.argv.includes('--dry-run');
const text = fs.readFileSync(path.join(__dirname, '..', 'docs', 'BACKLOG.md'), 'utf8');

const COLORS = {
  bug: 'd73a4a', feature: '0e8a16', performance: 'fbca04', testing: '5319e7', infra: '1d76db',
  docs: '0075ca', licensing: 'b60205', ux: 'c5def5', engine: 'bfdadc', app: 'd4c5f9', installer: 'fef2c0',
  P1: 'b60205', P2: 'd93f0b', P3: 'c2e0c6', 'competitor-gap': 'f9d0c4', 'needs-verification': 'e4e669',
};

const issues = [];
for (const section of text.split(/^## /m).slice(1)) {
  const [titleLine, ...rest] = section.split('\n');
  const title = titleLine.trim();
  if (/^Competitors\b/.test(title)) continue;
  const labelLine = rest.find((l) => l.startsWith('Labels:'));
  const labels = labelLine ? labelLine.slice('Labels:'.length).split(',').map((l) => l.trim()).filter(Boolean) : [];
  const body = rest.filter((l) => l !== labelLine).join('\n').replace(/\n---\s*$/, '').trim()
    + '\n\n_From [docs/BACKLOG.md](../blob/main/docs/BACKLOG.md)._';
  issues.push({ title, labels, body });
}

const gh = (args, input) => execFileSync('gh', args, { input, encoding: 'utf8', stdio: ['pipe', 'pipe', 'inherit'] });

if (dryRun) {
  for (const i of issues) console.log(`${i.title}  [${i.labels.join(', ')}]`);
  console.log(`\n${issues.length} issues`);
  process.exit(0);
}

try {
  gh(['auth', 'status']);
} catch {
  console.error('The GitHub CLI is not logged in. Run "gh auth login" first.');
  process.exit(1);
}

for (const label of new Set(issues.flatMap((i) => i.labels))) {
  gh(['label', 'create', label, '--color', COLORS[label] ?? 'ededed', '--force']);
}

const existing = new Set(JSON.parse(gh(['issue', 'list', '--state', 'all', '--limit', '1000', '--json', 'title'])).map((i) => i.title));
let made = 0;
for (const issue of issues) {
  if (existing.has(issue.title)) { console.log(`skip (exists): ${issue.title}`); continue; }
  const args = ['issue', 'create', '--title', issue.title, '--body-file', '-'];
  for (const label of issue.labels) args.push('--label', label);
  console.log(gh(args, issue.body).trim());
  made++;
}
console.log(`\nCreated ${made} issues, skipped ${issues.length - made}.`);
