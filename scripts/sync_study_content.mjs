#!/usr/bin/env node
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const envPath = path.resolve(__dirname, '..', '.env');

function loadEnv(p) {
  const out = {};
  if (!fs.existsSync(p)) return out;
  for (const line of fs.readFileSync(p, 'utf8').split(/\r?\n/)) {
    const m = line.match(/^\s*([A-Za-z_][A-Za-z0-9_]*)\s*=\s*(.*)\s*$/);
    if (m) out[m[1]] = m[2].replace(/^['"]|['"]$/g, '');
  }
  return out;
}

const env = loadEnv(envPath);
const deployId = process.env.CLASP_DEPLOYMENT_ID || env.CLASP_DEPLOYMENT_ID || '';
const token = process.env.STUDYHUB_TOKEN || env.STUDYHUB_TOKEN || '';
const apiUrl = process.env.STUDYHUB_API_URL || (deployId ? `https://script.google.com/macros/s/${deployId}/exec` : '');

if (!apiUrl || !token) {
  console.error('Missing STUDYHUB_API_URL/CLASP_DEPLOYMENT_ID or STUDYHUB_TOKEN in StudyHub/.env');
  process.exit(2);
}

const args = process.argv.slice(2);
if (args.includes('--get')) {
  const url = `${apiUrl}?token=${encodeURIComponent(token)}&t=${Date.now()}`;
  const res = await fetch(url);
  if (!res.ok) throw new Error(`HTTP ${res.status}`);
  console.log(JSON.stringify(await res.json(), null, 2));
} else if (args.includes('--post')) {
  const idx = args.indexOf('--post');
  const file = args[idx + 1];
  if (!file) throw new Error('Usage: --post <payload.json>');
  const body = JSON.parse(fs.readFileSync(file, 'utf8'));
  body.token = token;
  if (!body.action) body.action = 'upsert_study_content';
  const res = await fetch(apiUrl, {
    method: 'POST',
    headers: { 'Content-Type': 'text/plain;charset=utf-8' },
    body: JSON.stringify(body),
  });
  if (!res.ok) throw new Error(`HTTP ${res.status}`);
  console.log(JSON.stringify(await res.json(), null, 2));
} else {
  console.error('Usage: node sync_study_content.mjs --get | --post <payload.json>');
  process.exit(1);
}
