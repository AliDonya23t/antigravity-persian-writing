import fs from 'fs';
import path from 'path';
import { fileURLToPath } from 'url';
import { copyDirFiltered, runCliCommand } from '../bin/core.js';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);
const ROOT = path.resolve(__dirname, '..');

const sourceSkill = path.join(ROOT, 'plugin', 'skills', 'persian-writing');
const extDir = path.join(ROOT, 'vscode-extension');
const bundledSkill = path.join(extDir, 'bundled-skill');
const distDir = path.join(ROOT, 'dist');

if (!fs.existsSync(path.join(sourceSkill, 'SKILL.md'))) {
    throw new Error(`Canonical skill missing at ${sourceSkill}`);
}

fs.rmSync(bundledSkill, { recursive: true, force: true });
copyDirFiltered(sourceSkill, bundledSkill);

const extPkg = JSON.parse(fs.readFileSync(path.join(extDir, 'package.json'), 'utf8'));
const vsixName = `persian-writing-vscode-${extPkg.version}.vsix`;
fs.mkdirSync(distDir, { recursive: true });
const outVsix = path.join(distDir, vsixName);
fs.rmSync(outVsix, { force: true });

const npxCmd = process.platform === 'win32' ? 'npx.cmd' : 'npx';
const res = runCliCommand(
    npxCmd,
    ['--yes', '@vscode/vsce', 'package', '--allow-missing-repository', '--out', outVsix],
    { cwd: extDir, timeout: 120000 }
);

if (res.status !== 0) {
    console.error(res.stdout || '');
    console.error(res.stderr || '');
    throw new Error(`vsce package failed with exit code ${res.status}`);
}

console.log(`Built VSIX: ${outVsix}`);
