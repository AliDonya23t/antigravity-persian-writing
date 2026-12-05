import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'fs';
import os from 'os';
import path from 'path';
import { fileURLToPath } from 'url';
import { createRequire } from 'module';
import { spawnSync } from 'child_process';

import {
    getStatus,
    installGlobalPlugin,
    uninstallGlobalPlugin,
    setProjectSkill
} from '../bin/core.js';

const require = createRequire(import.meta.url);
const vscodeCore = require('../vscode-extension/core.js');

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);
const PACKAGE_ROOT = path.resolve(__dirname, '..');

function makeTempDir(prefix) {
    return fs.mkdtempSync(path.join(os.tmpdir(), prefix));
}

test('plugin manifest follows Antigravity plugin.json schema and ships disabled', () => {
    const manifestPath = path.join(PACKAGE_ROOT, 'plugin', 'plugin.json');
    const manifest = JSON.parse(fs.readFileSync(manifestPath, 'utf8'));

    assert.equal(manifest.name, 'persian-writing');
    assert.equal(manifest.disabled, true);
    assert.ok(manifest.description && manifest.description.length > 10);
    assert.ok(Array.isArray(manifest.suggestedPrompts) && manifest.suggestedPrompts.length === 3);

    const allowedKeys = new Set([
        'name', 'displayName', 'version', 'description',
        'logo', 'suggestedPrompts', 'disabled'
    ]);
    for (const key of Object.keys(manifest)) {
        assert.ok(allowedKeys.has(key), `Unexpected top-level field in plugin.json: ${key}`);
    }

    assert.ok(fs.existsSync(path.join(PACKAGE_ROOT, 'plugin', manifest.logo)));
});

test('portable SKILL.md contains no machine-specific hardcoded paths', () => {
    const skillMdPath = path.join(PACKAGE_ROOT, 'plugin', 'skills', 'persian-writing', 'SKILL.md');
    const content = fs.readFileSync(skillMdPath, 'utf8');
    assert.equal(content.includes('C:\\Users\\'), false);
    assert.equal(content.includes('/Users/'), false);
    assert.equal(content.includes('.gemini\\config\\skills'), false);
    assert.ok(content.includes('<skill-dir>/scripts/md_to_docs.py'));
});

test('installGlobalPlugin installs disabled by default, migrates legacy skill outside skills/, and uninstalls cleanly', () => {
    const tmp = makeTempDir('pw-global-');
    try {
        const geminiConfigDir = path.join(tmp, '.gemini', 'config');
        const legacyDir = path.join(geminiConfigDir, 'skills', 'persian-writing');
        fs.mkdirSync(legacyDir, { recursive: true });
        fs.writeFileSync(path.join(legacyDir, 'SKILL.md'), '# legacy', 'utf8');

        const res = installGlobalPlugin({
            sourcePluginDir: path.join(PACKAGE_ROOT, 'plugin'),
            geminiConfigDir,
            enabled: false,
            migrateLegacy: true
        });

        assert.equal(res.enabled, false);
        assert.equal(res.legacyAction, 'backed-up');
        assert.equal(fs.existsSync(legacyDir), false);
        assert.ok(fs.existsSync(path.join(res.legacyBackupDir, 'SKILL.md')));
        // Backup must stay outside skills/ so Antigravity does not load it
        assert.equal(res.legacyBackupDir.includes(`${path.sep}skills${path.sep}`), false);

        const installedManifest = JSON.parse(
            fs.readFileSync(path.join(res.globalPluginDir, 'plugin.json'), 'utf8')
        );
        assert.equal(installedManifest.disabled, true);

        const status = getStatus({ geminiConfigDir, packageRoot: PACKAGE_ROOT, cwd: tmp });
        assert.equal(status.globalPluginInstalled, true);
        assert.equal(status.globalPluginEnabled, false);
        assert.equal(status.legacySkillExists, false);

        const uninst = uninstallGlobalPlugin({ geminiConfigDir });
        assert.equal(uninst.removed, true);
        assert.equal(fs.existsSync(res.globalPluginDir), false);
    } finally {
        fs.rmSync(tmp, { recursive: true, force: true });
    }
});

test('setProjectSkill toggles project .agents/skills/persian-writing without deleting sibling skills', () => {
    const tmp = makeTempDir('pw-proj-');
    try {
        const sourceSkillDir = path.join(PACKAGE_ROOT, 'plugin', 'skills', 'persian-writing');
        const siblingSkillDir = path.join(tmp, '.agents', 'skills', 'other-skill');
        fs.mkdirSync(siblingSkillDir, { recursive: true });
        fs.writeFileSync(path.join(siblingSkillDir, 'SKILL.md'), '# keep me', 'utf8');

        const en = setProjectSkill({ projectDir: tmp, sourceSkillDir, mode: 'enable' });
        assert.equal(en.active, true);
        assert.ok(fs.existsSync(path.join(en.targetDir, 'SKILL.md')));

        const dis = setProjectSkill({ projectDir: tmp, sourceSkillDir, mode: 'disable' });
        assert.equal(dis.active, false);
        assert.equal(fs.existsSync(dis.targetDir), false);
        assert.ok(fs.existsSync(path.join(siblingSkillDir, 'SKILL.md')));

        // When no sibling skills exist, empty .agents/skills and .agents are cleaned up
        fs.rmSync(siblingSkillDir, { recursive: true, force: true });
        setProjectSkill({ projectDir: tmp, sourceSkillDir, mode: 'enable' });
        setProjectSkill({ projectDir: tmp, sourceSkillDir, mode: 'disable' });
        assert.equal(fs.existsSync(path.join(tmp, '.agents')), false);
    } finally {
        fs.rmSync(tmp, { recursive: true, force: true });
    }
});

test('vscode-extension core enables/disables workspace skill and respects config.json override', () => {
    const tmp = makeTempDir('pw-vsix-');
    try {
        const sourceSkillDir = path.join(PACKAGE_ROOT, 'plugin', 'skills', 'persian-writing');
        assert.equal(vscodeCore.isSkillEnabledInWorkspace(tmp), false);

        vscodeCore.enableSkillInWorkspace(tmp, sourceSkillDir);
        assert.equal(vscodeCore.isSkillEnabledInWorkspace(tmp), true);

        vscodeCore.disableSkillInWorkspace(tmp, { autoCleanupEmptyDirs: true });
        assert.equal(vscodeCore.isSkillEnabledInWorkspace(tmp), false);
        assert.equal(fs.existsSync(path.join(tmp, '.agents')), false);

        const geminiDir = path.join(tmp, '.gemini', 'config');
        installGlobalPlugin({
            sourcePluginDir: path.join(PACKAGE_ROOT, 'plugin'),
            geminiConfigDir: geminiDir,
            enabled: false
        });
        assert.deepEqual(vscodeCore.getGlobalPluginState(geminiDir), {
            installed: true,
            enabled: false,
            hasLegacySkill: false
        });

        fs.writeFileSync(
            path.join(geminiDir, 'config.json'),
            JSON.stringify({ plugins: { 'persian-writing': { enabled: true } } }),
            'utf8'
        );
        assert.equal(vscodeCore.getGlobalPluginState(geminiDir).enabled, true);
    } finally {
        fs.rmSync(tmp, { recursive: true, force: true });
    }
});

test('CLI supports --help and enable/disable --project end-to-end', () => {
    const cliPath = path.join(PACKAGE_ROOT, 'bin', 'index.js');
    const helpRes = spawnSync(process.execPath, [cliPath, '--help'], { encoding: 'utf8' });
    assert.equal(helpRes.status, 0);
    assert.ok(helpRes.stdout.includes('antigravity-persian-writing'));

    const tmp = makeTempDir('pw-cli-e2e-');
    try {
        const en = spawnSync(process.execPath, [cliPath, 'enable', '--project', tmp], { encoding: 'utf8' });
        assert.equal(en.status, 0, en.stderr);
        assert.ok(fs.existsSync(path.join(tmp, '.agents', 'skills', 'persian-writing', 'SKILL.md')));

        const dis = spawnSync(process.execPath, [cliPath, 'disable', '--project', tmp], { encoding: 'utf8' });
        assert.equal(dis.status, 0, dis.stderr);
        assert.equal(fs.existsSync(path.join(tmp, '.agents')), false);
    } finally {
        fs.rmSync(tmp, { recursive: true, force: true });
    }
});
