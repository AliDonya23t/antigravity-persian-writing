import fs from 'fs';
import os from 'os';
import path from 'path';
import { spawnSync } from 'child_process';

export const PLUGIN_NAME = 'persian-writing';
export const VSIX_ID = 'persian-writing.antigravity-persian-writing';

export function copyDirFiltered(srcDir, destDir) {
    fs.mkdirSync(destDir, { recursive: true });
    for (const entry of fs.readdirSync(srcDir, { withFileTypes: true })) {
        if (entry.name === '__pycache__' || entry.name.endsWith('.pyc')) continue;
        const srcPath = path.join(srcDir, entry.name);
        const destPath = path.join(destDir, entry.name);
        if (entry.isDirectory()) {
            copyDirFiltered(srcPath, destPath);
        } else if (entry.isFile()) {
            fs.copyFileSync(srcPath, destPath);
        }
    }
}

export function removeDirIfEmpty(dirPath) {
    if (!fs.existsSync(dirPath)) return false;
    if (fs.readdirSync(dirPath).length === 0) {
        fs.rmdirSync(dirPath);
        return true;
    }
    return false;
}

export function readJsonSafe(filePath) {
    if (!fs.existsSync(filePath)) return null;
    try {
        return JSON.parse(fs.readFileSync(filePath, 'utf8'));
    } catch {
        return null;
    }
}

export function getDefaultGeminiConfigDir() {
    return path.join(os.homedir(), '.gemini', 'config');
}

export function resolvePaths({
    geminiConfigDir = getDefaultGeminiConfigDir(),
    packageRoot,
    cwd = process.cwd()
}) {
    const sourcePluginDir = path.join(packageRoot, 'plugin');
    return {
        geminiConfigDir,
        globalPluginDir: path.join(geminiConfigDir, 'plugins', PLUGIN_NAME),
        legacySkillDir: path.join(geminiConfigDir, 'skills', PLUGIN_NAME),
        legacyBackupDir: path.join(geminiConfigDir, `${PLUGIN_NAME}.legacy-backup`),
        configJsonPath: path.join(geminiConfigDir, 'config.json'),
        projectSkillDir: path.join(cwd, '.agents', 'skills', PLUGIN_NAME),
        sourcePluginDir,
        sourceSkillDir: path.join(sourcePluginDir, 'skills', PLUGIN_NAME),
        requirementsPath: path.join(sourcePluginDir, 'requirements.txt')
    };
}

export function findVsixPath(packageRoot) {
    const distDir = path.join(packageRoot, 'dist');
    if (!fs.existsSync(distDir)) return null;
    const files = fs.readdirSync(distDir)
        .filter((f) => f.endsWith('.vsix'))
        .sort()
        .reverse();
    return files.length > 0 ? path.join(distDir, files[0]) : null;
}

export function getStatus({ geminiConfigDir, packageRoot, cwd = process.cwd() }) {
    const p = resolvePaths({ geminiConfigDir, packageRoot, cwd });
    const manifestPath = path.join(p.globalPluginDir, 'plugin.json');
    const manifest = readJsonSafe(manifestPath);
    const globalPluginInstalled = Boolean(manifest);

    let globalPluginEnabled = false;
    let configOverride = null;
    if (globalPluginInstalled) {
        const cfg = readJsonSafe(p.configJsonPath);
        const entry = cfg?.plugins?.[PLUGIN_NAME];
        if (entry && typeof entry.enabled === 'boolean') {
            configOverride = entry.enabled;
            globalPluginEnabled = entry.enabled;
        } else {
            globalPluginEnabled = manifest.disabled !== true;
        }
    }

    const legacySkillExists = fs.existsSync(path.join(p.legacySkillDir, 'SKILL.md'));
    const projectSkillEnabled = fs.existsSync(path.join(p.projectSkillDir, 'SKILL.md'));
    const vsixPath = findVsixPath(packageRoot);

    return {
        paths: p,
        globalPluginInstalled,
        globalPluginEnabled,
        configOverride,
        legacySkillExists,
        projectSkillEnabled,
        vsixPath
    };
}

export function installGlobalPlugin({
    sourcePluginDir,
    geminiConfigDir = getDefaultGeminiConfigDir(),
    enabled = false,
    migrateLegacy = false,
    removeLegacy = false
}) {
    const srcManifestPath = path.join(sourcePluginDir, 'plugin.json');
    const srcSkillMd = path.join(sourcePluginDir, 'skills', PLUGIN_NAME, 'SKILL.md');
    if (!fs.existsSync(srcManifestPath) || !fs.existsSync(srcSkillMd)) {
        throw new Error(`Invalid plugin bundle at ${sourcePluginDir}`);
    }

    const p = resolvePaths({ geminiConfigDir, packageRoot: path.dirname(sourcePluginDir) });
    fs.mkdirSync(path.dirname(p.globalPluginDir), { recursive: true });
    fs.rmSync(p.globalPluginDir, { recursive: true, force: true });
    copyDirFiltered(sourcePluginDir, p.globalPluginDir);

    const installedManifestPath = path.join(p.globalPluginDir, 'plugin.json');
    const manifest = JSON.parse(fs.readFileSync(installedManifestPath, 'utf8'));
    manifest.disabled = !enabled;
    fs.writeFileSync(installedManifestPath, JSON.stringify(manifest, null, 2) + '\n', 'utf8');

    const verifiedSkill = path.join(p.globalPluginDir, 'skills', PLUGIN_NAME, 'SKILL.md');
    if (!fs.existsSync(verifiedSkill)) {
        throw new Error('Verification failed: SKILL.md missing in installed plugin.');
    }

    let legacyAction = 'none';
    if (fs.existsSync(p.legacySkillDir)) {
        if (removeLegacy) {
            fs.rmSync(p.legacySkillDir, { recursive: true, force: true });
            legacyAction = 'removed';
        } else if (migrateLegacy) {
            fs.rmSync(p.legacyBackupDir, { recursive: true, force: true });
            copyDirFiltered(p.legacySkillDir, p.legacyBackupDir);
            fs.rmSync(p.legacySkillDir, { recursive: true, force: true });
            legacyAction = 'backed-up';
        } else {
            legacyAction = 'kept-warning';
        }
    }

    const cfg = readJsonSafe(p.configJsonPath);
    const configOverride = typeof cfg?.plugins?.[PLUGIN_NAME]?.enabled === 'boolean'
        ? cfg.plugins[PLUGIN_NAME].enabled
        : null;

    return {
        globalPluginDir: p.globalPluginDir,
        enabled,
        configOverride,
        legacyAction,
        legacyBackupDir: p.legacyBackupDir,
        legacySkillDir: p.legacySkillDir
    };
}

export function uninstallGlobalPlugin({ geminiConfigDir = getDefaultGeminiConfigDir() } = {}) {
    const p = resolvePaths({ geminiConfigDir, packageRoot: '.' });
    if (!fs.existsSync(p.globalPluginDir)) {
        return { removed: false, globalPluginDir: p.globalPluginDir };
    }
    fs.rmSync(p.globalPluginDir, { recursive: true, force: true });
    return { removed: true, globalPluginDir: p.globalPluginDir };
}

export function setProjectSkill({
    projectDir,
    sourceSkillDir,
    mode = 'toggle',
    autoCleanupEmptyDirs = true
}) {
    const targetDir = path.join(projectDir, '.agents', 'skills', PLUGIN_NAME);
    const currentlyActive = fs.existsSync(path.join(targetDir, 'SKILL.md'));
    const wantActive = mode === 'enable' ? true : mode === 'disable' ? false : !currentlyActive;

    if (wantActive) {
        if (!fs.existsSync(path.join(sourceSkillDir, 'SKILL.md'))) {
            throw new Error(`Source skill not found at ${sourceSkillDir}`);
        }
        fs.rmSync(targetDir, { recursive: true, force: true });
        copyDirFiltered(sourceSkillDir, targetDir);
        return { active: true, targetDir };
    }

    fs.rmSync(targetDir, { recursive: true, force: true });
    if (autoCleanupEmptyDirs) {
        removeDirIfEmpty(path.join(projectDir, '.agents', 'skills'));
        removeDirIfEmpty(path.join(projectDir, '.agents'));
    }
    return { active: false, targetDir };
}

export function checkPythonDeps() {
    const candidates = process.platform === 'win32'
        ? [['python', []], ['py', ['-3']], ['python3', []]]
        : [['python3', []], ['python', []]];

    let sawPython = false;
    let firstPython = null;
    for (const [cmd, prefix] of candidates) {
        const res = spawnSync(cmd, [...prefix, '-c', 'import docx, pymupdf, yaml; print("OK")'], {
            encoding: 'utf8',
            timeout: 5000
        });
        if (res.error && res.error.code === 'ENOENT') continue;
        sawPython = true;
        if (!firstPython) firstPython = { cmd, prefix };
        if (res.status === 0 && String(res.stdout).trim().startsWith('OK')) {
            return { ok: true, sawPython: true, cmd, prefix };
        }
    }
    return {
        ok: false,
        sawPython,
        cmd: firstPython?.cmd ?? null,
        prefix: firstPython?.prefix ?? []
    };
}

export function installPythonDeps(pythonInfo, requirementsPath) {
    if (!pythonInfo?.cmd) {
        return { ok: false, error: 'Python 3 executable not found on PATH.' };
    }
    const res = spawnSync(
        pythonInfo.cmd,
        [...pythonInfo.prefix, '-m', 'pip', 'install', '-r', requirementsPath],
        { stdio: 'inherit' }
    );
    return { ok: res.status === 0, status: res.status };
}

export function commandExists(name) {
    const locator = process.platform === 'win32' ? 'where' : 'which';
    const res = spawnSync(locator, [name], { encoding: 'utf8', timeout: 3000 });
    return res.status === 0 && Boolean(res.stdout.trim());
}

export function runCliCommand(cmd, args, options = {}) {
    const spawnOpts = {
        encoding: 'utf8',
        timeout: 60000,
        ...options
    };
    if (process.platform === 'win32') {
        return spawnSync('cmd.exe', ['/d', '/s', '/c', cmd, ...args], spawnOpts);
    }
    return spawnSync(cmd, args, spawnOpts);
}

export function detectIdeClis() {
    return ['agy', 'antigravity', 'code'].filter((c) => commandExists(c));
}
