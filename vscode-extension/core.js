'use strict';

const fs = require('fs');
const path = require('path');
const os = require('os');

const SKILL_DIR_NAME = 'persian-writing';

function getWorkspaceSkillDir(workspacePath) {
    return path.join(workspacePath, '.agents', 'skills', SKILL_DIR_NAME);
}

function isSkillEnabledInWorkspace(workspacePath) {
    if (!workspacePath) return false;
    return fs.existsSync(path.join(getWorkspaceSkillDir(workspacePath), 'SKILL.md'));
}

function copyDirRecursive(srcDir, destDir) {
    fs.mkdirSync(destDir, { recursive: true });
    const entries = fs.readdirSync(srcDir, { withFileTypes: true });
    for (const entry of entries) {
        if (entry.name === '__pycache__' || entry.name.endsWith('.pyc')) continue;
        const srcPath = path.join(srcDir, entry.name);
        const destPath = path.join(destDir, entry.name);
        if (entry.isDirectory()) {
            copyDirRecursive(srcPath, destPath);
        } else if (entry.isFile()) {
            fs.copyFileSync(srcPath, destPath);
        }
    }
}

function enableSkillInWorkspace(workspacePath, bundledSkillDir) {
    const skillMd = path.join(bundledSkillDir, 'SKILL.md');
    if (!fs.existsSync(skillMd)) {
        throw new Error(`Bundled skill not found at ${skillMd}`);
    }
    const targetDir = getWorkspaceSkillDir(workspacePath);
    fs.rmSync(targetDir, { recursive: true, force: true });
    copyDirRecursive(bundledSkillDir, targetDir);
    return targetDir;
}

function removeDirIfEmpty(dirPath) {
    if (!fs.existsSync(dirPath)) return false;
    if (fs.readdirSync(dirPath).length === 0) {
        fs.rmdirSync(dirPath);
        return true;
    }
    return false;
}

function disableSkillInWorkspace(workspacePath, { autoCleanupEmptyDirs = true } = {}) {
    const targetDir = getWorkspaceSkillDir(workspacePath);
    const existed = fs.existsSync(targetDir);
    fs.rmSync(targetDir, { recursive: true, force: true });
    if (autoCleanupEmptyDirs) {
        const skillsDir = path.join(workspacePath, '.agents', 'skills');
        const agentsDir = path.join(workspacePath, '.agents');
        removeDirIfEmpty(skillsDir);
        removeDirIfEmpty(agentsDir);
    }
    return existed;
}

function readJsonSafe(filePath) {
    if (!fs.existsSync(filePath)) return null;
    try {
        return JSON.parse(fs.readFileSync(filePath, 'utf8'));
    } catch (_) {
        return null;
    }
}

function getDefaultGeminiConfigDir() {
    return path.join(os.homedir(), '.gemini', 'config');
}

function getGlobalPluginState(geminiConfigDir = getDefaultGeminiConfigDir()) {
    const pluginManifestPath = path.join(geminiConfigDir, 'plugins', SKILL_DIR_NAME, 'plugin.json');
    const legacySkillPath = path.join(geminiConfigDir, 'skills', SKILL_DIR_NAME, 'SKILL.md');
    const configPath = path.join(geminiConfigDir, 'config.json');

    const manifest = readJsonSafe(pluginManifestPath);
    const installed = Boolean(manifest);
    const hasLegacySkill = fs.existsSync(legacySkillPath);

    let enabled = false;
    if (installed) {
        const cfg = readJsonSafe(configPath);
        const pluginEntry = cfg && cfg.plugins && cfg.plugins[SKILL_DIR_NAME];
        if (pluginEntry && typeof pluginEntry.enabled === 'boolean') {
            enabled = pluginEntry.enabled;
        } else {
            enabled = manifest.disabled !== true;
        }
    }

    return {
        installed,
        enabled,
        hasLegacySkill
    };
}

module.exports = {
    SKILL_DIR_NAME,
    getWorkspaceSkillDir,
    isSkillEnabledInWorkspace,
    enableSkillInWorkspace,
    disableSkillInWorkspace,
    getDefaultGeminiConfigDir,
    getGlobalPluginState
};
