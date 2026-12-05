'use strict';

const vscode = require('vscode');
const path = require('path');
const { execFile } = require('child_process');
const {
    getWorkspaceSkillDir,
    isSkillEnabledInWorkspace,
    enableSkillInWorkspace,
    disableSkillInWorkspace,
    getGlobalPluginState
} = require('./core');

function getConfig() {
    const cfg = vscode.workspace.getConfiguration('persianWriting');
    return {
        autoCleanupEmptyDirs: cfg.get('autoCleanupEmptyDirs', true),
        showNotifications: cfg.get('showNotifications', true)
    };
}

function getBundledSkillDir(context) {
    return path.join(context.extensionPath, 'bundled-skill');
}

function probePythonDeps() {
    const candidates = process.platform === 'win32'
        ? [['python', ['-c', 'import docx, pymupdf, yaml; print("OK")']], ['py', ['-3', '-c', 'import docx, pymupdf, yaml; print("OK")']]]
        : [['python3', ['-c', 'import docx, pymupdf, yaml; print("OK")']], ['python', ['-c', 'import docx, pymupdf, yaml; print("OK")']]];

    return new Promise((resolve) => {
        let index = 0;
        let sawPython = false;
        let lastError = '';

        function next() {
            if (index >= candidates.length) {
                resolve({ ok: false, sawPython, pythonCmd: null, error: lastError });
                return;
            }
            const [cmd, args] = candidates[index++];
            execFile(cmd, args, { timeout: 5000 }, (err, stdout, stderr) => {
                if (!err && String(stdout).trim().startsWith('OK')) {
                    resolve({ ok: true, sawPython: true, pythonCmd: cmd, error: '' });
                    return;
                }
                if (err && err.code !== 'ENOENT') {
                    sawPython = true;
                    lastError = String(stderr || err.message || '').trim();
                }
                next();
            });
        }
        next();
    });
}

function activate(context) {
    const statusBar = vscode.window.createStatusBarItem(vscode.StatusBarAlignment.Right, 100);
    statusBar.command = 'persianWriting.toggle';
    context.subscriptions.push(statusBar);

    function refreshStatusBar() {
        const folders = vscode.workspace.workspaceFolders || [];
        const globalState = getGlobalPluginState();
        const globalNote = globalState.enabled
            ? '\nGlobal Antigravity plugin is also ON (loaded across all projects).'
            : globalState.hasLegacySkill
                ? '\nWarning: Legacy standalone skill exists in ~/.gemini/config/skills/persian-writing.'
                : '';

        if (folders.length === 0) {
            statusBar.text = '$(book) Persian: No Folder';
            statusBar.backgroundColor = undefined;
            statusBar.tooltip = `Open a project folder to toggle Persian Writing per project.${globalNote}\nClick to open menu.`;
            statusBar.show();
            return;
        }

        const activeCount = folders.filter((f) => isSkillEnabledInWorkspace(f.uri.fsPath)).length;
        if (activeCount > 0) {
            statusBar.text = folders.length > 1
                ? `$(check) Persian: ON (${activeCount}/${folders.length})`
                : '$(check) Persian: ON';
            statusBar.backgroundColor = new vscode.ThemeColor('statusBarItem.prominentBackground');
            statusBar.tooltip = `Persian Writing Skill is ACTIVE in this project.\nClick to turn OFF and stop token usage.${globalNote}`;
        } else {
            statusBar.text = '$(circle-outline) Persian: OFF';
            statusBar.backgroundColor = undefined;
            statusBar.tooltip = `Persian Writing Skill is OFF in this project (0 tokens used).\nClick to turn ON (.agents/skills/persian-writing).${globalNote}`;
        }
        statusBar.show();
    }

    async function applyToFolders(mode) {
        const folders = vscode.workspace.workspaceFolders || [];
        if (folders.length === 0) {
            await vscode.commands.executeCommand('persianWriting.menu');
            return;
        }

        let targets = folders;
        if (folders.length > 1) {
            const items = folders.map((f) => {
                const active = isSkillEnabledInWorkspace(f.uri.fsPath);
                return {
                    label: `${active ? '$(check)' : '$(circle-outline)'} ${f.name}`,
                    description: active ? 'Active — click to disable' : 'Off (0 tokens) — click to enable',
                    folder: f
                };
            });
            if (mode === 'toggle') {
                items.push({ label: '$(pass-filled) Enable All Workspace Folders', action: 'enableAll' });
                items.push({ label: '$(circle-slash) Disable All Workspace Folders', action: 'disableAll' });
            }
            const pick = await vscode.window.showQuickPick(items, {
                placeHolder: 'Select project folder for Persian Writing skill'
            });
            if (!pick) return;
            if (pick.action === 'enableAll') {
                mode = 'enable';
            } else if (pick.action === 'disableAll') {
                mode = 'disable';
            } else {
                targets = [pick.folder];
            }
        }

        const { autoCleanupEmptyDirs, showNotifications } = getConfig();
        const bundledDir = getBundledSkillDir(context);
        let enabledNames = [];
        let disabledNames = [];

        for (const folder of targets) {
            const wsPath = folder.uri.fsPath;
            const currentlyOn = isSkillEnabledInWorkspace(wsPath);
            const wantOn = mode === 'enable' ? true : mode === 'disable' ? false : !currentlyOn;
            if (wantOn) {
                enableSkillInWorkspace(wsPath, bundledDir);
                enabledNames.push(folder.name);
            } else {
                disableSkillInWorkspace(wsPath, { autoCleanupEmptyDirs });
                disabledNames.push(folder.name);
            }
        }

        refreshStatusBar();

        if (showNotifications) {
            if (enabledNames.length > 0 && disabledNames.length === 0) {
                vscode.window.showInformationMessage(
                    `Persian Writing ON for ${enabledNames.join(', ')} (.agents/skills/persian-writing).`
                );
            } else if (disabledNames.length > 0 && enabledNames.length === 0) {
                vscode.window.showInformationMessage(
                    `Persian Writing OFF for ${disabledNames.join(', ')} (0 tokens used).`
                );
            }
        }
    }

    async function checkDepsCommand() {
        const res = await probePythonDeps();
        if (res.ok) {
            vscode.window.showInformationMessage(
                `Persian Writing DOCX/PDF tools are ready (${res.pythonCmd}: python-docx, pymupdf, PyYAML detected).`
            );
            return;
        }
        const msg = res.sawPython
            ? 'Persian Writing needs Python packages (python-docx, pymupdf, PyYAML) for Word/PDF generation.'
            : 'Python 3 was not detected on PATH. Install Python 3 and run: pip install python-docx pymupdf PyYAML';
        const action = await vscode.window.showWarningMessage(msg, 'Install via Terminal');
        if (action === 'Install via Terminal') {
            const term = vscode.window.createTerminal('Persian Writing Setup');
            term.show();
            term.sendText('python -m pip install python-docx pymupdf PyYAML');
        }
    }

    async function openMenuCommand() {
        const folders = vscode.workspace.workspaceFolders || [];
        const globalState = getGlobalPluginState();
        const firstActive = folders.length > 0 && isSkillEnabledInWorkspace(folders[0].uri.fsPath);

        const items = [];
        if (folders.length > 0) {
            items.push({
                label: firstActive ? '$(circle-slash) Disable Persian Writing in Project' : '$(check) Enable Persian Writing in Project',
                description: firstActive ? 'Removes .agents/skills/persian-writing (0 tokens)' : 'Copies skill into .agents/skills/persian-writing',
                run: () => applyToFolders('toggle')
            });
            if (firstActive) {
                items.push({
                    label: '$(file-text) Open Project SKILL.md',
                    description: 'Inspect instructions inside .agents/skills/persian-writing',
                    run: async () => {
                        const docPath = path.join(getWorkspaceSkillDir(folders[0].uri.fsPath), 'SKILL.md');
                        const doc = await vscode.workspace.openTextDocument(docPath);
                        await vscode.window.showTextDocument(doc);
                    }
                });
            }
        }
        items.push({
            label: '$(tools) Check Python Dependencies (DOCX / PDF)',
            description: 'Verify python-docx, pymupdf, and PyYAML',
            run: checkDepsCommand
        });
        items.push({
            label: '$(info) Global Antigravity Plugin Status',
            description: globalState.installed
                ? `Installed (${globalState.enabled ? 'ON globally' : 'OFF globally'})`
                : 'Not installed in ~/.gemini/config/plugins',
            run: async () => {
                vscode.window.showInformationMessage(
                    globalState.installed
                        ? `Global plugin ~/.gemini/config/plugins/persian-writing is ${globalState.enabled ? 'ON' : 'OFF'}. Manage it in Antigravity Customizations → Installed.`
                        : 'Global plugin is not installed. Run: npx antigravity-persian-writing'
                );
            }
        });

        const choice = await vscode.window.showQuickPick(items, {
            placeHolder: 'Persian Writing (Antigravity Skill Toggle)'
        });
        if (choice && choice.run) {
            await choice.run();
        }
    }

    context.subscriptions.push(
        vscode.commands.registerCommand('persianWriting.toggle', () => applyToFolders('toggle')),
        vscode.commands.registerCommand('persianWriting.enable', () => applyToFolders('enable')),
        vscode.commands.registerCommand('persianWriting.disable', () => applyToFolders('disable')),
        vscode.commands.registerCommand('persianWriting.checkDeps', checkDepsCommand),
        vscode.commands.registerCommand('persianWriting.menu', openMenuCommand),
        vscode.workspace.onDidChangeWorkspaceFolders(refreshStatusBar),
        vscode.window.onDidChangeWindowState((state) => {
            if (state.focused) refreshStatusBar();
        })
    );

    const watcher = vscode.workspace.createFileSystemWatcher('**/.agents/skills/persian-writing/**');
    watcher.onDidCreate(refreshStatusBar);
    watcher.onDidDelete(refreshStatusBar);
    watcher.onDidChange(refreshStatusBar);
    context.subscriptions.push(watcher);

    refreshStatusBar();
}

function deactivate() {}

module.exports = {
    activate,
    deactivate
};
