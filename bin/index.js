#!/usr/bin/env node
import path from 'path';
import readline from 'readline/promises';
import { fileURLToPath } from 'url';
import {
    VSIX_ID,
    checkPythonDeps,
    detectIdeClis,
    getStatus,
    installGlobalPlugin,
    installPythonDeps,
    runCliCommand,
    setProjectSkill,
    uninstallGlobalPlugin
} from './core.js';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);
const PACKAGE_ROOT = path.resolve(__dirname, '..');

const c = {
    reset: '\x1b[0m',
    bold: '\x1b[1m',
    dim: '\x1b[2m',
    green: '\x1b[32m',
    yellow: '\x1b[33m',
    cyan: '\x1b[36m',
    red: '\x1b[31m'
};

function parseArgs(argv) {
    const flags = new Set();
    const positional = [];
    let projectPath = null;

    for (let i = 0; i < argv.length; i++) {
        const arg = argv[i];
        if (arg === '--project' || arg === '-p') {
            flags.add('project');
            const next = argv[i + 1];
            if (next && !next.startsWith('-')) {
                projectPath = path.resolve(next);
                i++;
            }
        } else if (arg.startsWith('--project=')) {
            flags.add('project');
            projectPath = path.resolve(arg.slice('--project='.length));
        } else if (arg.startsWith('-')) {
            flags.add(arg.replace(/^-+/, ''));
        } else {
            positional.push(arg);
        }
    }

    return {
        command: positional[0] || null,
        flags,
        projectPath: projectPath || process.cwd()
    };
}

function printHelp() {
    console.log(`
${c.bold}${c.cyan}antigravity-persian-writing${c.reset} — Persian Writing plugin & project toggle for Antigravity

${c.bold}Usage:${c.reset}
  npx antigravity-persian-writing                     Interactive setup menu
  npx antigravity-persian-writing install [options]   Install global plugin (default: OFF / 0 tokens)
  npx antigravity-persian-writing enable --project    Enable skill in current project (.agents/skills/)
  npx antigravity-persian-writing disable --project   Disable skill in current project (0 tokens)
  npx antigravity-persian-writing toggle --project    Toggle skill in current project
  npx antigravity-persian-writing status              Show global, project, and Python status
  npx antigravity-persian-writing uninstall           Remove installed plugin (and IDE extension)

${c.bold}Options:${c.reset}
  --enabled                Install global plugin enabled (default is disabled to save tokens)
  --migrate                Move legacy ~/.gemini/config/skills/persian-writing to backup
  --clean-legacy           Remove legacy ~/.gemini/config/skills/persian-writing
  --project [dir]          Target a specific project workspace (defaults to current directory)
  --install-deps           Install required Python packages (python-docx, pymupdf, PyYAML)
  --vsix                   Also install the Antigravity IDE / VS Code .vsix if CLI is found
  -h, --help               Show this help
`);
}

function printStatus(status, pyInfo) {
    console.log(`\n${c.bold}Persian Writing Status${c.reset}`);
    const globalBadge = !status.globalPluginInstalled
        ? `${c.dim}Not installed${c.reset}`
        : status.globalPluginEnabled
            ? `${c.green}Installed (ON)${c.reset}`
            : `${c.yellow}Installed (OFF — 0 tokens)${c.reset}`;
    console.log(`  Global Antigravity plugin : ${globalBadge}`);
    if (status.legacySkillExists) {
        console.log(`  Legacy standalone skill   : ${c.yellow}Present at ${status.paths.legacySkillDir} (still consumes tokens!)${c.reset}`);
    }
    const projBadge = status.projectSkillEnabled
        ? `${c.green}ACTIVE (.agents/skills/persian-writing)${c.reset}`
        : `${c.dim}OFF (0 tokens)${c.reset}`;
    console.log(`  Current project skill     : ${projBadge}`);
    const pyBadge = pyInfo.ok
        ? `${c.green}Ready (${pyInfo.cmd})${c.reset}`
        : pyInfo.sawPython
            ? `${c.yellow}Missing packages (python-docx / pymupdf / PyYAML)${c.reset}`
            : `${c.red}Python 3 not found on PATH${c.reset}`;
    console.log(`  Python DOCX/PDF deps      : ${pyBadge}`);
    if (status.vsixPath) {
        console.log(`  IDE Extension (.vsix)     : ${c.cyan}${status.vsixPath}${c.reset}`);
    }
    console.log('');
}

async function promptYesNo(rl, message, defaultYes = true) {
    const suffix = defaultYes ? '[Y/n]' : '[y/N]';
    const ans = (await rl.question(`${message} ${suffix} `)).trim().toLowerCase();
    if (!ans) return defaultYes;
    return ans === 'y' || ans === 'yes';
}

async function tryInstallVsix(vsixPath) {
    if (!vsixPath) {
        console.log(`${c.yellow}! No .vsix file found in dist/. Run "npm run build" first if you need the IDE extension.${c.reset}`);
        return;
    }
    const clis = detectIdeClis().filter((x) => x === 'antigravity' || x === 'code');
    if (clis.length === 0) {
        console.log(`${c.cyan}ℹ VSIX file ready at:${c.reset} ${vsixPath}`);
        console.log(`  In Antigravity IDE / VS Code: Extensions (Ctrl+Shift+X) → "..." → Install from VSIX...`);
        return;
    }
    for (const cli of clis) {
        const res = runCliCommand(cli, ['--install-extension', vsixPath]);
        if (res.status === 0) {
            console.log(`${c.green}✔ Installed IDE extension via "${cli}".${c.reset}`);
        } else {
            console.log(`${c.yellow}! Could not auto-install via "${cli}". Install manually from:${c.reset} ${vsixPath}`);
        }
    }
}

async function runInstallFlow({ flags, projectPath, interactive, existingRl = null }) {
    const preStatus = getStatus({ packageRoot: PACKAGE_ROOT, cwd: projectPath });
    let rl = existingRl;
    const ownsRl = Boolean(interactive && !existingRl);
    try {
        if (ownsRl) {
            rl = readline.createInterface({ input: process.stdin, output: process.stdout });
        }

        if (flags.has('project')) {
            const res = setProjectSkill({
                projectDir: projectPath,
                sourceSkillDir: preStatus.paths.sourceSkillDir,
                mode: 'enable'
            });
            console.log(`${c.green}✔ Enabled persian-writing skill for project:${c.reset} ${res.targetDir}`);
            return;
        }

        let migrateLegacy = flags.has('migrate');
        const removeLegacy = flags.has('clean-legacy');
        if (preStatus.legacySkillExists && !migrateLegacy && !removeLegacy && rl) {
            console.log(`${c.yellow}⚠ Found standalone skill at ${preStatus.paths.legacySkillDir}.${c.reset}`);
            console.log(`  Leaving it there causes Antigravity to load it even when the plugin is turned OFF.`);
            migrateLegacy = await promptYesNo(rl, '  Move it to a safe backup outside skills/ now?', true);
        }

        const enabled = flags.has('enabled');
        const result = installGlobalPlugin({
            sourcePluginDir: preStatus.paths.sourcePluginDir,
            enabled,
            migrateLegacy,
            removeLegacy
        });

        console.log(`${c.green}✔ Installed Antigravity plugin:${c.reset} ${result.globalPluginDir}`);
        console.log(`  Default state: ${enabled ? `${c.green}ON${c.reset}` : `${c.yellow}OFF (0 tokens consumed until you turn it on)${c.reset}`}`);

        if (result.configOverride === false && enabled) {
            console.log(`${c.yellow}ℹ Note: Your existing ~/.gemini/config/config.json currently disables this plugin; toggle it ON in Antigravity Customizations.${c.reset}`);
        }
        if (result.legacyAction === 'backed-up') {
            console.log(`${c.green}✔ Moved legacy standalone skill to:${c.reset} ${result.legacyBackupDir}`);
        } else if (result.legacyAction === 'removed') {
            console.log(`${c.green}✔ Removed legacy standalone skill.${c.reset}`);
        } else if (result.legacyAction === 'kept-warning') {
            console.log(`${c.yellow}⚠ Legacy skill still at ${result.legacySkillDir} — remove it or re-run with --migrate for zero-token OFF mode.${c.reset}`);
        }

        const pyInfo = checkPythonDeps();
        if (!pyInfo.ok) {
            let doInstallPy = flags.has('install-deps');
            if (!doInstallPy && rl && pyInfo.sawPython) {
                doInstallPy = await promptYesNo(rl, 'Install Python packages needed for Word/PDF export (python-docx, pymupdf, PyYAML)?', false);
            }
            if (doInstallPy && pyInfo.sawPython) {
                installPythonDeps(pyInfo, preStatus.paths.requirementsPath);
            } else {
                console.log(`${c.dim}ℹ For Word/PDF generation, run: pip install -r "${preStatus.paths.requirementsPath}"${c.reset}`);
            }
        } else {
            console.log(`${c.green}✔ Python DOCX/PDF dependencies ready (${pyInfo.cmd}).${c.reset}`);
        }

        let wantVsix = flags.has('vsix');
        if (!wantVsix && rl && preStatus.vsixPath) {
            wantVsix = await promptYesNo(rl, 'Install IDE Status Bar extension (.vsix) if Antigravity IDE / VS Code is present?', false);
        }
        if (wantVsix || flags.has('vsix')) {
            await tryInstallVsix(preStatus.vsixPath);
        } else if (preStatus.vsixPath) {
            console.log(`${c.dim}ℹ Using Antigravity IDE / VS Code? Install Status Bar toggle from: ${preStatus.vsixPath}${c.reset}`);
        }

        console.log(`
${c.bold}Next steps:${c.reset}
  1. Restart Antigravity once if this is a fresh plugin install.
  2. Turn it ON/OFF anytime in ${c.cyan}Customizations → Installed → Persian Writing${c.reset} (or ${c.cyan}/plugin enable persian-writing${c.reset}).
  3. Or toggle per-project with ${c.cyan}npx antigravity-persian-writing enable --project${c.reset} / ${c.cyan}disable --project${c.reset}.
`);
    } finally {
        if (ownsRl) {
            rl?.close();
        }
    }
}

async function interactiveMenu(projectPath) {
    const status = getStatus({ packageRoot: PACKAGE_ROOT, cwd: projectPath });
    const pyInfo = checkPythonDeps();
    console.log(`\n${c.bold}${c.cyan}Antigravity Persian Writing Setup${c.reset}`);
    printStatus(status, pyInfo);

    const rl = readline.createInterface({ input: process.stdin, output: process.stdout });
    try {
        console.log('Choose an action:');
        console.log('  1) Install / Update global Antigravity plugin (default OFF — 0 tokens until enabled)');
        console.log(`  2) ${status.projectSkillEnabled ? 'Disable' : 'Enable'} skill in current project (${projectPath})`);
        console.log('  3) Install IDE Status Bar extension (.vsix)');
        console.log('  4) Install Python DOCX/PDF dependencies');
        console.log('  5) Uninstall global plugin');
        console.log('  0) Exit\n');

        const choice = (await rl.question('Enter choice [1]: ')).trim() || '1';

        if (choice === '1') {
            await runInstallFlow({ flags: new Set(), projectPath, interactive: true, existingRl: rl });
        } else if (choice === '2') {
            const res = setProjectSkill({
                projectDir: projectPath,
                sourceSkillDir: status.paths.sourceSkillDir,
                mode: 'toggle'
            });
            console.log(res.active
                ? `${c.green}✔ Enabled in project:${c.reset} ${res.targetDir}`
                : `${c.yellow}✔ Disabled in project (0 tokens used).${c.reset}`);
        } else if (choice === '3') {
            await tryInstallVsix(status.vsixPath);
        } else if (choice === '4') {
            if (!pyInfo.sawPython) {
                console.log(`${c.red}✖ Python 3 not found on PATH.${c.reset}`);
            } else {
                installPythonDeps(pyInfo, status.paths.requirementsPath);
            }
        } else if (choice === '5') {
            const res = uninstallGlobalPlugin();
            console.log(res.removed
                ? `${c.green}✔ Removed ${res.globalPluginDir}${c.reset}`
                : `${c.dim}Plugin was not installed.${c.reset}`);
        }
    } finally {
        rl.close();
    }
}

async function main() {
    const { command, flags, projectPath } = parseArgs(process.argv.slice(2));

    if (flags.has('help') || flags.has('h')) {
        printHelp();
        return;
    }

    if (flags.has('version') || flags.has('v')) {
        console.log('1.5.0');
        return;
    }

    if (command === 'status') {
        printStatus(getStatus({ packageRoot: PACKAGE_ROOT, cwd: projectPath }), checkPythonDeps());
        return;
    }

    if (command === 'enable' || command === 'disable' || command === 'toggle') {
        const status = getStatus({ packageRoot: PACKAGE_ROOT, cwd: projectPath });
        if (flags.has('project')) {
            const res = setProjectSkill({
                projectDir: projectPath,
                sourceSkillDir: status.paths.sourceSkillDir,
                mode: command
            });
            console.log(res.active
                ? `${c.green}✔ Enabled persian-writing in project:${c.reset} ${res.targetDir}`
                : `${c.yellow}✔ Disabled persian-writing in project (0 tokens used).${c.reset}`);
            return;
        }
        if (command === 'toggle') {
            console.log(`${c.cyan}ℹ Use --project for project toggle, or toggle global plugin in Antigravity Customizations → Installed.${c.reset}`);
            return;
        }
        const clis = detectIdeClis();
        if (clis.includes('agy')) {
            const res = runCliCommand('agy', ['plugin', command, 'persian-writing']);
            if (res.status === 0) {
                console.log(`${c.green}✔ ${command}d global plugin via agy CLI.${c.reset}`);
                return;
            }
        }
        console.log(`${c.cyan}ℹ Toggle the global plugin live in Antigravity:${c.reset}`);
        console.log(`  Customizations → Installed → Persian Writing, or type /plugin ${command} persian-writing in chat.`);
        return;
    }

    if (command === 'uninstall' || flags.has('restore')) {
        const status = getStatus({ packageRoot: PACKAGE_ROOT, cwd: projectPath });
        if (flags.has('project')) {
            setProjectSkill({ projectDir: projectPath, sourceSkillDir: status.paths.sourceSkillDir, mode: 'disable' });
            console.log(`${c.green}✔ Removed project skill from ${projectPath}${c.reset}`);
        } else {
            const res = uninstallGlobalPlugin();
            console.log(res.removed
                ? `${c.green}✔ Uninstalled global plugin from ${res.globalPluginDir}${c.reset}`
                : `${c.dim}Global plugin was not installed.${c.reset}`);
            for (const cli of detectIdeClis().filter((x) => x === 'antigravity' || x === 'code')) {
                runCliCommand(cli, ['--uninstall-extension', VSIX_ID]);
            }
        }
        return;
    }

    if (command === 'install' || flags.size > 0) {
        await runInstallFlow({ flags, projectPath, interactive: false });
        return;
    }

    if (process.stdin.isTTY && process.stdout.isTTY) {
        await interactiveMenu(projectPath);
    } else {
        await runInstallFlow({ flags, projectPath, interactive: false });
    }
}

main().catch((err) => {
    console.error(`${c.red}✖ Error:${c.reset} ${err.message}`);
    process.exit(1);
});
