#!/usr/bin/env node
// Smoke test for the dsh-academic-ppt-ops bundle. No dependencies, no network.
//
// It checks what a user would notice only after install: the plugin half parses,
// the skill half registers with the right name, every file the skill body points
// at actually shipped, locale/docs/icon metadata is well formed, and — the guard
// that matters here — no third-party template material or local-only snapshot
// crept into the package.

import { execFileSync } from 'node:child_process';
import { existsSync, readFileSync, readdirSync, statSync } from 'node:fs';
import { dirname, extname, join, relative, resolve, sep } from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';

const HERE = dirname(fileURLToPath(import.meta.url));
const ROOT = resolve(HERE, '..');

let passed = 0;
let failed = 0;

function check(label, ok, detail) {
  if (ok) {
    passed += 1;
    console.log(`PASS ${label} — ${detail}`);
  } else {
    failed += 1;
    console.log(`FAIL ${label} — ${detail}`);
  }
  return ok;
}

function equal(label, actual, expected) {
  return check(label, actual === expected, `${JSON.stringify(actual)} === ${JSON.stringify(expected)}`);
}

function walk(dir) {
  const out = [];
  for (const entry of readdirSync(dir, { withFileTypes: true })) {
    if (entry.name === 'node_modules' || entry.name === '.git') continue;
    const full = join(dir, entry.name);
    if (entry.isDirectory()) out.push(...walk(full));
    else out.push(full);
  }
  return out;
}

const pkg = JSON.parse(readFileSync(join(ROOT, 'package.json'), 'utf8'));
const skillDir = join(ROOT, 'skills', pkg.name.replace(/^dsh-/, ''));
const allFiles = walk(ROOT);
const rel = (f) => relative(ROOT, f).split(sep).join('/');

// ---------------------------------------------------------------- plugin half
function parses(file) {
  try {
    execFileSync(process.execPath, ['--check', file], { stdio: 'pipe' });
    return { ok: true, detail: `node --check ${relative(ROOT, file).split(sep).join('/')}` };
  } catch (error) {
    return { ok: false, detail: String(error.stderr || error.message).trim().slice(0, 300) };
  }
}

const SELF = fileURLToPath(import.meta.url);
check('index.js exists', existsSync(join(ROOT, 'index.js')), 'index.js');
const pluginParse = parses(join(ROOT, 'index.js'));
check('index.js has no syntax error', pluginParse.ok, pluginParse.detail);
const selfParse = parses(SELF);
check('smoke test itself has no syntax error', selfParse.ok, selfParse.detail);

const plugin = await import(pathToFileURL(join(ROOT, 'index.js')).href);
equal('SKILL_NAME constant', plugin.SKILL_NAME, pkg.name.replace(/^dsh-/, ''));
check('inject lists skills', Array.isArray(plugin.inject) && plugin.inject.includes('skills'), JSON.stringify(plugin.inject));
check('apply is a function', typeof plugin.apply === 'function', typeof plugin.apply);

// ------------------------------------------------------- skill half registers
let skill = null;
let loadError = null;
try {
  skill = plugin.__test__.loadSkill();
} catch (error) {
  loadError = error;
}
check('loadSkill() reads the bundled SKILL.md', skill !== null, loadError === null ? skill.path : String(loadError));
if (skill !== null) {
  equal('frontmatter name', skill.name, pkg.name.replace(/^dsh-/, ''));
  check('frontmatter name matches directory name', skillDir.endsWith(sep + skill.name), rel(skillDir));
  check('description is long enough to route on', skill.description.length >= 80, `${skill.description.length} chars`);
  check('body is non-empty', skill.content.length > 2000, `${skill.content.length} chars`);
  equal('metadata.author', skill.metadata && skill.metadata.author, pkg.author);
  check('resourceBase points at the skill directory', skill.resourceBase.kind === 'directory' && skill.resourceBase.path === skillDir, skill.resourceBase.path);
  check('SKILL.md has no BOM problem', skill.content.startsWith('#'), JSON.stringify(skill.content.slice(0, 20)));
} else {
  for (const label of ['frontmatter name', 'body is non-empty', 'metadata.author']) check(label, false, 'skipped: load failed');
}

// ------------------------------- every scripts/ references/ path really exists
const body = skill === null ? '' : skill.content;
const declared = [...body.matchAll(/(?:scripts|references)\/[A-Za-z0-9_./-]+\.(?:py|ps1|md)/g)].map((m) => m[0]);
const unique = [...new Set(declared)];
check('SKILL.md references its scripts/ files', unique.filter((p) => p.startsWith('scripts/')).length >= 10, `${unique.filter((p) => p.startsWith('scripts/')).length} script paths`);
check('SKILL.md references its references/ files', unique.filter((p) => p.startsWith('references/')).length >= 4, `${unique.filter((p) => p.startsWith('references/')).length} reference paths`);
const missing = unique.filter((p) => !existsSync(join(skillDir, p)));
check('all declared skill files exist', missing.length === 0, missing.length === 0 ? `${unique.length} paths checked` : missing.join(', '));

// ------------------------------------------------------- technical assets kept
const expectScripts = [
  'animations.py', 'build_deck.py', 'charts_native.py', 'charts_pillow.py',
  'contact_sheet.py', 'data_feed.py', 'deck_spec.py', 'deckkit.py', 'export_slides.ps1',
  'export_speech.py', 'fill_template.py', 'formulas.py', 'html_page.py', 'index_template.py',
  'layouts.py', 'layouts_academic.py', 'media.py', 'notes.py', 'notes_box.py',
  'outline_parser.py', 'parallel_pages.py', 'qa_content.py', 'qa_layout.py', 'qa_bg_contrast.py', 'qa_visual.py',
  'style_poster.py', 'ppt_offline_precheck.py',
];
const scriptsOnDisk = readdirSync(join(skillDir, 'scripts')).filter((n) => /\.(py|ps1)$/.test(n)).sort();
check('all 27 scripts shipped', expectScripts.every((n) => scriptsOnDisk.includes(n)) && scriptsOnDisk.length === expectScripts.length, `${scriptsOnDisk.length} files`);
const demoOutline = join(skillDir, 'examples', 'outline_demo.md');
check('runnable demo outline ships', existsSync(demoOutline) && readFileSync(demoOutline, 'utf8').trimStart().startsWith('---'), 'examples/outline_demo.md');
check('demo outline has no placeholder markers',
  !/待补|TODO|Lorem ipsum/i.test(existsSync(demoOutline) ? readFileSync(demoOutline, 'utf8') : ''), 'clean');
check('themes shipped', readdirSync(join(skillDir, 'themes')).filter((n) => n.endsWith('.json')).length === 5, '5 json themes (school-branded theme is not shipped)');
for (const name of ['page_types.md', 'qa_rules.md', 'design_rules.md', 'chart_guide.md']) {
  check(`references/${name} shipped`, existsSync(join(skillDir, 'references', name)), name);
}
for (const name of ['groupmeeting.md', 'defense.md', 'conference.md']) {
  check(`skeleton ${name} shipped`, existsSync(join(skillDir, 'references', 'skeletons', name)), name);
}

// -------------------------------------------------------------- locale + docs
const en = JSON.parse(readFileSync(join(ROOT, 'locale', 'en.json'), 'utf8'));
const zh = JSON.parse(readFileSync(join(ROOT, 'locale', 'zh.json'), 'utf8'));
const keys = (o) => Object.keys(o).sort();
equal('locale key sets match', JSON.stringify(keys(en)), JSON.stringify(keys(zh)));
for (const key of ['meta.title', 'meta.description', 'meta.detail']) {
  check(`locale key ${key}`, typeof en[key] === 'string' && typeof zh[key] === 'string', `${(en[key] || '').length}/${(zh[key] || '').length}`);
}
check('english description is substantial', en['meta.description'].length >= 200, `${en['meta.description'].length} chars (>=200)`);
check('chinese description is substantial', zh['meta.description'].length >= 60, `${zh['meta.description'].length} chars (>=60)`);
for (const [locale, doc] of [['en', en['meta.detail']], ['zh', zh['meta.detail']]]) {
  check(`locale ${locale} detail doc exists`, existsSync(join(ROOT, doc)), doc);
}

const imageLine = /^!\[[^\]]*\]\(preview\.svg\)$/;
for (const doc of ['docs/DETAIL.md', 'docs/DETAIL.zh.md']) {
  const text = readFileSync(join(ROOT, doc), 'utf8').replace(/\r\n?/g, '\n').replace(/\n+$/, '');
  const lines = text.split('\n');
  check(`${doc} is exactly one image line`, lines.length === 1 && imageLine.test(lines[0]), JSON.stringify(text));
}

const svg = readFileSync(join(ROOT, 'preview.svg'), 'utf8');
check('preview.svg is 640x300', /width="640"/.test(svg) && /height="300"/.test(svg), '640x300');
check('preview.svg has no script', !/<script/i.test(svg), 'no <script>');
check('preview.svg has no external references', !/(?:href|src)\s*=|@import|url\(\s*['"]?https?:/i.test(svg), 'no href/src/@import/remote url');
check('preview.svg only links internal fragments', !/url\((?!#)/i.test(svg), 'no url(...) except #fragment');
check('preview.svg is self-contained', /<svg[\s>]/.test(svg) && /<\/svg>/.test(svg), 'svg root + close');

// ---------------------------------------------------------------------- icon
const iconPath = join(ROOT, pkg.icon.replace(/^\.\//, ''));
const iconBytes = readFileSync(iconPath);
const iconW = iconBytes.readUInt32BE(16);
const iconH = iconBytes.readUInt32BE(20);
check('icon.png is a PNG', iconBytes.slice(0, 8).equals(Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a])), iconPath);
check('icon.png is 256x256', iconW === 256 && iconH === 256, `${iconW}x${iconH}`);
check('icon.png is under 256KiB', iconBytes.length <= 256 * 1024, `${iconBytes.length} bytes`);

// ----------------------------------------------------------------- packaging
const files = pkg.files || [];
const listed = (path) => files.some((pattern) => pattern === path || (pattern.includes('*') && new RegExp('^' + pattern.replace(/[.+^${}()|[\]\\]/g, '\\$&').replace(/\*/g, '[^/]+') + '$').test(path)));
for (const required of ['index.js', 'cordis.patch.yml', 'icon.png', 'preview.svg', 'README.md', 'README.zh.md', 'LICENSE', 'THIRD_PARTY.md', 'docs/DETAIL.md', 'docs/DETAIL.zh.md', 'locale/en.json', 'locale/zh.json']) {
  check(`package.json files lists ${required}`, listed(required), listed(required) ? 'listed' : 'MISSING');
}
check('package.json files ships skills/', files.some((p) => p === 'skills' || p.startsWith('skills/')), 'skills');
check('package.json files ships the smoke test', listed('tests/smoke.test.js'), 'tests/smoke.test.js');
check('package name', pkg.name === 'dsh-academic-ppt-ops', pkg.name);
// 版本号跟着 SKILL.md frontmatter 的 metadata.version 走，二者必须一致
check('package version matches SKILL.md metadata.version', (() => {
  const skillMd = readFileSync(join(skillDir, 'SKILL.md'), 'utf8');
  const m = skillMd.match(/^\s*version:\s*([0-9]+\.[0-9]+\.[0-9]+)\s*$/m);
  return !!m && m[1] === pkg.version;
})(), pkg.version);
check('package license', pkg.license === 'MIT', pkg.license);
check('package author', pkg.author === 'ZZR-rui-997', pkg.author);
check('engines pin dsh range', pkg.engines && pkg.engines.dsh === '>=0.2.2-rc.1 <0.5.0', pkg.engines && pkg.engines.dsh);
check('engines require node 22', pkg.engines && pkg.engines.node === '>=22.0.0', pkg.engines && pkg.engines.node);
check('bundle patch is declared', pkg.dsh && pkg.dsh.bundle && pkg.dsh.bundle.patch === './cordis.patch.yml', pkg.dsh && pkg.dsh.bundle && pkg.dsh.bundle.patch);
for (const url of [pkg.homepage, pkg.repository && pkg.repository.url, pkg.bugs && pkg.bugs.url]) {
  check('repository/homepage/bugs points at the GitHub project', typeof url === 'string' && url.includes('github.com/ZZR-rui-997/dsh-academic-ppt-ops'), url);
}
const patch = readFileSync(join(ROOT, 'cordis.patch.yml'), 'utf8');
check('cordis patch inserts the plugin', /^-\s*insert:\s*$/m.test(patch) && /^\s*-\s*id:\s*academic-ppt-ops\s*$/m.test(patch) && /^\s*name:\s*dsh-academic-ppt-ops\s*$/m.test(patch), 'insert -> academic-ppt-ops');

// ------------------------------- third-party and local-snapshot guard (whitelist)
// The strings this guard looks for are assembled from pieces so that the guard
// file itself is not a hit when the same terms are grepped across the package.
const GUARD = {
  snapshot: 'STATUS' + '.md',
  theme: 'Reference' + 'Deck-Theme',
  userName: 'win' + '11',
  envName: 'pySim' + 'Frac',
  // school-branded wording must never ship: the branded theme was renamed and
  // its source theme file is excluded (2026-12-04: a raw pull re-introduced it)
  school: ('\u6e05' + '\u534e'),
  schoolTheme: ('thu' + '_violet'),
  schoolEn: ('Tsing' + 'hua'),
};
const baseName = (f) => f.split(/[\\/]/).pop();

// .xsd / .txt / .yaml: the absorbed Apache-2.0 material (OOXML schema set, upstream
// LICENSE.txt) and its absorbed-registry.yaml are plain-text sources, not assets.
const allowedExt = new Set(['.js', '.json', '.yml', '.yaml', '.md', '.svg', '.png', '.py', '.ps1', '.xsd', '.txt']);
const badExt = allFiles.filter((f) => extname(f) !== '' && !allowedExt.has(extname(f).toLowerCase()));
check('no file type outside the source whitelist', badExt.length === 0, badExt.length === 0 ? 'only js/json/yml/yaml/md/svg/png/py/ps1/xsd/txt + LICENSE' : badExt.map(rel).join(', '));
check('LICENSE is extensionless MIT text', extname(join(ROOT, 'LICENSE')) === '' && readFileSync(join(ROOT, 'LICENSE'), 'utf8').startsWith('MIT License'), 'LICENSE');
check('no build artifacts in the package', !existsSync(join(ROOT, '_build')) && !existsSync(join(ROOT, 'dist')), 'no _build/ dist/');
const badNames = allFiles.filter((f) => /\.(pptx|pptm|potx|zip|7z|rar)$/i.test(f) || baseName(f) === GUARD.snapshot || baseName(f).toLowerCase().includes(GUARD.theme.toLowerCase()));
check(`no deck/archive/${GUARD.snapshot}/third-party theme files`, badNames.length === 0, badNames.length === 0 ? 'none' : badNames.map(rel).join(', '));
const textFiles = allFiles.filter((f) => /\.(md|json|yml|yaml|js|py|ps1|svg|xsd|txt)$/.test(f));
const contentHits = [];
for (const file of textFiles) {
  if (file === SELF) continue; // the guard itself names what it forbids
  const text = readFileSync(file, 'utf8');
  if (text.toLowerCase().includes(GUARD.theme.toLowerCase())) contentHits.push(`${rel(file)}: third-party theme name`);
  if (/CC BY-NC-SA/.test(text) && !(/THIRD_PARTY/i.test(text) || /THIRD_PARTY\.md$/i.test(file))) contentHits.push(`${rel(file)}: CC BY-NC-SA mention`);
}
check('no third-party template referenced by name', contentHits.length === 0, contentHits.length === 0 ? 'none' : contentHits.join('; '));

// no school branding anywhere in the shipped skill tree (files and text)
const schoolHits = [];
for (const file of allFiles.filter((f) => f.startsWith(skillDir))) {
  const name = baseName(file).toLowerCase();
  if (name.includes(GUARD.schoolTheme) || name.includes(GUARD.schoolEn.toLowerCase())) schoolHits.push(`${rel(file)}: branded file name`);
}
for (const file of textFiles.filter((f) => f.startsWith(skillDir))) {
  if (file === SELF) continue;
  const text = readFileSync(file, 'utf8');
  for (const [needle, label] of [[GUARD.school, 'school name'], [GUARD.schoolTheme, 'branded theme name'], [GUARD.schoolEn, 'school name (en)']]) {
    if (text.includes(needle)) schoolHits.push(`${rel(file)}: ${label}`);
  }
}
check('no school branding ships', schoolHits.length === 0, schoolHits.length === 0 ? 'none' : schoolHits.join('; '));

// skill tree must be free of local paths and project-specific vocabulary
const leaks = [];
for (const file of textFiles.filter((f) => f.startsWith(skillDir))) {
  const text = readFileSync(file, 'utf8');
  const patterns = [
    [/\u6bd5\u8bbe/g, 'project term 1'],
    [/\u88c2\u9699/g, 'project term 2'],
    [/\u76fe\u6784/g, 'project term 3'],
    [/\u53cc\u6db2\u6d46/g, 'project term 4'],
    [/\u6ce8\u6d46/g, 'project term 5'],
    [/\u8bba\u6587/g, 'project term 6'],
    [/\u53f0\u8d26/g, 'project term 7'],
    [new RegExp('\\b' + GUARD.userName + '\\b', 'i'), 'local user name'],
    [new RegExp(GUARD.envName, 'i'), 'local env name'],
    [/(?:^|[\s"'`(])[DE]:[\\/]/, 'absolute drive path'],
  ];
  for (const [pattern, label] of patterns) {
    const match = text.match(pattern);
    if (match !== null) leaks.push(`${rel(file)}: ${label} (${match[0].trim().slice(0, 40)})`);
  }
}
check('skill tree has no local paths or project vocabulary', leaks.length === 0, leaks.length === 0 ? 'none' : leaks.slice(0, 5).join('; '));

const totalBytes = allFiles.reduce((sum, f) => sum + statSync(f).size, 0);
check('package stays small (no binary assets)', totalBytes <= 2048 * 1024, `${(totalBytes / 1024).toFixed(1)} KiB`);
check('package has no node_modules', !existsSync(join(ROOT, 'node_modules')), 'clean tree');

console.log('');
console.log(`${passed}/${passed + failed} passed`);
if (failed > 0) process.exitCode = 1;