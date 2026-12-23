/**
 * @jest-environment node
 */
// deploy.sh uploads the new build before it removes old files, and only ever touches the
// CDN folder it is given. It runs here against test/fake-gsutil, which stores gs:// objects
// in a temporary directory; PATH holds no real gsutil, so nothing reaches a bucket.
import {spawnSync} from 'child_process';
import * as fs from 'fs';
import * as os from 'os';
import * as path from 'path';

const root = path.join(__dirname, '..');
const DEST = 'gs://test-bucket/msexcel';
const describeUnix = process.platform === 'win32' ? describe.skip : describe;

const CLEAN = JSON.stringify({tag: 'v1.0.0', commit: 'abc', dirty: false});

// Build A and build B share most names; the hashed CSS and one asset differ.
const BUILD_A: Record<string, string> = {
  'version.json': CLEAN,
  'manifest.xml': '<Icon DefaultValue="https://cdn-msoffice.glassnode.com/msexcel/assets/icon-32.png"/>A',
  'assets/icon-32.png': 'A',
  'taskpane.html': `<link href="aaa111.css"><script src="https://appsforoffice.microsoft.com/lib/1/hosted/office.js"></script><script src="polyfill.js"></script><script src="taskpane.js"></script><img src="assets/icon-16.png"><a href="#top">A</a>`,
  'functions.html': '<script src="functions.js?v=1"></script>A',
  'commands.html': '<script src="commands.js"></script>A',
  'commands.js': 'A',
  'polyfill.js': 'A',
  'functions.json': '{"A":1}',
  'functions.js': 'A',
  'taskpane.js': 'A',
  'aaa111.css': 'A',
  'aaa111.css.map': 'A',
  'assets/icon-16.png': 'A',
  'assets/old-only.png': 'A',
};
const BUILD_B: Record<string, string> = {
  'version.json': JSON.stringify({tag: 'v1.0.1', commit: 'def', dirty: false}),
  'manifest.xml': '<Icon DefaultValue="https://cdn-msoffice.glassnode.com/msexcel/assets/icon-32.png"/>B',
  'assets/icon-32.png': 'B',
  'taskpane.html': `<link href="bbb222.css"><script src="https://appsforoffice.microsoft.com/lib/1/hosted/office.js"></script><script src="polyfill.js"></script><script src="taskpane.js"></script><img src="assets/icon-16.png"><a href="#top">B</a>`,
  'functions.html': '<script src="functions.js?v=1"></script>B',
  'commands.html': '<script src="commands.js"></script>B',
  'commands.js': 'B',
  'polyfill.js': 'B',
  'functions.json': '{"B":1}',
  'functions.js': 'B',
  'taskpane.js': 'B',
  'bbb222.css': 'B',
  'bbb222.css.map': 'B',
  'assets/icon-16.png': 'B',
  'assets/new-only.png': 'B',
};

let tmp: string;
let gcs: string;
let log: string;

function writeTree(dir: string, files: Record<string, string>) {
  fs.rmSync(dir, {recursive: true, force: true});
  for (const [rel, content] of Object.entries(files)) {
    fs.mkdirSync(path.dirname(path.join(dir, rel)), {recursive: true});
    fs.writeFileSync(path.join(dir, rel), content);
  }
}

function listTree(dir: string): string[] {
  if (!fs.existsSync(dir)) return [];
  const out: string[] = [];
  const walk = (d: string) => {
    for (const e of fs.readdirSync(d, {withFileTypes: true})) {
      const p = path.join(d, e.name);
      if (e.isDirectory()) walk(p);
      else out.push(path.relative(dir, p).split(path.sep).join('/'));
    }
  };
  walk(dir);
  return out.sort();
}

// Writes the build to dist/ (then calls prepare, if given) and runs deploy.sh.
function deploy(build: Record<string, string>, env: Record<string, string> = {}, prepare?: (dist: string) => void) {
  writeTree(path.join(tmp, 'dist'), build);
  prepare?.(path.join(tmp, 'dist'));
  fs.writeFileSync(log, '');
  return spawnSync('bash', [path.join(root, 'deploy.sh')], {
    cwd: tmp,
    encoding: 'utf8',
    env: {
      PATH: `${path.join(tmp, 'bin')}:/usr/bin:/bin`,
      FAKE_GCS_ROOT: gcs,
      FAKE_GSUTIL_LOG: log,
      CDN_BUCKET_PATH: DEST,
      ...env,
    },
  });
}

const live = () => listTree(path.join(gcs, 'test-bucket', 'msexcel'));
const liveFile = (rel: string) => fs.readFileSync(path.join(gcs, 'test-bucket', 'msexcel', rel), 'utf8');
const calls = () => fs.readFileSync(log, 'utf8').split('\n').filter(Boolean);

describeUnix('deploy.sh', () => {
  beforeEach(() => {
    tmp = fs.mkdtempSync(path.join(os.tmpdir(), 'deploy-test-'));
    gcs = path.join(tmp, 'gcs');
    log = path.join(tmp, 'gsutil.log');
    fs.mkdirSync(path.join(tmp, 'bin'));
    fs.copyFileSync(path.join(root, 'test', 'fake-gsutil'), path.join(tmp, 'bin', 'gsutil'));
    fs.chmodSync(path.join(tmp, 'bin', 'gsutil'), 0o755);
    // A sibling folder with a name that starts like the target, and a file at the bucket root.
    writeTree(path.join(gcs, 'test-bucket', 'msexcel-test'), {'taskpane.html': 'test build', 'x.css': 't'});
    fs.writeFileSync(path.join(gcs, 'test-bucket', 'msexcel.txt'), 'root file');
  });

  afterEach(() => fs.rmSync(tmp, {recursive: true, force: true}));

  const siblingsUntouched = () => {
    expect(listTree(path.join(gcs, 'test-bucket', 'msexcel-test'))).toEqual(['taskpane.html', 'x.css']);
    expect(fs.readFileSync(path.join(gcs, 'test-bucket', 'msexcel.txt'), 'utf8')).toBe('root file');
  };

  it('deploys into an empty folder', () => {
    const r = deploy(BUILD_A);
    expect(r.stderr).toBe('');
    expect(r.status).toBe(0);
    expect(live()).toEqual(Object.keys(BUILD_A).sort());
    expect(r.stdout).toContain('Nothing to remove.');
    siblingsUntouched();
  });

  it.each([DEST, `${DEST}/`, `${DEST}//`])('replaces build A with build B (CDN_BUCKET_PATH=%s)', dest => {
    expect(deploy(BUILD_A).status).toBe(0);
    const r = deploy(BUILD_B, {CDN_BUCKET_PATH: dest});
    expect(r.stderr).toBe('');
    expect(r.status).toBe(0);
    expect(live()).toEqual(Object.keys(BUILD_B).sort());
    for (const [rel, content] of Object.entries(BUILD_B)) expect(liveFile(rel)).toBe(content);
    siblingsUntouched();
  });

  it('uploads assets, then pages, then manifest and version, and removes only afterwards', () => {
    deploy(BUILD_A);
    expect(deploy(BUILD_B).status).toBe(0);
    const c = calls();
    const cpIndex = (rel: string) => c.findIndex(l => l.includes(` cp dist/${rel} `) || l.startsWith(`cp dist/${rel} `));
    const last = (rels: string[]) => Math.max(...rels.map(cpIndex));
    const first = (rels: string[]) => Math.min(...rels.map(cpIndex));
    const assets = ['functions.js', 'taskpane.js', 'commands.js', 'polyfill.js', 'bbb222.css', 'bbb222.css.map', 'assets/icon-16.png', 'assets/new-only.png'];
    const pages = ['taskpane.html', 'functions.html', 'commands.html', 'functions.json'];
    const entry = ['manifest.xml', 'version.json'];
    for (const rel of [...assets, ...pages, ...entry]) expect(cpIndex(rel)).toBeGreaterThanOrEqual(0);
    expect(last(assets)).toBeLessThan(first(pages));
    expect(last(pages)).toBeLessThan(first(entry));
    const rm = c.findIndex(l => l.includes('rm -I'));
    expect(rm).toBeGreaterThan(last(entry));
    expect(rm).toBeGreaterThan(c.findIndex(l => l.startsWith('setmeta')));
    expect(c[cpIndex('functions.js')]).toBe(`-h Cache-Control:no-cache, max-age=0 cp dist/functions.js ${DEST}/functions.js`);
    expect(c).toContain(`setmeta -h Cache-Control:no-cache, max-age=0 ${DEST}/functions.js`);
  });

  it.each(['bbb222.css', 'taskpane.html', 'version.json'])('keeps build A when uploading %s fails', failing => {
    deploy(BUILD_A);
    const r = deploy(BUILD_B, {FAKE_GSUTIL_FAIL_ON: failing});
    expect(r.status).not.toBe(0);
    expect(calls().some(l => l.includes('rm '))).toBe(false);
    // Every file of build A is still there; the new build may be partly uploaded on top.
    for (const rel of Object.keys(BUILD_A)) expect(live()).toContain(rel);
    expect(liveFile('aaa111.css')).toBe('A');
    siblingsUntouched();
  });

  // The live folder is exactly as before and nothing was sent to it.
  const expectUntouched = (r: {status: number | null; stderr: string}, before: Record<string, string>) => {
    expect(r.status).not.toBe(0);
    expect(r.stderr).toContain('nothing was uploaded or removed');
    expect(calls().every(l => l.startsWith('ls '))).toBe(true);
    expect(live()).toEqual(Object.keys(before).sort());
    for (const [rel, content] of Object.entries(before)) expect(liveFile(rel)).toBe(content);
    siblingsUntouched();
  };

  it('lists the folder before the first upload', () => {
    deploy(BUILD_A);
    expect(deploy(BUILD_B).status).toBe(0);
    expect(calls()[0]).toBe(`ls -L ${DEST}/**`);
  });

  it.each([
    ['fails', {FAKE_GSUTIL_FAIL_LS: '1'}],
    ['has no MD5s', {FAKE_GSUTIL_NO_MD5: '1'}],
  ])('changes nothing when the first listing %s', (_how, env) => {
    deploy(BUILD_A);
    expectUntouched(deploy(BUILD_B, env as Record<string, string>), BUILD_A);
  });

  it('does not take a failed listing for an empty folder', () => {
    expectUntouched(deploy(BUILD_A, {FAKE_GSUTIL_FAIL_LS: '1'}), {});
  });

  it('removes nothing when listing the folder fails after an upload', () => {
    deploy(BUILD_A);
    const r = deploy(BUILD_B, {FAKE_GSUTIL_FAIL_LS: 'after-upload'});
    expect(r.status).not.toBe(0);
    expect(r.stderr).toContain('nothing was removed');
    expect(calls().some(l => l.includes('cp dist/'))).toBe(true);
    expect(live()).toContain('aaa111.css');
    expect(calls().some(l => l.includes('rm '))).toBe(false);
  });

  it.each([
    '',
    'gs://test-bucket',
    'gs://test-bucket/',
    'gs://',
    'gs:///msexcel',
    'gs://test-bucket/*',
    'gs://test-bucket/msexcel*',
    'gs://test-bucket/..',
    'gs://test-bucket/msexcel/../x',
    'gs://test-bucket//msexcel',
    'test-bucket/msexcel',
    '/tmp/msexcel',
  ])('refuses CDN_BUCKET_PATH=%p without calling gsutil', dest => {
    writeTree(path.join(gcs, 'test-bucket', 'msexcel'), BUILD_A);
    const r = deploy(BUILD_B, {CDN_BUCKET_PATH: dest});
    expect(r.status).not.toBe(0);
    expect(calls()).toEqual([]);
    expect(live()).toEqual(Object.keys(BUILD_A).sort());
    siblingsUntouched();
  });

  it.each([
    ['a dirty build', {...BUILD_B, 'version.json': JSON.stringify({tag: 'v1.0.1', dirty: true})}],
    ['an untagged build', {...BUILD_B, 'version.json': JSON.stringify({tag: '', dirty: false})}],
  ])('refuses %s without calling gsutil', (_name, build) => {
    const r = deploy(build);
    expect(r.status).not.toBe(0);
    expect(r.stderr).toContain('not a clean build of a release tag');
    expect(calls()).toEqual([]);
  });
  it('refuses a build with a missing bundle', () => {
    const noBundle = {...BUILD_B};
    delete noBundle['taskpane.js'];
    const r = deploy(noBundle);
    expect(r.status).not.toBe(0);
    expect(r.stderr).toContain('dist/taskpane.js is missing');
    expect(calls()).toEqual([]);
  });

  it('refuses a build missing a file manifest.xml points to', () => {
    const noIcon = {...BUILD_B};
    delete noIcon['assets/icon-32.png'];
    const r = deploy(noIcon);
    expect(r.status).not.toBe(0);
    expect(r.stderr).toContain('manifest.xml refers to assets/icon-32.png');
    expect(calls()).toEqual([]);
  });

  it('refuses a build whose files differ only in case from what the manifest needs, or are symlinks', () => {
    const wrongCase: Record<string, string> = {...BUILD_B, 'assets/Icon-32.png': 'B'};
    delete wrongCase['assets/icon-32.png'];
    let r = deploy(wrongCase);
    expect(r.status).not.toBe(0);
    expect(r.stderr).toContain('manifest.xml refers to assets/icon-32.png');
    expect(calls()).toEqual([]);
    const noBundle = {...BUILD_B};
    delete noBundle['taskpane.js'];
    r = deploy(noBundle, {}, dist => {
      fs.writeFileSync(path.join(tmp, 'elsewhere.js'), 'B');
      fs.symlinkSync(path.join(tmp, 'elsewhere.js'), path.join(dist, 'taskpane.js'));
    });
    expect(r.status).not.toBe(0);
    expect(r.stderr).toContain('not a file or folder');
    expect(calls()).toEqual([]);
  });

  it('refuses a build with a newline in a file name', () => {
    const r = deploy({...BUILD_B, 'taskpane.js\ncommands.js': 'B'});
    expect(r.status).not.toBe(0);
    expect(r.stderr).toContain("won't upload");
    expect(calls()).toEqual([]);
  });

  it.each(['taskpane.html\t', 'notes [old].txt', '**'])('changes nothing when the folder holds an object named %j', name => {
    deploy(BUILD_A);
    fs.writeFileSync(path.join(gcs, 'test-bucket', 'msexcel', name), 'odd');
    const r = deploy(BUILD_B);
    expect(r.stderr).toContain('Unexpected object name');
    expectUntouched(r, {...BUILD_A, [name]: 'odd'});
  });

  it.each([
    ['silently dropped', 'FAKE_GSUTIL_DROP'],
    ['stored under another name', 'FAKE_GSUTIL_MISPLACE'],
  ])('keeps build A complete when the new page is %s and the old one is still there', (_how, mode) => {
    deploy(BUILD_A);
    const r = deploy(BUILD_B, {[mode]: 'taskpane.html'});
    expect(r.status).not.toBe(0);
    expect(r.stderr).toContain('taskpane.html');
    expect(r.stderr).toContain('nothing was removed');
    expect(liveFile('taskpane.html')).toBe(BUILD_A['taskpane.html']);
    for (const rel of Object.keys(BUILD_A)) expect(live()).toContain(rel);
    expect(liveFile('aaa111.css')).toBe('A');
    expect(calls().some(l => l.includes('cp dist/version.json') || l.includes('cp dist/manifest.xml'))).toBe(false);
    expect(calls().some(l => l.includes('rm '))).toBe(false);
  });

  it('publishes neither manifest.xml nor version.json when a page did not arrive', () => {
    deploy(BUILD_A);
    const r = deploy(BUILD_B, {FAKE_GSUTIL_DROP: 'functions.html'});
    expect(r.status).not.toBe(0);
    expect(r.stderr).toContain('functions.html');
    expect(liveFile('version.json')).toBe(BUILD_A['version.json']);
    expect(liveFile('manifest.xml')).toBe(BUILD_A['manifest.xml']);
    expect(calls().some(l => l.includes('cp dist/version.json') || l.includes('cp dist/manifest.xml'))).toBe(false);
    expect(calls().some(l => l.includes('rm '))).toBe(false);
  });

  it('refuses a build with a wildcard in a file name', () => {
    const r = deploy({...BUILD_B, 'assets/[x].png': 'B'});
    expect(r.status).not.toBe(0);
    expect(calls()).toEqual([]);
  });

  it('removes nothing when the metadata step fails', () => {
    deploy(BUILD_A);
    const r = deploy(BUILD_B, {FAKE_GSUTIL_FAIL_SETMETA: '1'});
    expect(r.status).not.toBe(0);
    expect(live()).toContain('aaa111.css');
    expect(calls().some(l => l.includes('rm '))).toBe(false);
  });

  it('removes nothing when a file of the build is not at its name after the upload', () => {
    deploy(BUILD_A);
    const r = deploy(BUILD_B, {FAKE_GSUTIL_DROP: 'bbb222.css'});
    expect(r.status).not.toBe(0);
    expect(r.stderr).toContain('nothing was removed');
    expect(live()).toContain('aaa111.css');
    // The pages weren't uploaded: the live page still refers to the CSS that is there.
    expect(liveFile('taskpane.html')).toBe(BUILD_A['taskpane.html']);
    expect(calls().some(l => l.includes('cp dist/taskpane.html'))).toBe(false);
    expect(calls().some(l => l.includes('rm '))).toBe(false);
  });
});
