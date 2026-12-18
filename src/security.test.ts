/**
 * @jest-environment node
 */
// The add-in's pages carry a Content-Security-Policy, and the manifest keeps the permission
// custom functions need. CONTRIBUTING.md -> Content security policy explains each host.
import {execFileSync} from 'child_process';
import * as fs from 'fs';
import * as os from 'os';
import * as path from 'path';
import {JSDOM} from 'jsdom';

const root = path.join(__dirname, '..');
const read = (file: string) => fs.readFileSync(path.join(root, file), 'utf8');

const OFFICE = 'https://appsforoffice.microsoft.com';
const TELEMETRY = 'https://*.pipe.aria.microsoft.com';
const COMMON_TAIL = `frame-src ${OFFICE}; object-src 'none'; base-uri 'none'`;

// The exact policy per page. A change here changes what customers allow: see CONTRIBUTING.md
// -> Changes that need advance notice.
const POLICIES: Record<string, string> = {
  'taskpane.html':
    `default-src 'self'; script-src 'self' ${OFFICE}; ` +
    `style-src 'self' 'unsafe-inline' https://res-1.cdn.office.net; font-src https://res-1.cdn.office.net; ` +
    `connect-src 'self' ${OFFICE} ${TELEMETRY}; ${COMMON_TAIL}`,
  'functions.html':
    `default-src 'self'; script-src 'self' ${OFFICE}; style-src 'self' 'unsafe-inline'; ` +
    `connect-src 'self' https://api.glassnode.com ${OFFICE} ${TELEMETRY}; ${COMMON_TAIL}`,
  'commands.html':
    `default-src 'self'; script-src 'self' ${OFFICE}; style-src 'self' 'unsafe-inline'; ` + `connect-src 'self' ${OFFICE} ${TELEMETRY}; ${COMMON_TAIL}`,
};

const SOURCES: Record<string, string> = {
  'taskpane.html': 'src/taskpane/taskpane.html',
  'functions.html': 'src/functions/functions.html',
  'commands.html': 'src/commands/commands.html',
};

function directives(policy: string): Map<string, string[]> {
  return new Map(
    policy
      .split(';')
      .map(d => d.trim().split(/\s+/))
      .filter(d => d[0])
      .map(([name, ...values]) => [name, values]),
  );
}

// Whether a CSP source list allows an absolute URL (enough for the host and keyword forms used here)
function allows(sources: string[], url: string): boolean {
  const {protocol, host} = new URL(url);
  return sources.some(source => {
    const m = source.match(/^(https:)\/\/(\*\.)?([^/]+)/);
    if (!m || m[1] !== protocol) return false;
    return m[2] ? host.endsWith('.' + m[3]) : host === m[3];
  });
}

const PAGE_ORIGIN = 'https://cdn-msoffice.glassnode.com/msexcel/';

function checkPage(html: string, policy: string) {
  const {document} = new JSDOM(html, {url: PAGE_ORIGIN}).window;

  // One policy, in <head>, before any script or stylesheet: a <meta> policy is ignored outside
  // <head> and covers only what loads after it
  const metas = [...document.querySelectorAll('meta')].filter(m => (m.getAttribute('http-equiv') || '').toLowerCase() === 'content-security-policy');
  expect(metas.map(m => m.getAttribute('content'))).toEqual([policy]);
  const meta = metas[0];
  expect(meta.parentElement).toBe(document.head);
  for (const el of document.querySelectorAll('script, link, style, img, iframe')) {
    expect(meta.compareDocumentPosition(el) & meta.DOCUMENT_POSITION_FOLLOWING).toBeTruthy();
  }

  const d = directives(policy);
  expect(d.get('script-src')).not.toContain("'unsafe-inline'");
  expect(policy).not.toContain("'unsafe-eval'");
  expect(policy).not.toMatch(/(^|\s)(\*|https:|http:|data:|blob:)(\s|;|$)/);

  // Every script and stylesheet the page loads is allowed ('self' or a listed host)
  const allowed = (sources: string[], ref: string) => {
    const url = new URL(ref, PAGE_ORIGIN);
    return url.origin === new URL(PAGE_ORIGIN).origin ? sources.includes("'self'") : allows(sources, url.href);
  };
  for (const script of document.querySelectorAll('script')) {
    // No inline scripts: script-src doesn't allow them
    expect(script.hasAttribute('src')).toBe(true);
    expect(script.textContent.trim()).toBe('');
    expect(allowed(d.get('script-src'), script.getAttribute('src'))).toBe(true);
  }
  for (const link of document.querySelectorAll('link[rel~="stylesheet"]')) {
    expect(allowed(d.get('style-src') ?? d.get('default-src'), link.getAttribute('href'))).toBe(true);
  }
  // No inline event handlers
  for (const el of document.querySelectorAll('*')) {
    expect(el.getAttributeNames().filter(n => /^on/i.test(n))).toEqual([]);
  }
}

describe('content security policy in the source pages', () => {
  it.each(Object.keys(SOURCES))('%s', page => {
    checkPage(read(SOURCES[page]), POLICIES[page]);
  });

  it('rejects a policy outside <head> or after a script', () => {
    const page = read(SOURCES['commands.html']);
    const meta = page.match(/<meta http-equiv="Content-Security-Policy"[^>]*>/)[0];
    const inBody = page.replace(meta, '').replace('<body>', '<body>' + meta);
    expect(() => checkPage(inBody, POLICIES['commands.html'])).toThrow();
    const afterScript = page.replace(meta, '').replace('</head>', meta + '</head>');
    expect(() => checkPage(afterScript, POLICIES['commands.html'])).toThrow();
  });

  it('only the functions page may call the API', () => {
    for (const [page, policy] of Object.entries(POLICIES)) {
      expect(policy.includes('https://api.glassnode.com')).toBe(page === 'functions.html');
    }
  });
});

describe('manifest permission', () => {
  it('stays ReadWriteDocument, which custom functions require', () => {
    // Microsoft: "Custom functions require read/write document permissions ... Read-only
    // permissions can result in functions returning the #BUSY! error."
    // https://learn.microsoft.com/office/dev/add-ins/excel/custom-functions-overview
    // The add-in still reads no workbook content: it uses no Excel or Common API besides
    // OfficeRuntime.storage. Don't lower it to Restricted or ReadDocument.
    const manifests = fs.readdirSync(root).filter(f => /^manifest.*\.xml$/.test(f));
    expect(manifests).toEqual(['manifest.xml']);
    expect([...read('manifest.xml').matchAll(/<Permissions>([^<]*)<\/Permissions>/g)].map(m => m[1])).toEqual(['ReadWriteDocument']);
  });
});

describe('built pages', () => {
  // webpack runs in a child process: babel-loader can't load inside Jest's module system
  function build(mode: 'production' | 'development', port?: string): string {
    const outDir = fs.mkdtempSync(path.join(os.tmpdir(), 'glassnode-excel-csp-'));
    const cli = path.join(root, 'node_modules/webpack-cli/bin/cli.js');
    const env = {...process.env};
    delete env.npm_package_config_dev_server_port;
    if (port) env.npm_package_config_dev_server_port = port;
    try {
      execFileSync(process.execPath, [cli, '--mode', mode, '--output-path', outDir, '--devtool', 'false'], {
        cwd: root,
        env,
        stdio: 'pipe',
      });
    } catch (e) {
      fs.rmSync(outDir, {recursive: true, force: true});
      throw e;
    }
    return outDir;
  }

  it('production: each page has the source policy before any script', () => {
    const outDir = build('production');
    try {
      for (const page of Object.keys(POLICIES)) {
        checkPage(fs.readFileSync(path.join(outDir, page), 'utf8'), POLICIES[page]);
      }
      expect(fs.readFileSync(path.join(outDir, 'manifest.xml'), 'utf8')).toContain('<Permissions>ReadWriteDocument</Permissions>');
    } finally {
      fs.rmSync(outDir, {recursive: true, force: true});
    }
  }, 120000);

  it.each([
    ['3000', undefined],
    ['3443', '3443'],
  ])(
    "development: adds the dev server's websocket (port %s) to connect-src",
    (expectedPort, port) => {
      const outDir = build('development', port);
      try {
        for (const page of Object.keys(POLICIES)) {
          const expected = POLICIES[page].replace("connect-src 'self'", `connect-src 'self' wss://localhost:${expectedPort}`);
          checkPage(fs.readFileSync(path.join(outDir, page), 'utf8'), expected);
        }
      } finally {
        fs.rmSync(outDir, {recursive: true, force: true});
      }
    },
    120000,
  );

  it('the dev rewrite fails loudly on a page without the policy', () => {
    // eslint-disable-next-line @typescript-eslint/no-require-imports
    const {addDevConnectSources} = require('../webpack.config.js');
    expect(() => addDevConnectSources('<html></html>', 3000)).toThrow(/connect-src/);
  });
});
