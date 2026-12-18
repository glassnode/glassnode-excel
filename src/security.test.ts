/**
 * @jest-environment node
 */
// The add-in's pages carry a Content-Security-Policy, and the manifest keeps the permission
// custom functions need. CONTRIBUTING.md -> Content security policy explains each host.
import {execFileSync} from 'child_process';
import * as fs from 'fs';
import * as os from 'os';
import * as path from 'path';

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

function cspMetas(html: string): string[] {
  return [...html.matchAll(/<meta\s+http-equiv="Content-Security-Policy"\s+content="([^"]*)"/gi)].map(m => m[1]);
}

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

function checkPage(html: string, policy: string) {
  // One policy, before any script or stylesheet: a <meta> policy covers only what loads after it
  expect(cspMetas(html)).toEqual([policy]);
  const head = html.slice(0, html.search(/<meta\s+http-equiv="Content-Security-Policy"/i));
  expect(head).not.toMatch(/<script|<link/i);

  const d = directives(policy);
  expect(d.get('script-src')).not.toContain("'unsafe-inline'");
  expect(policy).not.toContain("'unsafe-eval'");
  expect(policy).not.toMatch(/(^|\s)(\*|https:|http:|data:|blob:)(\s|;|$)/);

  // Every external script and stylesheet the page loads is allowed
  for (const [, src] of html.matchAll(/<script[^>]*\ssrc="(https:[^"]+)"/gi)) {
    expect(allows(d.get('script-src'), src)).toBe(true);
  }
  for (const [, href] of html.matchAll(/<link[^>]*\shref="(https:[^"]+)"/gi)) {
    expect(allows(d.get('style-src') ?? d.get('default-src'), href)).toBe(true);
  }
  // No inline scripts: script-src doesn't allow them
  for (const [, attrs, body] of html.matchAll(/<script([^>]*)>([\s\S]*?)<\/script>/gi)) {
    expect(attrs).toMatch(/\ssrc=/);
    expect(body.trim()).toBe('');
  }
  expect(html).not.toMatch(/\son[a-z]+=/i);
}

describe('content security policy in the source pages', () => {
  it.each(Object.keys(SOURCES))('%s', page => {
    checkPage(read(SOURCES[page]), POLICIES[page]);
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
  function build(mode: 'production' | 'development'): string {
    const outDir = fs.mkdtempSync(path.join(os.tmpdir(), 'glassnode-excel-csp-'));
    const cli = path.join(root, 'node_modules/webpack-cli/bin/cli.js');
    execFileSync(process.execPath, [cli, '--mode', mode, '--output-path', outDir, '--devtool', 'false'], {
      cwd: root,
      stdio: 'pipe',
    });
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

  it("development: adds the dev server's websocket to connect-src", () => {
    const outDir = build('development');
    try {
      for (const page of Object.keys(POLICIES)) {
        const expected = POLICIES[page].replace("connect-src 'self'", "connect-src 'self' wss://localhost:3000");
        checkPage(fs.readFileSync(path.join(outDir, page), 'utf8'), expected);
      }
    } finally {
      fs.rmSync(outDir, {recursive: true, force: true});
    }
  }, 120000);

  it('the dev rewrite fails loudly on a page without the policy', () => {
    // eslint-disable-next-line @typescript-eslint/no-require-imports
    const {addDevConnectSources} = require('../webpack.config.js');
    expect(() => addDevConnectSources('<html></html>', 3000)).toThrow(/connect-src/);
  });
});
