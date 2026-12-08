// An in-memory stand-in for the parts of the GitHub REST API that GitSheet uses: repository
// info, branches, refs (with fast-forward checks), the Git database API (blobs, trees, commits)
// and the contents API that creates the first commit in an empty repository. Plug it into the
// gas-mock runtime with createAddonRuntime(SRC, { fetch: gh.handler }), or use setUp() below.
import crypto from 'node:crypto';
import assert from 'node:assert/strict';
import { fileURLToPath } from 'node:url';
import { createAddonRuntime } from '../tools/gas-mock/index.mjs';

export const SRC = fileURLToPath(new URL('../src/', import.meta.url));
export const TOKEN = 'github_pat_TEST0123456789abcdefABCDEF';
export const FOLDER = 'budget';

export function createFakeGitHub({ owner = 'octo', repo = 'data', defaultBranch = 'main', empty = false, token = TOKEN, canPush = true } = {}) {
  const blobs = new Map();
  const trees = new Map();
  const commits = new Map();
  const refs = new Map();
  const calls = [];
  let clock = Date.parse('2026-11-30T12:00:00Z');

  const sha1 = data => crypto.createHash('sha1').update(data).digest('hex');
  const putBlob = buffer => {
    const sha = sha1(Buffer.concat([Buffer.from(`blob ${buffer.length}\0`), buffer]));
    blobs.set(sha, buffer);
    return sha;
  };
  const putTree = entries => {
    const sorted = [...entries].sort((a, b) => a.path.localeCompare(b.path));
    const sha = sha1(`tree ${JSON.stringify(sorted)}`);
    trees.set(sha, sorted);
    return sha;
  };
  // files: { 'a/b.csv': blobSha } -> nested trees
  const buildTree = files => {
    const here = [];
    const dirs = {};
    for (const [path, sha] of Object.entries(files)) {
      const [first, ...rest] = path.split('/');
      if (rest.length) (dirs[first] ??= {})[rest.join('/')] = sha;
      else here.push({ path: first, mode: '100644', type: 'blob', sha });
    }
    for (const [name, sub] of Object.entries(dirs)) here.push({ path: name, mode: '040000', type: 'tree', sha: buildTree(sub) });
    return putTree(here);
  };
  const flatten = (treeSha, prefix = '') => {
    const out = {};
    for (const entry of trees.get(treeSha) ?? []) {
      if (entry.type === 'tree') Object.assign(out, flatten(entry.sha, `${prefix}${entry.path}/`));
      else out[prefix + entry.path] = entry.sha;
    }
    return out;
  };
  const putCommit = (tree, parents, message, author, committer) => {
    clock += 60000;
    const commit = { tree, parents, message, author: author ?? { name: 'Octo Cat', email: 'octo@example.com' }, committer: committer ?? null, date: new Date(clock).toISOString() };
    const sha = sha1(`commit ${JSON.stringify(commit)} ${commits.size}`);
    commits.set(sha, commit);
    return sha;
  };
  const ancestors = sha => {
    const seen = new Set();
    const queue = [sha];
    while (queue.length) {
      const s = queue.shift();
      if (!s || seen.has(s)) continue;
      seen.add(s);
      queue.push(...(commits.get(s)?.parents ?? []));
    }
    return seen;
  };
  const filesAt = sha => flatten(commits.get(sha).tree);

  if (!empty) refs.set(defaultBranch, putCommit(buildTree({ 'README.md': putBlob(Buffer.from('# data\n')) }), [], 'Initial commit'));

  const json = (code, body) => ({ code, body });
  const notFound = () => json(404, { message: 'Not Found', documentation_url: 'https://docs.github.com/rest' });

  function handler(url, params = {}) {
    const method = String(params.method ?? 'get').toLowerCase();
    const auth = params.headers?.Authorization;
    calls.push({ method, url, auth });
    if (auth !== `Bearer ${token}`) return json(401, { message: 'Bad credentials' });
    const u = new URL(url);
    if (u.origin !== 'https://api.github.com') return notFound();
    const path = decodeURIComponent(u.pathname);
    const body = params.payload ? JSON.parse(params.payload) : null;
    const base = `/repos/${owner}/${repo}`;
    if (path !== base && !path.startsWith(`${base}/`)) return notFound();
    const rest = path.slice(base.length);
    let m;

    if (rest === '' && method === 'get') {
      return json(200, { full_name: `${owner}/${repo}`, default_branch: defaultBranch, private: true, permissions: { admin: false, push: canPush, pull: true } });
    }
    if (rest === '/branches' && method === 'get') {
      return json(200, [...refs].map(([name, sha]) => ({ name, commit: { sha } })));
    }
    if ((m = /^\/git\/ref\/heads\/(.+)$/.exec(rest)) && method === 'get') {
      if (!refs.size) return json(409, { message: 'Git Repository is empty.' });
      return refs.has(m[1]) ? json(200, { ref: `refs/heads/${m[1]}`, object: { sha: refs.get(m[1]), type: 'commit' } }) : notFound();
    }
    if (method !== 'get' && !canPush) return json(403, { message: 'Resource not accessible by personal access token' });
    if ((m = /^\/git\/refs\/heads\/(.+)$/.exec(rest)) && method === 'patch') {
      if (!refs.has(m[1])) return json(422, { message: 'Reference does not exist' });
      if (!commits.has(body.sha)) return json(422, { message: 'Object does not exist' });
      if (!body.force && !ancestors(body.sha).has(refs.get(m[1]))) return json(422, { message: 'Update is not a fast forward' });
      refs.set(m[1], body.sha);
      return json(200, { ref: `refs/heads/${m[1]}`, object: { sha: body.sha } });
    }
    if (rest === '/git/refs' && method === 'post') {
      const name = String(body.ref).replace(/^refs\/heads\//, '');
      if (refs.has(name)) return json(422, { message: 'Reference already exists' });
      if (!commits.has(body.sha)) return json(422, { message: 'Object does not exist' });
      refs.set(name, body.sha);
      return json(201, { ref: body.ref, object: { sha: body.sha } });
    }
    if ((m = /^\/git\/commits\/([0-9a-f]{40})$/.exec(rest)) && method === 'get') {
      const c = commits.get(m[1]);
      return c ? json(200, { sha: m[1], tree: { sha: c.tree }, message: c.message, parents: c.parents.map(sha => ({ sha })) }) : notFound();
    }
    if ((m = /^\/git\/trees\/([0-9a-f]{40})$/.exec(rest)) && method === 'get') {
      return trees.has(m[1]) ? json(200, { sha: m[1], tree: trees.get(m[1]), truncated: false }) : notFound();
    }
    if (rest === '/git/blobs' && method === 'post') {
      if (!refs.size) return json(409, { message: 'Git Repository is empty.' });
      return json(201, { sha: putBlob(Buffer.from(body.content, body.encoding === 'base64' ? 'base64' : 'utf8')) });
    }
    if ((m = /^\/git\/blobs\/([0-9a-f]{40})$/.exec(rest)) && method === 'get') {
      const buffer = blobs.get(m[1]);
      return buffer ? json(200, { sha: m[1], encoding: 'base64', size: buffer.length, content: buffer.toString('base64').replace(/(.{60})/g, '$1\n') }) : notFound();
    }
    if (rest === '/git/trees' && method === 'post') {
      if (body.base_tree && !trees.has(body.base_tree)) return json(422, { message: 'Invalid tree info' });
      const files = body.base_tree ? flatten(body.base_tree) : {};
      for (const entry of body.tree) {
        if (entry.sha === null) delete files[entry.path];
        else if (entry.content !== undefined) files[entry.path] = putBlob(Buffer.from(entry.content));
        else if (!blobs.has(entry.sha)) return json(422, { message: 'Invalid tree info' });
        else files[entry.path] = entry.sha;
      }
      return json(201, { sha: buildTree(files) });
    }
    if (rest === '/git/commits' && method === 'post') {
      if (!trees.has(body.tree) || !body.parents.every(p => commits.has(p))) return json(422, { message: 'Invalid commit' });
      return json(201, { sha: putCommit(body.tree, body.parents, body.message, body.author, body.committer) });
    }
    if ((m = /^\/contents\/(.+)$/.exec(rest)) && method === 'put') {
      const branch = body.branch ?? defaultBranch;
      const parent = refs.get(branch);
      const files = parent ? filesAt(parent) : {};
      files[m[1]] = putBlob(Buffer.from(body.content, 'base64'));
      const sha = putCommit(buildTree(files), parent ? [parent] : [], body.message);
      refs.set(branch, sha);
      return json(201, { content: { path: m[1] }, commit: { sha } });
    }
    return notFound();
  }

  return {
    handler,
    calls,
    refs,
    token,
    /** Text of every file at a branch or commit: { path: content } */
    files(branchOrSha) {
      const sha = refs.get(branchOrSha) ?? branchOrSha;
      return Object.fromEntries(Object.entries(filesAt(sha)).map(([p, blob]) => [p, blobs.get(blob).toString('utf8')]));
    },
    message(branchOrSha) {
      return commits.get(refs.get(branchOrSha) ?? branchOrSha).message;
    },
    /** The commits of a branch, newest first: [{ sha, message, author, committer, parents }] */
    log(branch) {
      const out = [];
      for (let sha = refs.get(branch); sha; sha = commits.get(sha).parents[0]) out.push({ sha, ...commits.get(sha) });
      return out;
    },
    /** Simulate someone else pushing a commit that changes files. */
    push(branch, changes, message = 'Change from someone else') {
      const parent = refs.get(branch);
      const files = parent ? filesAt(parent) : {};
      for (const [p, content] of Object.entries(changes)) {
        if (content === null) delete files[p];
        else files[p] = putBlob(Buffer.from(content));
      }
      const sha = putCommit(buildTree(files), parent ? [parent] : [], message);
      refs.set(branch, sha);
      return sha;
    },
  };
}

/** A spreadsheet with one sheet of data, in the script's time zone (Etc/UTC, as in the manifest). */
export function workbook(sheets = {}) {
  return {
    name: 'Budget 2026',
    sheets: {
      Budget: [['Item', 'Amount'], ['Rent', 1200], ['Food', 350.5]],
      ...sheets,
    },
  };
}

/**
 * A runtime for GitSheet connected to the fake repository octo/data (folder "budget"): the
 * settings are saved the way the Settings dialog saves them. connect: false leaves GitHub unset.
 */
export function setUp({ gh = createFakeGitHub(), spreadsheet = workbook(), settings = {}, connect = true, ...options } = {}) {
  const rt = createAddonRuntime(SRC, { spreadsheet, fetch: gh.handler, timeZone: 'Etc/UTC', ...options });
  if (rt.loadError) throw rt.loadError;
  if (connect) {
    const saved = rt.callFromClient('saveSettings', { repoUrl: 'https://github.com/octo/data', githubToken: TOKEN, pathPrefix: FOLDER, ...settings });
    assert.equal(saved.success, true, saved.error);
  }
  return { rt, gh };
}

/** Replaces a sheet's contents (rt.setValues only overwrites the given cells). */
export function replaceSheet(rt, name, rows) {
  rt.sheet(name).clearContents();
  rt.setValues(name, rows);
}
