// Create the baseline worktree for a self-VRT: a new detached worktree at the
// base revision, plus the public specimens that the candidate adds or
// rewrites, so both renderers draw identical bytes (tests/visual/README.md,
// "Added or changed public specimens"). Built-ins only. Run from the root of
// the candidate checkout:
//   node tests/visual/baseline-worktree.mjs <newWorktreePath> <baseRevision>
//
// The command overwrites nothing an operator could have made: the path must
// not exist, and the specimens go into the tree Git has just checked out. A
// specimen the candidate deletes or renames cannot be compared and stops the
// command before the worktree is created.
import { execFileSync } from 'node:child_process';
import { lstatSync, mkdirSync, realpathSync, rmSync, statSync } from 'node:fs';
import { basename, dirname, join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import { assertPosixHost, isCorpusInputPath, readRegularFile, writeRegularFile } from './checked-read.mjs';

function git(cwd, ...args) {
  return execFileSync('git', ['-C', cwd, ...args], {
    encoding: 'utf8',
    env: Object.fromEntries(Object.entries(process.env).filter(([key]) => !/^GIT_/i.test(key))),
    stdio: ['ignore', 'pipe', 'pipe'],
  });
}

function exists(path) {
  try {
    lstatSync(path);
    return true;
  } catch {
    return false;
  }
}

/** Specimens of `source`'s working tree that differ from `revision`, as
 * `[status, repositoryPath]` pairs. Renames are reported as a deletion and an
 * addition. */
function specimenChanges(source, revision) {
  const fields = git(
    source, 'diff', '--name-status', '--no-renames', '-z', revision, '--',
    'packages/docx/public/corpus', 'packages/xlsx/public/corpus', 'packages/pptx/public/corpus',
  ).split('\0').filter(Boolean);
  const changes = [];
  for (let index = 0; index < fields.length; index += 2) {
    if (isCorpusInputPath(fields[index + 1])) changes.push([fields[index], fields[index + 1]]);
  }
  return changes;
}

// Canonical form of a path that may not exist yet: the deepest existing
// ancestor resolved, the missing components appended (Git records this form).
function canonicalPath(path) {
  const missing = [];
  let ancestor = path;
  while (!exists(ancestor) && dirname(ancestor) !== ancestor) {
    missing.unshift(basename(ancestor));
    ancestor = dirname(ancestor);
  }
  return join(realpathSync(ancestor), ...missing);
}

// Whether `path` (which may not exist yet) lies in or below `root`, decided by
// directory identity (dev + inode) of its existing ancestors, so neither a
// name that starts with `..` nor a case alias on a case-insensitive file
// system can pass for an outside path.
function isInside(path, root) {
  const { dev, ino } = lstatSync(root);
  let ancestor = path;
  while (!exists(ancestor) && dirname(ancestor) !== ancestor) ancestor = dirname(ancestor);
  for (let current = realpathSync(ancestor); ; current = dirname(current)) {
    const stat = lstatSync(current);
    if (stat.dev === dev && stat.ino === ino) return true;
    if (dirname(current) === current) return false;
  }
}

/** Create a detached worktree of the checkout `source` at `base` in the new
 * directory `destination` and write into it the specimens that `source`'s
 * working tree adds or modifies relative to `base`. Returns the worktree's
 * real path and the copied repository paths. If the checkout or a write
 * fails, the worktree this call registered is removed again. */
export function createBaselineWorktree({ source, destination: requested, base }) {
  assertPosixHost();
  // A `..` component is resolved lexically by path.resolve but through
  // symlinks by Git, so the two could disagree on the destination: refuse it.
  if (String(requested).split('/').includes('..')) {
    throw new Error(`baseline worktree path must not contain '..': ${requested}`);
  }
  // One absolute path for the preflight, `git worktree add` and rollback.
  const destination = resolve(requested);
  let from;
  try {
    from = realpathSync(git(source, 'rev-parse', '--show-toplevel').replace(/\n$/, ''));
  } catch {
    throw new Error(`candidate checkout is not a Git checkout: ${source}`);
  }
  if (from !== realpathSync(source)) {
    throw new Error(`run from the root of the candidate checkout: ${source} is inside ${from}`);
  }
  if (exists(destination)) {
    throw new Error(`baseline worktree path already exists: ${destination}`);
  }
  for (let ancestor = dirname(destination); dirname(ancestor) !== ancestor; ancestor = dirname(ancestor)) {
    if (exists(ancestor)) {
      try {
        statSync(ancestor);
      } catch {
        throw new Error(`baseline worktree path runs through a dangling symlink: ${ancestor}`);
      }
      break;
    }
  }
  if (isInside(destination, from)) {
    throw new Error(`baseline worktree must be outside the candidate checkout: ${destination}`);
  }
  const revision = git(from, 'rev-parse', '--verify', `${base}^{commit}`).trim();
  const changes = specimenChanges(from, revision);
  const removed = changes.filter(([status]) => status !== 'A' && status !== 'M');
  if (removed.length > 0) {
    throw new Error(
      'the self-VRT cannot compare specimens the candidate deletes or renames: '
      + removed.map(([status, path]) => `${status} ${path}`).join(', '),
    );
  }
  const copies = changes.map(([, path]) => ({ path, data: readRegularFile(join(from, path)) }));
  // `git worktree list --porcelain -z`: one record per worktree, each
  // starting with `worktree <path>`; Git adds `prunable` when the
  // registration no longer matches a valid worktree there.
  const records = () => {
    const list = [];
    for (const field of git(from, 'worktree', 'list', '--porcelain', '-z').split('\0')) {
      if (field.startsWith('worktree ')) {
        list.push({ path: field.slice('worktree '.length), prunable: false, locked: false });
      } else if (field === 'prunable' || field.startsWith('prunable ')) list[list.length - 1].prunable = true;
      else if (field === 'locked' || field.startsWith('locked ')) list[list.length - 1].locked = true;
    }
    return list;
  };
  const registered = () => records().map(({ path }) => path);
  // Git records the canonical path; the parent may not exist yet.
  const canonical = () => canonicalPath(destination);
  // A moved worktree keeps its registration at the old path; never create
  // (or later roll back) a destination Git already has registered.
  // A registration whose directory is gone (a moved worktree) cannot be told
  // apart from an alias of the destination by any path comparison on a
  // case- or normalization-insensitive file system, so refuse while one
  // exists (fail closed); `git worktree prune` or moving it back clears it.
  // A locked registration (another session's, kept on purpose) is never
  // pruned, so it cannot block every run. No spelling comparison can rule out
  // that a destination aliases its missing path (or that Git would create
  // that path as an ancestor of the destination), so refuse whenever the
  // destination would be created in the same existing directory, decided by
  // identity, as the locked path's nearest existing ancestor.
  // The nearest ancestor that resolves to an existing directory, following
  // symlinks as Git does; a dangling link counts as missing.
  const anchor = (path) => {
    for (let ancestor = path; ; ancestor = dirname(ancestor)) {
      try {
        const stat = statSync(ancestor);
        // A file where a directory was is not where Git would create anything.
        if (stat.isDirectory()) return `${stat.dev}:${stat.ino}`;
        if (dirname(ancestor) === ancestor) throw new Error(`no existing directory above ${path}`);
      } catch (error) {
        if (error.code !== 'ENOENT' && error.code !== 'ENOTDIR') throw error;
        if (dirname(ancestor) === ancestor) throw error;
      }
    }
  };
  // A symlink on the locked path's way (dangling or not) can be made to
  // resolve anywhere, including into the destination about to be created, so
  // such a registration blocks every run.
  const throughSymlink = (path) => {
    for (let current = path; dirname(current) !== current; current = dirname(current)) {
      try {
        if (lstatSync(current).isSymbolicLink()) return true;
      } catch (error) {
        if (error.code !== 'ENOENT' && error.code !== 'ENOTDIR') throw error;
      }
    }
    return false;
  };
  // Following stat: a dangling link at the registered path is missing.
  const resolvesToDirectory = (path) => {
    try {
      return statSync(path).isDirectory();
    } catch {
      return false;
    }
  };
  const stale = records()
    .filter(({ path, prunable, locked }) => (prunable || !resolvesToDirectory(path))
      && (!locked || throughSymlink(path) || anchor(path) === anchor(destination)))
    .map(({ path }) => path);
  if (stale.length > 0) {
    throw new Error(
      `Git has a stale worktree registration (${stale.join(', ')}); `
      + 'restore its directory or run `git worktree prune`, then retry',
    );
  }
  if (registered().includes(canonical())) {
    throw new Error(`baseline worktree path is already registered with Git: ${destination}`);
  }
  let worktree;
  try {
    git(from, 'worktree', 'add', '--quiet', '--detach', destination, revision);
    worktree = realpathSync(destination);
    for (const { path, data } of copies) {
      let current = worktree;
      for (const component of dirname(path).split('/')) {
        current = join(current, component);
        if (!exists(current)) mkdirSync(current);
        else if (!lstatSync(current).isDirectory()) throw new Error(`not a directory at the base revision: ${current}`);
      }
      writeRegularFile(join(worktree, path), data);
    }
  } catch (error) {
    // Undo only the destination this call created (the path did not exist
    // before; a failing checkout hook leaves it registered), so that the
    // command can be run again. Other registrations are never touched: no
    // repository-wide prune.
    if (registered().includes(canonical())) {
      git(from, 'worktree', 'remove', '--force', destination);
    } else if (exists(destination)) {
      rmSync(destination, { recursive: true, force: true });
    }
    throw error;
  }
  return { worktree, copied: copies.map(({ path }) => path) };
}

// Canonical paths, so that the command also runs when invoked through a
// symlink; a non-file argv[1] (stdin `-`, REPL) is simply not this script.
function isEntryPoint() {
  try {
    return Boolean(process.argv[1]) && realpathSync(process.argv[1]) === realpathSync(fileURLToPath(import.meta.url));
  } catch {
    return false;
  }
}

if (isEntryPoint()) {
  const [destination, base, ...rest] = process.argv.slice(2);
  if (!destination || !base || rest.length > 0) {
    console.error('usage: node tests/visual/baseline-worktree.mjs <newWorktreePath> <baseRevision>');
    process.exit(2);
  }
  try {
    const { worktree, copied } = createBaselineWorktree({
      source: process.cwd(), destination, base,
    });
    console.log(`created ${worktree} with ${copied.length} copied specimen(s)`);
    for (const path of copied) console.log(`  ${path}`);
  } catch (error) {
    console.error(error.message);
    process.exit(1);
  }
}
