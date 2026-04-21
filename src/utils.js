import { resolve, sep, dirname } from 'path';
import { realpath } from 'fs/promises';
import { homedir } from 'os';

function isFsRoot(p) {
  return /^[A-Za-z]:[/\\]?$/.test(p) || p === '/';
}

const _safeRoots = [resolve(homedir())];
const _cwd = resolve(process.cwd());
if (!isFsRoot(_cwd)) _safeRoots.push(_cwd);

export const SAFE_ROOTS = _safeRoots.map(p => p.toLowerCase());

/**
 * Throws if filePath resolves outside SAFE_ROOTS (home dir + cwd).
 * Uses realpath() to prevent symlink/junction escapes.
 */
export async function assertSafePath(filePath) {
  let realAbs;
  try {
    realAbs = (await realpath(filePath)).toLowerCase();
  } catch (err) {
    if (err.code !== 'ENOENT') throw err;
    // Write path: file doesn't exist yet — validate the parent directory instead.
    const parent = dirname(resolve(filePath));
    try {
      realAbs = (await realpath(parent)).toLowerCase();
    } catch {
      realAbs = resolve(filePath).toLowerCase();
    }
  }

  const allowed = SAFE_ROOTS.some(r => realAbs === r || realAbs.startsWith(r + sep));
  if (!allowed) {
    throw new Error(
      'Access denied: path must be within the home directory or current working directory.'
    );
  }
}
