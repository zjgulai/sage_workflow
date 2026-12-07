#!/usr/bin/env node
/**
 * Preflight check for chart-gen: Node.js version and required dependencies.
 *
 * Usage (from the skill root):
 *   node scripts/check-env.mjs
 *
 * Exit code 0 = ready to render; 1 = fix the reported problem first.
 */
import { createRequire } from 'node:module';

const MIN_MAJOR = 18;
const DEPS = ['sharp', 'vega', 'vega-lite'];
const require = createRequire(import.meta.url);

let ok = true;

const major = Number(process.versions.node.split('.')[0]);
if (major < MIN_MAJOR) {
  console.error(`FAIL: Node.js ${process.versions.node} is older than the required >=18.0.0`);
  ok = false;
} else {
  console.log(`OK: Node.js ${process.versions.node}`);
}

for (const dep of DEPS) {
  try {
    require.resolve(dep);
    console.log(`OK: dependency '${dep}' resolves`);
  } catch {
    console.error(`FAIL: cannot resolve '${dep}' - run: cd scripts && npm install`);
    ok = false;
  }
}

if (!ok) {
  console.error('Hint: if installing sharp fails on this platform, render with --svg instead.');
}
process.exit(ok ? 0 : 1);
