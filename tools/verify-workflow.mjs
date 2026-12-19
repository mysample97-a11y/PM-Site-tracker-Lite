/**
 * Workflow layout check.
 *
 * GitHub's deploy step can look for the Pages artifact before it is visible when
 * the upload and the deploy run in the same job, failing with "Found 0
 * artifact(s)". The upload and the deploy must be in different jobs, with the
 * deploy waiting for the upload (needs:). This is a plain-text check, so it needs
 * no YAML library and runs in the same place as the other tests.
 *
 * Run: node tools/verify-workflow.mjs
 */
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const root = path.dirname(path.dirname(fileURLToPath(import.meta.url)));

/** Splits a workflow into { jobName: text } by the two-space-indented keys under "jobs:". */
export function jobsOf(yaml) {
  const lines = yaml.split('\n');
  const start = lines.findIndex((l) => /^jobs:\s*$/.test(l));
  if (start < 0) return {};
  const jobs = {};
  let name = null;
  for (const line of lines.slice(start + 1)) {
    const m = /^  ([A-Za-z0-9_-]+):\s*$/.exec(line);
    if (m) { name = m[1]; jobs[name] = []; continue; }
    if (name) jobs[name].push(line);
  }
  return Object.fromEntries(Object.entries(jobs).map(([k, v]) => [k, v.join('\n')]));
}

export function checkLayout(yaml) {
  const problems = [];
  const jobs = jobsOf(yaml);
  const withAction = (re) => Object.keys(jobs).filter((j) => re.test(jobs[j]));
  const uploaders = withAction(/actions\/upload-pages-artifact@/);
  const deployers = withAction(/actions\/deploy-pages@/);
  if (uploaders.length !== 1) problems.push(`expected one job that uploads the Pages artifact, found ${uploaders.length}`);
  if (deployers.length !== 1) problems.push(`expected one job that deploys Pages, found ${deployers.length}`);
  if (uploaders.length === 1 && deployers.length === 1) {
    const [up] = uploaders, [dep] = deployers;
    if (up === dep) problems.push(`upload and deploy are both in job "${up}": GitHub can look for the artifact before it is visible ("Found 0 artifact(s)")`);
    else {
      const needs = /^\s{4}needs:\s*(.+)$/m.exec(jobs[dep]);
      const list = needs ? needs[1].replace(/[\[\]'"]/g, '').split(/[\s,]+/).filter(Boolean) : [];
      if (!list.includes(up)) problems.push(`deploy job "${dep}" does not wait for "${up}" (needs: ${list.join(', ') || 'nothing'})`);
    }
  }
  const deployJob = deployers[0] ? jobs[deployers[0]] : '';
  if (deployers[0] && !/pages:\s*write/.test(deployJob)) problems.push('the deploy job lacks "pages: write"');
  if (deployers[0] && !/id-token:\s*write/.test(deployJob)) problems.push('the deploy job lacks "id-token: write"');
  if (deployers[0] && !/name:\s*github-pages/.test(deployJob)) problems.push('the deploy job is not in the "github-pages" environment');
  return problems;
}

if (process.argv[1] === fileURLToPath(import.meta.url)) {
  let pass = 0, fail = 0;
  const check = (name, cond, detail = '') => { if (cond) pass++; else { fail++; console.log(`  ✗ ${name}${detail ? ` — ${detail}` : ''}`); } };

  const file = fs.readFileSync(path.join(root, '.github/workflows/test.yml'), 'utf8');
  const jobs = Object.keys(jobsOf(file));
  check('the workflow has test, build and deploy jobs', ['test', 'build', 'deploy'].every((j) => jobs.includes(j)), jobs.join(','));
  const problems = checkLayout(file);
  check('upload and deploy are in separate jobs, with the deploy waiting', problems.length === 0, problems.join('; '));
  check('the Pages actions are on the current major version (v5)', /upload-pages-artifact@v5/.test(file) && /deploy-pages@v5/.test(file));
  check('deploying is limited to pushes to main', /if: github\.event_name != 'pull_request' && github\.ref == 'refs\/heads\/main'/.test(jobsOf(file).build));
  check('the build job waits for the tests', /needs:\s*test/.test(jobsOf(file).build));
  check('only the page files are published, not the tests or tools', /cp -r index\.html assets js templates _site\//.test(file));

  // The checker must catch the layout that failed.
  const merged = [
    'jobs:', '  deploy:', '    runs-on: ubuntu-latest', '    permissions:', '      pages: write', '      id-token: write',
    '    environment:', '      name: github-pages', '    steps:',
    '      - uses: actions/upload-pages-artifact@v5', '      - uses: actions/deploy-pages@v5',
  ].join('\n');
  check('the failing layout (upload and deploy in one job) is detected', checkLayout(merged).some((p) => /both in job "deploy"/.test(p)), checkLayout(merged).join('; '));
  const noNeeds = file.replace(/    needs: build\n/, '');
  check('a deploy job that does not wait for the build is detected', checkLayout(noNeeds).some((p) => /does not wait/.test(p)));
  const noPerm = file.replace(/      pages: write\n/, '');
  check('a deploy job without pages: write is detected', checkLayout(noPerm).some((p) => /pages: write/.test(p)));
  check('a workflow with no Pages steps is reported, not passed', checkLayout('jobs:\n  test:\n    steps: []\n').length >= 2);

  console.log(`\n${pass} passed, ${fail} failed`);
  if (fail) process.exit(1);
  console.log('\nWorkflow layout verified.');
}
