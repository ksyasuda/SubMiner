import test from 'node:test';
import assert from 'node:assert/strict';
import { readdirSync } from 'node:fs';
import { resolve } from 'node:path';
import {
  commandPositions,
  jobSteps,
  readWorkflow,
  stepRunsCommand,
  stepsReadingUndeclaredEnv,
  templateExpressionsInRunBodies,
} from './workflow-test-helpers';

// Policy lints that apply to workflows live in this single parsed-YAML suite.
const workflowsDir = resolve(__dirname, '../.github/workflows');
const workflowPath = (file: string): string => resolve(workflowsDir, file);
const workflows = readdirSync(workflowsDir)
  .filter((file) => /\.ya?ml$/.test(file))
  .sort()
  .map((file) => ({ file, workflow: readWorkflow(workflowPath(file)) }));

test('workflow policy lint finds the workflow files', () => {
  assert.ok(workflows.length > 0);
});

for (const { file, workflow } of workflows) {
  test(`${file} passes values to shell through env, not template expressions`, () => {
    assert.deepEqual(templateExpressionsInRunBodies(workflow), []);
    assert.deepEqual(stepsReadingUndeclaredEnv(workflow), []);
  });
}

test('reusable workflows default to read-only contents and do not persist checkout credentials', () => {
  const reusable = workflows.filter(
    ({ workflow }) => workflow.on && 'workflow_call' in workflow.on,
  );
  assert.ok(reusable.length > 0);

  for (const { file, workflow } of reusable) {
    assert.deepEqual(workflow.permissions, { contents: 'read' }, file);
    for (const [job, definition] of Object.entries(workflow.jobs ?? {})) {
      for (const step of definition?.steps ?? []) {
        if (step.uses?.startsWith('actions/checkout@')) {
          assert.equal(step.with?.['persist-credentials'], false, `${file}/${job}`);
        }
      }
    }
  }
});

test('quality gate blocks on high-severity audit findings', () => {
  const qualityGateWorkflow = readWorkflow(workflowPath('quality-gate.yml'));
  const auditStep = jobSteps(qualityGateWorkflow, 'quality-gate').find((step) =>
    stepRunsCommand(step, /^bun audit --audit-level high\b/),
  );
  assert.ok(auditStep, 'quality gate must run bun audit --audit-level high');
  assert.equal(auditStep['continue-on-error'] ?? false, false);
});

test('each release build job installs stats dependencies before packaging', () => {
  const workflow = readWorkflow(workflowPath('package-release.yml'));
  for (const job of ['build-linux', 'build-macos', 'build-windows']) {
    const steps = jobSteps(workflow, job);
    const install = steps.findIndex((step) =>
      step.run?.includes('cd stats && bun install --frozen-lockfile'),
    );
    const build = steps.findIndex((step) =>
      /bun run build:(appimage|mac|win)/.test(step.run ?? ''),
    );
    assert(install >= 0 && build > install, `${job} must install stats before packaging`);
  }
});

test('stable release verifies the committed changelog before creating or editing the release', () => {
  const steps = jobSteps(readWorkflow(workflowPath('release.yml')), 'release');
  const checkIndex = steps.findIndex((step) =>
    stepRunsCommand(step, /^bun run changelog:check --version "\$RELEASE_VERSION"/),
  );
  const publishIndex = steps.findIndex((step) =>
    stepRunsCommand(step, /^gh release (create|edit)\b/),
  );

  assert.notEqual(checkIndex, -1);
  assert.notEqual(publishIndex, -1);
  assert.ok(checkIndex < publishIndex);
});

test('release callers pass only the declared packaging secrets', () => {
  const prereleaseWorkflow = readWorkflow(workflowPath('prerelease.yml'));
  const packageWorkflow = readWorkflow(workflowPath('package-release.yml'));
  const signingSecrets = [
    'CSC_LINK',
    'CSC_KEY_PASSWORD',
    'APPLE_ID',
    'APPLE_APP_SPECIFIC_PASSWORD',
    'APPLE_TEAM_ID',
  ];
  const optionalSecrets = ['SUBMINER_TMDB_API_KEY'];
  assert.deepEqual(packageWorkflow.on?.workflow_call?.secrets, {
    ...Object.fromEntries(signingSecrets.map((name) => [name, { required: true }])),
    ...Object.fromEntries(optionalSecrets.map((name) => [name, { required: false }])),
  });
  for (const workflow of [prereleaseWorkflow, readWorkflow(workflowPath('release.yml'))]) {
    assert.equal(workflow.jobs?.package?.uses, './.github/workflows/package-release.yml');
    assert.deepEqual(
      workflow.jobs?.package?.secrets,
      Object.fromEntries(
        [...signingSecrets, ...optionalSecrets].map((name) => [
          name,
          '${{ secrets.' + name + ' }}',
        ]),
      ),
    );
  }
});

test('prerelease workflow rejects committed notes generated for a different beta or rc', () => {
  const prereleaseWorkflow = readWorkflow(workflowPath('prerelease.yml'));
  const steps = jobSteps(prereleaseWorkflow, 'release');
  const checkIndex = steps.findIndex((step) =>
    stepRunsCommand(
      step,
      /^bun run changelog:check-prerelease-notes --version "\$RELEASE_VERSION"/,
    ),
  );
  const publishIndex = steps.findIndex((step) =>
    stepRunsCommand(step, /^gh release (create|edit)\b/),
  );

  assert.notEqual(checkIndex, -1);
  assert.notEqual(publishIndex, -1);
  assert.ok(checkIndex < publishIndex);
});

test('prerelease stays a draft until every asset is uploaded', () => {
  const prereleaseWorkflow = readWorkflow(workflowPath('prerelease.yml'));
  const commands = jobSteps(prereleaseWorkflow, 'release')
    .flatMap((step) => commandPositions(step))
    .filter((command) => /^gh release (create|edit|upload)\b/.test(command));
  const uploads = commands.flatMap((command, index) =>
    command.startsWith('gh release upload') ? [index] : [],
  );
  const lastUpload = Math.max(-1, ...uploads);
  const undraft = commands.findIndex((command) => /\s--draft=false\b/.test(command));

  assert.notEqual(lastUpload, -1);
  assert.ok(undraft > lastUpload, 'the release must only be undrafted after the last upload');
  for (const command of commands.slice(0, lastUpload)) {
    if (/^gh release (create|edit)\b/.test(command)) {
      assert.match(command, /\s--draft(\s|$)/, `published before upload: ${command}`);
    }
  }
});
