import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import test from 'node:test';

import { apply, inject, name } from '../dsh-plugin.mjs';

test('Harness 加载主技能并获得真实资源目录', () => {
  let skill;
  apply({ skills: { register(definition) { skill = definition; } } });
  assert.equal(name, 'dsh-yf-ppt');
  assert.deepEqual(inject, ['skills']);
  assert.equal(skill.name, 'yf-ppt');
  assert.equal(skill.source, 'runtime');
  assert.equal(skill.resourceBase.kind, 'directory');
  assert.equal(skill.path, join(skill.resourceBase.path, 'SKILL.md'));
  const raw = readFileSync(skill.path, 'utf8');
  assert.equal(skill.description, raw.match(/^description: (.+)$/m)[1]);
  assert.ok(raw.endsWith(skill.content + '\n') || raw.trimEnd().endsWith(skill.content));
  assert.ok(skill.content.includes('references/deepseek-harness.md'));
  assert.ok(skill.content.includes('references/workbuddy.md'));
  assert.match(readFileSync(join(skill.resourceBase.path, 'references/deepseek-harness.md'), 'utf8'), /present/);
});
