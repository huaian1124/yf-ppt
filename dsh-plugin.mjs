import { readFileSync } from 'node:fs';
import { dirname } from 'node:path';
import { fileURLToPath } from 'node:url';

export const name = 'dsh-yf-ppt';
export const inject = ['skills'];

export function apply(ctx) {
  const path = fileURLToPath(new URL('./SKILL.md', import.meta.url));
  const markdown = readFileSync(path, 'utf8');
  const frontmatter = /^---\r?\n([\s\S]*?)\r?\n---\r?\n([\s\S]*)$/.exec(markdown);
  // shortcut: 本仓的 name 和 description 均为单行，使用多行 YAML 时改用完整解析器。
  const skillName = frontmatter?.[1].match(/^name: (.+)$/m)?.[1];
  const description = frontmatter?.[1].match(/^description: (.+)$/m)?.[1];
  if (skillName !== 'yf-ppt' || !description) {
    throw new Error('yf-PPT 插件中的 SKILL.md 缺少有效的技能元数据。');
  }
  ctx.skills.register({
    name: skillName,
    description,
    path,
    source: 'runtime',
    resourceBase: { kind: 'directory', path: dirname(path) },
    content: frontmatter[2].trim(),
  });
}
