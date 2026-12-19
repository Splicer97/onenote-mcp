import { existsSync } from 'node:fs';

if (process.env.HUSKY !== '0' && existsSync('.git') && existsSync('node_modules/husky/package.json')) {
  const { default: husky } = await import('husky');
  const message = husky();
  if (message) throw new Error(message);
}
