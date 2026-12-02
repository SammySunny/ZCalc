import {defineConfig} from '@playwright/test';
import base from './playwright.config';

export default defineConfig({
  ...base,
  testMatch:['**/install.spec.ts','**/fonts.spec.ts','**/mobile.spec.ts','**/lifecycle.spec.ts','**/updates.spec.ts','**/share.spec.ts','**/analytics.spec.ts'],
  use:{...base.use,browserName:'firefox',channel:undefined},
});
