import { defineConfig } from 'astro/config';
import starlight from '@astrojs/starlight';
import handsonKit from 'handson-kit';

const repoUrl = 'https://github.com/seekseep/openapi-design-doc-handson';

export default defineConfig({
  site: 'https://seekseep.github.io',
  base: '/openapi-design-doc-handson',
  trailingSlash: 'always',
  integrations: [
    starlight({
      plugins: [
        handsonKit({
          repo: repoUrl,
          // handsondo.dev にも同じ教材があるので、検索エンジンにはそちらを本物と伝える
          canonicalSite: 'https://handsondo.dev',
        }),
      ],
      title: 'OpenAPI から詳細設計書を作るハンズオン',
      description: 'OpenAPI（YAML）1 つから、Excel の詳細設計書と TypeScript の型を作る',
      locales: {
        root: { label: '日本語', lang: 'ja' },
      },
      sidebar: [
        { label: 'はじめに', link: '/' },
        { label: '進め方', link: '/getting-started/' },
        { label: '準備', items: [{ autogenerate: { directory: '00-setup' } }] },
        { label: '01. 詳細設計書を作る', items: [{ autogenerate: { directory: '01-design-doc' } }] },
        { label: '02. TypeScript の型を作る', items: [{ autogenerate: { directory: '02-typescript' } }] },
      ],
    }),
  ],
});
