import { defineConfig } from 'vitepress'

const repository = 'https://github.com/Kevinjohn/oss-adonisjs-simple-spreadsheet'

export default defineConfig({
  title: 'Simple Spreadsheet for AdonisJS',
  description:
    'Streaming, bounded, formula-safe CSV and .xlsx reader, writer and dry-run importer for AdonisJS 7',
  base: '/oss-adonisjs-simple-spreadsheet/',
  cleanUrls: true,
  transformPageData(pageData) {
    if (pageData.relativePath.startsWith('reference/api/')) {
      pageData.frontmatter.editLink = false
    }
  },
  themeConfig: {
    search: { provider: 'local' },
    socialLinks: [{ icon: 'github', link: repository }],
    nav: [
      { text: 'Guide', link: '/guide/getting-started' },
      { text: 'Importer', link: '/guide/importer' },
      { text: 'API', link: '/reference/api/' },
    ],
    sidebar: [
      {
        text: 'Guide',
        items: [
          { text: 'Getting started', link: '/guide/getting-started' },
          { text: 'Declarative importer', link: '/guide/importer' },
          { text: 'Excel workbooks (.xlsx)', link: '/guide/xlsx' },
        ],
      },
      {
        text: 'Reference',
        items: [{ text: 'API reference', link: '/reference/api/' }],
      },
    ],
  },
})
