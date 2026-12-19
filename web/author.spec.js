import { test, expect } from '@playwright/test'
import { readFileSync } from 'node:fs'
import { unzipSync, strFromU8 } from 'fflate'

const catalog = JSON.parse(readFileSync('../conferences.json', 'utf8'))
test('all venues convert downloaded ZIPs locally', async ({ page }, testInfo) => {
  test.setTimeout(120000)
  const unexpected = []
  page.on('request', request => {
    if (request.method() !== 'GET' || !request.url().startsWith(testInfo.project.use.baseURL)) {
      unexpected.push(request.url())
    }
  })
  await page.goto('./')
  await page.screenshot({ path: testInfo.outputPath('desktop.png'), fullPage: true })
  await expect(page.locator('#conference option')).toHaveCount(Object.keys(catalog).length)
  for (const [key, venue] of Object.entries(catalog)) {
    await page.selectOption('#conference', key)
    await expect(page.locator('#download')).toBeHidden()
    const zip = page.waitForEvent('download')
    await page.click('#template')
    const archive = await zip
    expect(archive.suggestedFilename()).toBe(key + '-latex.zip')
    await page.setInputFiles('#file', await archive.path())
    await expect(page.locator('#source')).toHaveValue('main.tex')
    await page.click('#convert')
    await expect(page.locator('#status')).toContainText(/ready|failed|could not load/, {timeout: 30000})
    await expect(page.locator('#status')).toContainText('ready')
    const doc = page.waitForEvent('download')
    await page.click('#download')
    const output = await doc
    await output.saveAs(testInfo.outputPath(key + '.docx'))
    const parts = unzipSync(readFileSync(await output.path()))
    expect(strFromU8(parts['word/document.xml'])).toContain('w:txbxContent')
    expect(strFromU8(parts['word/header2.xml']).replace(/<[^>]*>/g, '')).toContain(venue.name)
  }
  expect(unexpected).toEqual([])
})

test('mobile layout and invalid ZIP feedback', async ({ page }, testInfo) => {
  await page.setViewportSize({ width: 375, height: 812 })
  await page.goto('./')
  await expect(page.locator('#name')).toContainText('ESCAPE')
  await page.screenshot({ path: testInfo.outputPath('mobile.png'), fullPage: true })
  expect(await page.locator('body').evaluate(body => body.scrollWidth)).toBeLessThanOrEqual(375)
  await page.setInputFiles('#file', { name: 'broken.zip', mimeType: 'application/zip', buffer: Buffer.from('abc') })
  await expect(page.locator('#status')).toContainText('valid ZIP')
  await expect(page.locator('#convert')).toBeDisabled()
})
