#!/usr/bin/env node

import { spawnSync } from 'node:child_process'
import fs from 'node:fs'
import path from 'node:path'

function fail(message) {
  console.error(message)
  process.exit(1)
}

function runUnzip(filePath, entryPath) {
  const result = spawnSync('unzip', ['-p', filePath, entryPath], {
    encoding: 'utf8',
    maxBuffer: 20 * 1024 * 1024,
  })

  if (result.error) {
    if (result.error.code === 'ENOENT') {
      fail('系统缺少 unzip 命令，无法读取 XLSX 内容')
    }
    fail(result.error.message)
  }

  if (result.status !== 0) {
    return ''
  }

  return String(result.stdout || '')
}

function decodeXmlEntities(text) {
  return String(text || '')
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&amp;/g, '&')
}

function stripXml(text) {
  return decodeXmlEntities(text)
    .replace(/<[^>]+>/g, '')
    .replace(/\r/g, '')
    .replace(/\s+/g, ' ')
    .trim()
}

function parseAttributes(tag) {
  const attributes = {}
  const pattern = /([A-Za-z_:][\w:.-]*)="([^"]*)"/g
  let match = null

  while ((match = pattern.exec(tag)) !== null) {
    attributes[match[1]] = decodeXmlEntities(match[2])
  }

  return attributes
}

function parseSharedStrings(xml) {
  if (!xml) return []

  const matches = xml.match(/<si\b[\s\S]*?<\/si>/g) || []
  return matches.map((entry) => {
    const textRuns = Array.from(entry.matchAll(/<t\b[^>]*>([\s\S]*?)<\/t>/g))
    return textRuns.map((item) => decodeXmlEntities(item[1])).join('')
  })
}

function parseWorkbookSheets(xml) {
  const matches = Array.from(String(xml || '').matchAll(/<sheet\b([^>]*)\/>/g))
  return matches.map((match) => {
    const attributes = parseAttributes(match[1])
    return {
      name: attributes.name || 'Sheet',
      relationId: attributes['r:id'] || '',
    }
  })
}

function parseWorkbookRelations(xml) {
  const relations = new Map()
  const matches = Array.from(String(xml || '').matchAll(/<Relationship\b([^>]*)\/>/g))

  matches.forEach((match) => {
    const attributes = parseAttributes(match[1])
    const id = attributes.Id
    const target = attributes.Target
    if (id && target) {
      relations.set(id, target.replace(/^\/+/, ''))
    }
  })

  return relations
}

function parseCellValue(cellXml, sharedStrings) {
  const cellTag = cellXml.match(/^<c\b([^>]*)>/)?.[1] || ''
  const attributes = parseAttributes(cellTag)
  const type = attributes.t || 'n'
  const formula = cellXml.match(/<f\b[^>]*>([\s\S]*?)<\/f>/)?.[1]
  const rawValue = cellXml.match(/<v\b[^>]*>([\s\S]*?)<\/v>/)?.[1]
  const inlineValue = cellXml.match(/<is\b[\s\S]*?>([\s\S]*?)<\/is>/)?.[1]

  if (type === 's') {
    const index = Number.parseInt(rawValue || '', 10)
    return {
      type: 'sharedString',
      value: Number.isNaN(index) ? '' : (sharedStrings[index] || ''),
      formula: formula || null,
    }
  }

  if (type === 'inlineStr') {
    return {
      type: 'inlineString',
      value: stripXml(inlineValue || ''),
      formula: formula || null,
    }
  }

  if (type === 'b') {
    return {
      type: 'boolean',
      value: rawValue === '1',
      formula: formula || null,
    }
  }

  if (type === 'str') {
    return {
      type: 'string',
      value: decodeXmlEntities(rawValue || ''),
      formula: formula || null,
    }
  }

  const numberValue = rawValue !== undefined && rawValue !== '' ? Number(rawValue) : null
  return {
    type: formula ? 'formula' : 'number',
    value: Number.isNaN(numberValue) ? (rawValue || '') : numberValue,
    formula: formula || null,
  }
}

function parseWorksheet(xml, sharedStrings) {
  const rows = []
  const rowMatches = Array.from(String(xml || '').matchAll(/<row\b([^>]*)>([\s\S]*?)<\/row>/g))

  rowMatches.forEach((rowMatch) => {
    const rowAttributes = parseAttributes(rowMatch[1])
    const rowNumber = Number.parseInt(rowAttributes.r || '', 10) || null
    const cells = []
    const cellMatches = Array.from(rowMatch[2].matchAll(/<c\b[\s\S]*?<\/c>|<c\b[^>]*\/>/g))

    cellMatches.forEach((cellMatch) => {
      const cellXml = cellMatch[0]
      const cellTag = cellXml.match(/^<c\b([^>]*)/)?.[1] || ''
      const cellAttributes = parseAttributes(cellTag)
      const reference = cellAttributes.r || ''
      const parsed = parseCellValue(cellXml, sharedStrings)

      cells.push({
        ref: reference,
        ...parsed,
      })
    })

    rows.push({
      row: rowNumber,
      cells,
    })
  })

  return rows
}

function buildWorkbookSummary(inputPath) {
  const workbookXml = runUnzip(inputPath, 'xl/workbook.xml')
  const workbookRelsXml = runUnzip(inputPath, 'xl/_rels/workbook.xml.rels')
  const sharedStringsXml = runUnzip(inputPath, 'xl/sharedStrings.xml')

  if (!workbookXml || !workbookRelsXml) {
    fail(`无法从 XLSX 中提取工作簿信息: ${inputPath}`)
  }

  const sharedStrings = parseSharedStrings(sharedStringsXml)
  const sheets = parseWorkbookSheets(workbookXml)
  const relations = parseWorkbookRelations(workbookRelsXml)

  return {
    file: inputPath,
    sheets: sheets.map((sheet) => {
      const relationTarget = relations.get(sheet.relationId) || ''
      const worksheetPath = relationTarget.startsWith('xl/')
        ? relationTarget
        : `xl/${relationTarget.replace(/^\/+/, '')}`
      const worksheetXml = relationTarget ? runUnzip(inputPath, worksheetPath) : ''

      return {
        name: sheet.name,
        path: worksheetPath,
        rows: parseWorksheet(worksheetXml, sharedStrings),
      }
    }),
  }
}

function main() {
  const inputPath = process.argv[2]
  const outputPath = process.argv[3]

  if (!inputPath) {
    fail('Usage: node scripts/extract-workbook.mjs <input.xlsx> [output.json]')
  }

  const resolvedInputPath = path.resolve(inputPath)
  if (!fs.existsSync(resolvedInputPath)) {
    fail(`文件不存在: ${resolvedInputPath}`)
  }

  const extension = path.extname(resolvedInputPath).toLowerCase()
  if (extension !== '.xlsx' && extension !== '.xlsm') {
    fail(`只支持 .xlsx/.xlsm 文件: ${resolvedInputPath}`)
  }

  const summary = buildWorkbookSummary(resolvedInputPath)
  const json = JSON.stringify(summary, null, 2)

  if (outputPath) {
    const resolvedOutputPath = path.resolve(outputPath)
    fs.mkdirSync(path.dirname(resolvedOutputPath), { recursive: true })
    fs.writeFileSync(resolvedOutputPath, `${json}\n`, 'utf8')
    console.log(`已写入: ${resolvedOutputPath}`)
    return
  }

  process.stdout.write(`${json}\n`)
}

main()
