import { useEffect, useMemo, useRef, useState } from 'react'
import * as XLSX from 'xlsx'
import {
  AlertTriangle,
  ArrowLeft,
  BookOpen,
  CheckCircle2,
  Database,
  Download,
  FileSpreadsheet,
  FolderKanban,
  Library,
  Plus,
  RefreshCw,
  Settings2,
  Trash2,
  Upload,
} from 'lucide-react'

type StandardStatus = '已校对' | '待校对'
type IssueType = '正常' | '特征待补' | '单位不一致' | '名称不一致' | '未匹配'
type ViewKey = '项目管理' | '标准库' | '报表中心' | '成本测算' | '设置'
type ProjectImportMode = 'new' | 'current'
type ProjectDetailTab = '清单对比' | '经营判断'
type IssueScopeKind = 'all' | 'unit' | 'major' | 'work' | 'division'

type IssueScopeOption = {
  key: string
  label: string
  kind: IssueScopeKind
  parentLabel?: string
  level?: number
  totalCount: number
  issueCount: number
}

type StandardItem = {
  code: string
  name: string
  collectionId?: number
  specialty: string
  chapter: string
  unit: string
  features: string
  rule: string
  work: string
  source: string
  status: StandardStatus
}

type ProjectItem = {
  code: string
  name: string
  feature: string
  unit: string
  quantity: number
  specialty: string
  controlUnitPrice?: number
  bidUnitPrice?: number
  estimatedQuantity?: number
  note?: string
}

type ProjectRecord = {
  id: string
  name: string
  area: string
  updatedAt: string
  items: ProjectItem[]
}

type MatchResult = ProjectItem & {
  matchedCode: string
  standard?: StandardItem
  issue: IssueType
  reason: string
}

type StandardCollection = {
  key: string
  name: string
  source: string
  count: number
  chapterCount: number
}

type CollectionPayload = {
  type: string
  region: string
  specialty: string
  standardNo: string
  year: string
  name: string
  source: string
}

type DatabaseCollection = {
  id: number
  type: string
  region: string
  specialty: string
  standard_no: string
  year: string
  name: string
  source: string
  status: string
  imported_at: string
  updated_at: string
  item_count: number
}

type DatabaseStandardItem = {
  code: string
  name: string
  chapter: string
  unit: string
  features: string
  rule: string
  work: string
  status: string
}

const apiBaseUrl = 'http://127.0.0.1:8787'

const sampleProjectItems: ProjectItem[] = [
  {
    code: '040101001001',
    name: '挖一般土方',
    feature: '一、二类土；铺装结构层深度；运距自行考虑',
    unit: 'm3',
    quantity: 6192.04,
    specialty: '园林绿化工程',
  },
  {
    code: '050101006001',
    name: '绿地起坡造型',
    feature: '现场土方；详见图纸',
    unit: 'm3',
    quantity: 39885.56,
    specialty: '园林绿化工程',
  },
]

const sampleProjects: ProjectRecord[] = [
  {
    id: 'project-nanyuan',
    name: '南苑生态修复工程',
    area: '陕西',
    updatedAt: '2026-06-26',
    items: sampleProjectItems,
  },
  {
    id: 'project-road',
    name: '道路提升样例项目',
    area: '陕西',
    updatedAt: '未导入',
    items: [],
  },
  {
    id: 'project-park',
    name: '公园绿化样例项目',
    area: '陕西',
    updatedAt: '未导入',
    items: [],
  },
]

const navItems = [
  { label: '项目管理', icon: FolderKanban },
  { label: '标准库', icon: Library },
  { label: '设置', icon: Settings2 },
]

const standardHeaders = ['标准编码', '项目名称', '专业', '章节', '计量单位', '项目特征', '工程量计算规则', '工作内容', '来源标准', '校对状态']
const standardExportHeaders = ['资料类型', '地区', '标准号', '年份', '资料集名称', ...standardHeaders]
const projectHeaders = ['项目编码', '项目名称', '项目特征描述', '计量单位', '工程数量', '专业']
const businessPageSize = 80

const storageKeys = {
  standards: 'cost-checker:standards',
  projectItems: 'cost-checker:project-items',
  projects: 'cost-checker:projects',
  activeProjectId: 'cost-checker:active-project-id',
}

function normalizeCode(code: string) {
  const normalized = normalizeProjectCode(code)
  if (/[A-Z]/.test(normalized)) return normalized
  return normalized.slice(0, 9)
}

function normalizeProjectCode(code: string) {
  return code.replace(/[^0-9a-z]/gi, '').toUpperCase()
}

function normalizeUnit(unit: string) {
  return unit.replace(/\s/g, '').replace(/²/g, '2').replace(/³/g, '3').toLowerCase()
}

function getUnitOptions(unit: string) {
  const normalizedText = unit.replace(/[；;、/／]/g, '\n')
  const options = normalizedText
    .split(/\n+/)
    .map((item) => item.replace(/^\s*\d+[.、．]\s*/, ''))
    .map(normalizeUnit)
    .filter(Boolean)

  return options.length ? options : [normalizeUnit(unit)].filter(Boolean)
}

function unitsMatch(projectUnit: string, standardUnit: string) {
  const projectOptions = getUnitOptions(projectUnit)
  const standardOptions = getUnitOptions(standardUnit)
  return projectOptions.some((projectOption) => standardOptions.includes(projectOption))
}

function normalizeName(name: string) {
  return name.replace(/\s/g, '')
}

function cleanImportedText(value: string) {
  return value.replace(/\u007f/g, '').replace(/\s+/g, ' ').trim()
}

function getProjectScopeFromText(text: string) {
  const raw = cleanImportedText(text)
  const [baseScope, division = ''] = raw.split(/\s+\/\s+/, 2)
  const bracket = baseScope.match(/【(.+?)(?:】|$)/)?.[1] || baseScope
  const normalized = bracket.replace(/#商业/g, '商业').replace(/S2商业/g, 'S2#商业')
  const knownUnits = ['非人防车库', '人防车库', '人防地库', '室外管网', '土方开挖及回填工程', '基坑支护工程', '暂列金', '专业工程暂估价', '总包服务费']
  let unitProject = ''
  let work = normalized

  for (const unit of knownUnits) {
    if (normalized.startsWith(unit)) {
      unitProject = unit
      work = normalized.slice(unit.length).replace(/^-/, '') || unit
      break
    }
  }

  if (!unitProject) {
    const match = normalized.match(/^([^-]+)-(.*)$/)
    if (match && isExplicitUnitProject(match[1])) {
      unitProject = match[1]
      work = match[2]
    }
  }

  return {
    unitProject,
    work: work || '未分分项',
    division,
    major: inferProjectMajor(work),
  }
}

function isExplicitUnitProject(value: string) {
  return /#楼|车库|地库|商业|室外管网|楼栋|地下室|人防|公共卫生间\d*|公厕\d*/.test(value)
}

function inferProjectMajor(text: string) {
  if (/采暖|通风|空调|人防通风/.test(text)) return '暖通'
  if (/给排水|消火栓|自喷|消防|喷淋|水泵/.test(text)) return '给排水/消防'
  if (/电气|照明|火灾报警|智能化|安防/.test(text)) return '电气/智能化'
  if (/土建|桩基|支护|土方|车库|±0\.00|外墙|门头|装修/.test(text)) return '土建/装饰'
  return '其他'
}

function getIssueScopeKey(kind: IssueScopeKind, label: string, parentLabel = '') {
  if (kind === 'all') return 'all'
  return [kind, parentLabel, label].join(':')
}

function getProjectScopeStorageValue(projectSheetName: string, division: string) {
  return [projectSheetName, division].filter(Boolean).join(' / ')
}

function getProjectSectionTitle(cells: string[], codeIndex: number, nameIndex: number) {
  const code = normalizeImportedCode(cells[codeIndex] ?? '')
  if (isProjectItemCode(code)) return ''

  const title = cleanImportedText(cells[nameIndex] || cells.find(Boolean) || '')
  if (!title || title.length > 32) return ''
  if (title.includes('\n') || title.includes('\r')) return ''
  if (/分部分项工程项目清单计价表|工程名称|项目编码|综合单价|合\s*价|本页小计|合\s*计/.test(title)) return ''
  if (/^\d+$/.test(title)) return ''

  return title
}

function getIssueScopeLabel(option: IssueScopeOption) {
  if (option.kind === 'unit') return '单位工程'
  if (option.kind === 'major') return '专业'
  if (option.kind === 'work') return option.parentLabel ? '专业' : '单项'
  if (option.kind === 'division') return '分部分项'
  return '范围'
}

function getNameTokens(name: string) {
  const normalized = normalizeName(name)
    .replace(/[（(].*?[）)]/g, '')
    .replace(/[、，,；;。.\-_/／]/g, ' ')
  return normalized
    .split(/\s+/)
    .flatMap((part) => part.match(/[\u4e00-\u9fa5]{2,}|[a-zA-Z0-9]+/g) ?? [])
    .filter((part) => part.length >= 2)
}

function getNameChars(name: string) {
  return Array.from(new Set(normalizeName(name).match(/[\u4e00-\u9fa5]/g) ?? []))
}

function namesMatch(projectName: string, standardName: string) {
  if (normalizeName(projectName) === normalizeName(standardName)) return true

  const projectText = normalizeName(projectName)
  const standardText = normalizeName(standardName)
  if (projectText.includes(standardText) || standardText.includes(projectText)) return true

  const standardTokens = getNameTokens(standardName)
  const matchedTokenCount = standardTokens.filter((token) => projectText.includes(token)).length
  if (standardTokens.length > 0 && matchedTokenCount > 0 && matchedTokenCount / standardTokens.length >= 0.5) return true

  const standardChars = getNameChars(standardName)
  if (standardChars.length < 4) return false
  const matchedCharCount = standardChars.filter((char) => projectText.includes(char)).length
  return matchedCharCount / standardChars.length >= 0.65
}

function parseNumber(value: string) {
  return Number(value.replace(/,/g, '')) || 0
}

function parseOptionalNumber(value: string) {
  const cleaned = value.replace(/,/g, '').trim()
  return cleaned ? Number(cleaned) || 0 : undefined
}

function toSafeFilename(name: string) {
  return name.replace(/[\\/:*?"<>|]/g, '_').replace(/\s+/g, '').slice(0, 80) || '资料集'
}

function getProjectNameFromFile(file: File) {
  return file.name.replace(/\.(xlsx|xls|csv|pdf)$/i, '').trim() || `新项目 ${Date.now()}`
}

function splitProjectNameAndFeature(name: string, feature: string) {
  if (feature.trim()) return { name: name.trim(), feature: feature.trim() }

  const markerIndex = name.search(/\[项目特征\]|\[工作内容\]|【项目特征】|【工作内容】/)
  if (markerIndex === -1) return { name: name.trim(), feature: '' }

  return {
    name: name.slice(0, markerIndex).trim() || name.trim(),
    feature: name.slice(markerIndex).trim(),
  }
}

function getStandardCollectionKey(item: StandardItem) {
  return `${item.specialty || '未分专业'}|${item.source || '未注明来源'}`
}

function getStandardCollectionName(key: string) {
  return key.split('|')[0] || '未分专业'
}

function getStandardCollectionSource(key: string) {
  return key.split('|')[1] || '未注明来源'
}

function formatCollectionMeta(collection: DatabaseCollection) {
  return [collection.region, collection.specialty, collection.standard_no].filter((item) => item && item !== '未注明').join(' / ')
}

function inferSpecialtyFromCode(code: string) {
  if (code.startsWith('01')) return '房屋建筑与装饰工程'
  if (code.startsWith('03')) return '通用安装工程'
  if (code.startsWith('04')) return '市政工程'
  if (code.startsWith('05')) return '园林绿化工程'
  return ''
}

function inferSpecialtyFromText(text: string) {
  const compact = text.replace(/\s/g, '')
  if (compact.includes('园林绿化')) return '园林绿化工程'
  if (compact.includes('市政')) return '市政工程'
  if (compact.includes('房屋建筑') || compact.includes('建筑与装饰') || compact.includes('房建')) return '房屋建筑与装饰工程'
  if (compact.includes('通用安装') || compact.includes('安装计量') || compact.includes('安装工程')) return '通用安装工程'
  return ''
}

function inferStandardNoFromText(text: string) {
  return (
    text
      .match(/(?:DB\s*\d+\s*\/\s*T|GB\s*\/\s*T|GB)\s*[\d\s]+[—-]\s*20\d{2}/i)?.[0]
      ?.replace(/\s+/g, '') || ''
  )
}

function inferRegionFromText(text: string) {
  if (text.includes('陕西') || /DB\s*61/i.test(text)) return '陕西'
  if (/\bGB\b|GB\s*\/\s*T/i.test(text)) return '全国'
  return '未注明'
}

function getCollectionName(region: string, specialty: string) {
  const namePrefix = region === '未注明' ? '' : region
  return `${namePrefix}${specialty}计量标准`
}

function inferCollectionSpecialty(items: StandardItem[]) {
  const counts = new Map<string, number>()
  for (const item of items) {
    const specialty = item.specialty || inferSpecialtyFromCode(item.code)
    if (!specialty) continue
    counts.set(specialty, (counts.get(specialty) ?? 0) + 1)
  }

  return Array.from(counts.entries()).sort((a, b) => b[1] - a[1])[0]?.[0] || '未分专业'
}

function inferCollectionPayload(items: StandardItem[]): CollectionPayload {
  const firstItem = items[0]
  const source = firstItem?.source || '未注明来源'
  const standardNo = source.match(/(?:DB|GB|GB\/T|DB\d+\/T)\s*[\d:/T -]+/i)?.[0]?.replace(/\s+/g, ' ') || source
  const year = source.match(/20\d{2}/)?.[0] || '未注明'
  const region = source.includes('DB61') || source.includes('陕西') ? '陕西' : source.includes('GB') ? '全国' : '未注明'
  const specialty = inferCollectionSpecialty(items)

  return {
    type: '计量标准',
    region,
    specialty,
    standardNo,
    year,
    name: getCollectionName(region, specialty),
    source,
  }
}

function inferCollectionPayloadFromRows(rows: Record<string, string>[], items: StandardItem[]): CollectionPayload {
  const fallback = inferCollectionPayload(items)
  const firstRow = rows[0] ?? {}
  return {
    type: getValue(firstRow, ['资料类型', '类型']) || fallback.type,
    region: getValue(firstRow, ['地区', '区域']) || fallback.region,
    specialty: getValue(firstRow, ['专业', '专业工程', 'specialty']) || fallback.specialty,
    standardNo: getValue(firstRow, ['标准号', '标准编号', 'standardNo']) || fallback.standardNo,
    year: getValue(firstRow, ['年份', '版本年份', 'year']) || fallback.year,
    name: getValue(firstRow, ['资料集名称', '资料名称', 'name']) || fallback.name,
    source: getValue(firstRow, ['来源标准', '来源', 'source']) || fallback.source,
  }
}

async function upsertCollectionToDatabase(items: StandardItem[], collection = inferCollectionPayload(items)) {
  const response = await fetch(`${apiBaseUrl}/api/collections/upsert`, {
    method: 'POST',
    headers: { 'content-type': 'application/json' },
    body: JSON.stringify({
      collection,
      items,
    }),
  })

  if (!response.ok) throw new Error('DATABASE_WRITE_FAILED')
  return response.json() as Promise<{ itemCount: number }>
}

async function fetchDatabaseCollections() {
  const response = await fetch(`${apiBaseUrl}/api/collections`)
  if (!response.ok) throw new Error('DATABASE_READ_FAILED')
  const payload = (await response.json()) as { collections: DatabaseCollection[] }
  return payload.collections
}

function mapDatabaseItems(collection: DatabaseCollection, items: DatabaseStandardItem[]): StandardItem[] {
  return items.map((item) => ({
    code: item.code,
    name: item.name,
    collectionId: collection.id,
    specialty: collection.specialty,
    chapter: item.chapter,
    unit: item.unit,
    features: item.features,
    rule: item.rule,
    work: item.work,
    source: collection.source || collection.standard_no,
    status: item.status === '已校对' ? '已校对' : '待校对',
  }))
}

async function fetchDatabaseCollectionItems(collection: DatabaseCollection) {
  const response = await fetch(`${apiBaseUrl}/api/collections/${collection.id}/items`)
  if (!response.ok) throw new Error('DATABASE_READ_FAILED')
  const payload = (await response.json()) as { items: DatabaseStandardItem[] }
  return mapDatabaseItems(collection, payload.items)
}

async function fetchAllDatabaseCollectionItems(collections: DatabaseCollection[]) {
  const collectionItems = await Promise.all(collections.map((collection) => fetchDatabaseCollectionItems(collection)))
  return collectionItems.flat()
}

async function fetchDatabaseProjects() {
  const response = await fetch(`${apiBaseUrl}/api/projects`)
  if (!response.ok) throw new Error('DATABASE_READ_FAILED')
  const payload = (await response.json()) as { projects: ProjectRecord[] }
  return payload.projects
}

async function upsertProjectToDatabase(project: ProjectRecord) {
  const response = await fetch(`${apiBaseUrl}/api/projects/upsert`, {
    method: 'POST',
    headers: { 'content-type': 'application/json' },
    body: JSON.stringify({ project }),
  })

  if (!response.ok) throw new Error('DATABASE_WRITE_FAILED')
  const payload = (await response.json()) as { project: ProjectRecord }
  return payload.project
}

async function patchProjectItemInDatabase(projectId: string, code: string, patch: Partial<ProjectItem>) {
  if (!/^\d+$/.test(projectId)) return

  const response = await fetch(`${apiBaseUrl}/api/projects/${projectId}/items/${encodeURIComponent(code)}`, {
    method: 'POST',
    headers: { 'content-type': 'application/json' },
    body: JSON.stringify({ patch }),
  })

  if (!response.ok) throw new Error('DATABASE_WRITE_FAILED')
}

async function deleteProjectFromDatabase(projectId: string) {
  if (!/^\d+$/.test(projectId)) return

  const response = await fetch(`${apiBaseUrl}/api/projects/${projectId}`, {
    method: 'DELETE',
  })

  if (!response.ok) throw new Error('DATABASE_DELETE_FAILED')
}

function getValue(row: Record<string, string>, names: string[]) {
  for (const name of names) {
    const value = row[name]
    if (value !== undefined) return value.trim()
  }
  return ''
}

function loadStoredItems<T>(key: string, fallback: T) {
  try {
    const raw = window.localStorage.getItem(key)
    return raw ? (JSON.parse(raw) as T) : fallback
  } catch {
    return fallback
  }
}

function saveStoredItems<T>(key: string, value: T) {
  window.localStorage.setItem(key, JSON.stringify(value))
}

function loadProjects() {
  const storedProjects = loadStoredItems<ProjectRecord[] | null>(storageKeys.projects, null)
  if (storedProjects?.length) return storedProjects

  const oldItems = loadStoredItems<ProjectItem[] | null>(storageKeys.projectItems, null)
  if (oldItems?.length) {
    return [
      {
        ...sampleProjects[0],
        items: oldItems,
      },
      ...sampleProjects.slice(1),
    ]
  }

  return []
}

function toCsv(rows: string[][]) {
  return rows
    .map((row) =>
      row
        .map((cell) => {
          const value = String(cell ?? '')
          return /[",\n\r]/.test(value) ? `"${value.replace(/"/g, '""')}"` : value
        })
        .join(','),
    )
    .join('\n')
}

function downloadCsv(filename: string, rows: string[][]) {
  const blob = new Blob([`\uFEFF${toCsv(rows)}`], { type: 'text/csv;charset=utf-8' })
  const url = URL.createObjectURL(blob)
  const link = document.createElement('a')
  link.href = url
  link.download = filename
  link.click()
  URL.revokeObjectURL(url)
}

function parseCsv(text: string) {
  const rows: string[][] = []
  let row: string[] = []
  let cell = ''
  let quoted = false
  const content = text.replace(/^\uFEFF/, '')

  for (let index = 0; index < content.length; index += 1) {
    const char = content[index]
    const nextChar = content[index + 1]

    if (char === '"' && quoted && nextChar === '"') {
      cell += '"'
      index += 1
      continue
    }

    if (char === '"') {
      quoted = !quoted
      continue
    }

    if (char === ',' && !quoted) {
      row.push(cell.trim())
      cell = ''
      continue
    }

    if ((char === '\n' || char === '\r') && !quoted) {
      if (char === '\r' && nextChar === '\n') index += 1
      row.push(cell.trim())
      if (row.some(Boolean)) rows.push(row)
      row = []
      cell = ''
      continue
    }

    cell += char
  }

  row.push(cell.trim())
  if (row.some(Boolean)) rows.push(row)
  if (rows.length < 2) return []

  const headers = rows[0].map((header) => header.trim())
  return rows.slice(1).map((cells) => Object.fromEntries(headers.map((header, index) => [header, cells[index] ?? ''])))
}

function readFile(file: File) {
  return new Promise<string>((resolve, reject) => {
    const reader = new FileReader()
    reader.onload = () => resolve(String(reader.result ?? ''))
    reader.onerror = () => reject(reader.error)
    reader.readAsText(file, 'utf-8')
  })
}

function readArrayBuffer(file: File) {
  return new Promise<ArrayBuffer>((resolve, reject) => {
    const reader = new FileReader()
    reader.onload = () => resolve(reader.result as ArrayBuffer)
    reader.onerror = () => reject(reader.error)
    reader.readAsArrayBuffer(file)
  })
}

function cellText(value: unknown) {
  return String(value ?? '').trim()
}

function findColumnIndex(cells: string[], label: string) {
  return cells.findIndex((cell) => cell.includes(label))
}

function findColumnIndexAny(cells: string[], labels: string[]) {
  return cells.findIndex((cell) => labels.some((label) => cell.includes(label)))
}

function normalizeImportedCode(value: string) {
  const code = normalizeProjectCode(value)
  if (/^\d+$/.test(code) && code.length === 11) return code.padStart(12, '0')
  if (/^\d+$/.test(code) && code.length === 8) return code.padStart(9, '0')
  return code
}

function isProjectItemCode(code: string) {
  return /^(?:\d{9,12}|\d{2}B\d{3,})$/.test(code)
}

function getProjectSheetName(sheetName: string, rows: unknown[][]) {
  for (const row of rows.slice(0, 12)) {
    for (const value of row) {
      const text = cellText(value)
      const match = text.match(/工程名称[:：]\s*(.+)$/)
      if (match?.[1]) return cleanImportedText(match[1].replace(/\s*(?:专业\/标段|专业|标段|第\s*\d+\s*页).*$/, ''))
    }
  }

  return cleanImportedText(sheetName.match(/【(.+?)(?:】|$)/)?.[1] || sheetName)
}

function inferWorkbookCollectionPayload(workbook: XLSX.WorkBook, fileName: string): CollectionPayload {
  const workbookText = [
    fileName,
    ...workbook.SheetNames.flatMap((sheetName) => {
      const sheet = workbook.Sheets[sheetName]
      const rows = XLSX.utils.sheet_to_json<unknown[]>(sheet, { header: 1, defval: '' }).slice(0, 12)
      return rows.map((row) => row.map(cellText).filter(Boolean).join(' '))
    }),
  ].join(' ')
  const specialty = inferSpecialtyFromText(workbookText) || '未分专业'
  const standardNo = inferStandardNoFromText(workbookText) || fileName.replace(/\.(xlsx|xls|csv)$/i, '')
  const year = standardNo.match(/20\d{2}/)?.[0] || workbookText.match(/20\d{2}/)?.[0] || '未注明'
  const region = inferRegionFromText(workbookText)

  return {
    type: '计量标准',
    region,
    specialty,
    standardNo,
    year,
    name: getCollectionName(region, specialty),
    source: standardNo,
  }
}

function extractTablesFromWorkbook(workbook: XLSX.WorkBook, fileName = '') {
  const records: Record<string, string>[] = []
  const collection = inferWorkbookCollectionPayload(workbook, fileName)

  for (const sheetName of workbook.SheetNames) {
    const sheet = workbook.Sheets[sheetName]
    const rows = XLSX.utils.sheet_to_json<unknown[]>(sheet, { header: 1, defval: '' })
    let currentChapter = ''
    let lastUnit = ''
    let lastRule = ''
    let lastWork = ''

    for (let rowIndex = 0; rowIndex < rows.length; rowIndex += 1) {
      const cells = rows[rowIndex].map(cellText)
      const line = cells.filter(Boolean).join(' ')
      const chapterMatch = line.match(/([A-D]\.\d+)\s+(.+)/)
      if (chapterMatch && !line.includes('表')) currentChapter = `${chapterMatch[1]} ${chapterMatch[2]}`.replace(/\s+/g, ' ')

      const codeIndex = findColumnIndex(cells, '项目编码')
      const nameIndex = findColumnIndex(cells, '项目名称')
      if (codeIndex === -1 || nameIndex === -1) continue

      const featureIndex = findColumnIndex(cells, '项目特征')
      const unitIndex = findColumnIndex(cells, '计量单位')
      const ruleIndex = findColumnIndex(cells, '工程量计算规则')
      const workIndex = findColumnIndex(cells, '工作内容')
      const specialtyIndex = findColumnIndexAny(cells, ['专业工程', '专业', '工程类别'])

      for (let itemRowIndex = rowIndex + 1; itemRowIndex < rows.length; itemRowIndex += 1) {
        const itemCells = rows[itemRowIndex].map(cellText)
        const nextLine = itemCells.filter(Boolean).join(' ')
        if (itemCells.some((cell) => cell.includes('项目编码')) || nextLine.startsWith('注：') || /^附录\s*[A-D]/.test(nextLine)) break

        const code = normalizeProjectCode(itemCells[codeIndex] ?? '')
        if (!/^\d{9,}$/.test(code)) continue

        const unit = unitIndex >= 0 ? itemCells[unitIndex] || lastUnit : ''
        const rule = ruleIndex >= 0 ? itemCells[ruleIndex] || lastRule : ''
        const work = workIndex >= 0 ? itemCells[workIndex] || lastWork : ''
        if (unit) lastUnit = unit
        if (rule) lastRule = rule
        if (work) lastWork = work

        const rowSpecialty = specialtyIndex >= 0 ? itemCells[specialtyIndex] : ''

        records.push({
          项目编码: code,
          项目名称: itemCells[nameIndex] ?? '',
          项目特征: featureIndex >= 0 ? itemCells[featureIndex] ?? '' : '',
          计量单位: unit,
          工程量计算规则: rule,
          工作内容: work,
          章节: currentChapter,
          专业: rowSpecialty || collection.specialty,
          地区: collection.region,
          标准号: collection.standardNo,
          年份: collection.year,
          资料集名称: collection.name,
          来源标准: collection.source || sheetName,
        })
      }
    }
  }

  return records
}

function extractProjectRowsFromWorkbook(workbook: XLSX.WorkBook) {
  const records: Record<string, string>[] = []

  for (const sheetName of workbook.SheetNames) {
    const sheet = workbook.Sheets[sheetName]
    const rows = XLSX.utils.sheet_to_json<unknown[]>(sheet, { header: 1, defval: '' })
    const sheetText = rows
      .slice(0, 12)
      .map((row) => row.map(cellText).join(' '))
      .join(' ')
    const unitPriceField = sheetText.includes('控制价') ? '控制价综合单价' : '投标综合单价'
    const projectSheetName = getProjectSheetName(sheetName, rows)
    let currentDivision = ''

    for (let rowIndex = 0; rowIndex < rows.length; rowIndex += 1) {
      const cells = rows[rowIndex].map(cellText)
      const codeIndex = findColumnIndexAny(cells, ['项目编码', '清单编码'])
      const nameIndex = findColumnIndex(cells, '项目名称')
      if (codeIndex === -1 || nameIndex === -1) continue

      const featureIndex = findColumnIndexAny(cells, ['项目特征描述', '项目特征'])
      const unitIndex = findColumnIndexAny(cells, ['计量单位', '单位'])
      const quantityIndex = findColumnIndexAny(cells, ['工程数量', '工程量', '数量'])
      const nextHeaderCells = rows[rowIndex + 1]?.map(cellText) ?? []
      let unitPriceIndex = findColumnIndexAny(cells, ['投标综合单价', '控制价综合单价', '招标控制价单价', '综合单价', '单价'])
      let totalIndex = findColumnIndexAny(cells, ['合价', '合计'])
      let firstItemRowIndex = rowIndex + 1
      if (unitPriceIndex === -1 && nextHeaderCells.some((cell) => cell.includes('综合单价') || cell.includes('合价'))) {
        unitPriceIndex = findColumnIndexAny(nextHeaderCells, ['投标综合单价', '控制价综合单价', '招标控制价单价', '综合单价', '单价'])
        totalIndex = findColumnIndexAny(nextHeaderCells, ['合价', '合计'])
        firstItemRowIndex = rowIndex + 2
      }

      for (let itemRowIndex = firstItemRowIndex; itemRowIndex < rows.length; itemRowIndex += 1) {
        const itemCells = rows[itemRowIndex].map(cellText)
        const nextLine = itemCells.filter(Boolean).join(' ')
        if (itemCells.some((cell) => cell.includes('项目编码')) || nextLine.includes('本页小计') || nextLine.includes('合    计') || nextLine.includes('合计')) break

        const code = normalizeImportedCode(itemCells[codeIndex] ?? '')
        if (!isProjectItemCode(code)) {
          const sectionTitle = getProjectSectionTitle(itemCells, codeIndex, nameIndex)
          if (sectionTitle) currentDivision = sectionTitle
          continue
        }

        records.push({
          项目编码: code,
          项目名称: itemCells[nameIndex] ?? '',
          项目特征描述: featureIndex >= 0 ? itemCells[featureIndex] ?? '' : '',
          计量单位: unitIndex >= 0 ? itemCells[unitIndex] ?? '' : '',
          工程量: quantityIndex >= 0 ? itemCells[quantityIndex] ?? '' : '',
          [unitPriceField]: unitPriceIndex >= 0 ? itemCells[unitPriceIndex] ?? '' : '',
          合价: totalIndex >= 0 ? itemCells[totalIndex] ?? '' : '',
          专业: getProjectScopeStorageValue(projectSheetName, currentDivision),
        })
      }
    }
  }

  return records
}

async function readRows(file: File) {
  const name = file.name.toLowerCase()
  if (name.endsWith('.pdf')) throw new Error('PDF_IMPORT_PENDING')
  if (name.endsWith('.xlsx') || name.endsWith('.xls')) {
    const workbook = XLSX.read(await readArrayBuffer(file), { type: 'array' })
    return extractTablesFromWorkbook(workbook, file.name)
  }
  return parseCsv(await readFile(file))
}

async function readProjectRows(file: File) {
  const name = file.name.toLowerCase()
  if (name.endsWith('.pdf')) throw new Error('PDF_IMPORT_PENDING')
  if (name.endsWith('.xlsx') || name.endsWith('.xls')) {
    const workbook = XLSX.read(await readArrayBuffer(file), { type: 'array' })
    return extractProjectRowsFromWorkbook(workbook)
  }
  return parseCsv(await readFile(file))
}

function mapStandardRows(rows: Record<string, string>[]): StandardItem[] {
  return rows
    .map((row): StandardItem => {
      const code = normalizeCode(getValue(row, ['标准编码', '项目编码', '编码', 'code']))
      const specialty = getValue(row, ['专业', '专业工程', 'specialty'])
      const status = getValue(row, ['校对状态', '状态', 'status'])
      return {
        code,
        name: getValue(row, ['项目名称', '名称', 'name']),
        specialty: specialty || inferSpecialtyFromCode(code),
        chapter: getValue(row, ['章节', '章', 'chapter']),
        unit: getValue(row, ['计量单位', '单位', 'unit']),
        features: getValue(row, ['项目特征', '特征', 'features']),
        rule: getValue(row, ['工程量计算规则', '计算规则', 'rule']),
        work: getValue(row, ['工作内容', 'work']),
        source: getValue(row, ['来源标准', '来源', 'source']),
        status: status === '已校对' ? '已校对' : '待校对',
      }
    })
    .filter((item) => item.code && item.name)
}

function mapProjectRows(rows: Record<string, string>[]): ProjectItem[] {
  return rows
    .map((row): ProjectItem => {
      const parsed = splitProjectNameAndFeature(getValue(row, ['项目名称', '名称', 'name']), getValue(row, ['项目特征描述', '项目特征', '特征描述', '特征', 'feature']))

      return {
        code: normalizeImportedCode(getValue(row, ['项目编码', '清单编码', '编码', 'code'])),
        name: parsed.name,
        feature: parsed.feature,
        unit: getValue(row, ['计量单位', '单位', 'unit']),
        quantity: parseNumber(getValue(row, ['工程数量', '工程量', '数量', '招标工程量', 'quantity'])),
        specialty: getValue(row, ['专业', '单位工程', '专业工程', 'specialty']),
        controlUnitPrice: parseOptionalNumber(getValue(row, ['控制价综合单价', '招标控制价单价', '控制价单价'])),
        bidUnitPrice: parseOptionalNumber(getValue(row, ['投标综合单价', '投标单价', '综合单价'])),
        estimatedQuantity: parseOptionalNumber(getValue(row, ['现场预估工程量', '现场预估量', '预估工程量'])),
        note: getValue(row, ['备注', '说明', 'note']),
      }
    })
    .filter((item) => item.code && item.name)
}

function matchProjectItems(projectItems: ProjectItem[], standards: StandardItem[]): MatchResult[] {
  const standardByCode = new Map(standards.map((item) => [item.code, item]))

  return projectItems.map((item) => {
    const matchedCode = normalizeCode(item.code)
    const standard = standardByCode.get(matchedCode)

    if (!standard) return { ...item, matchedCode, issue: '未匹配', reason: '标准库中没有找到前 9 位编码。' }
    if (!unitsMatch(item.unit, standard.unit)) return { ...item, matchedCode, standard, issue: '单位不一致', reason: `标准单位为 ${standard.unit || '空'}。` }
    if (!namesMatch(item.name, standard.name)) return { ...item, matchedCode, standard, issue: '名称不一致', reason: `标准名称为“${standard.name}”。` }
    if (!item.feature.trim()) return { ...item, matchedCode, standard, issue: '特征待补', reason: '项目特征为空，需要回看图纸或清单说明。' }
    if (item.feature.includes('详见图纸') && item.feature.length < 18) return { ...item, matchedCode, standard, issue: '特征待补', reason: '项目特征偏简，只有“详见图纸”类描述。' }
    return { ...item, matchedCode, standard, issue: '正常', reason: '编码、名称和单位已匹配。' }
  })
}

function StatusPill({ children, tone }: { children: string; tone: string }) {
  return <span className={`status-pill ${tone}`}>{children}</span>
}

function StatCard({ label, value, tone, icon: Icon }: { label: string; value: string; tone: string; icon: typeof Database }) {
  return (
    <div className={`stat-card ${tone}`}>
      <div className="stat-icon">
        <Icon size={20} />
      </div>
      <div>
        <p>{label}</p>
        <strong>{value}</strong>
      </div>
    </div>
  )
}

export default function App() {
  const [activeView, setActiveView] = useState<ViewKey>('项目管理')
  const [projectOpen, setProjectOpen] = useState(false)
  const [standards, setStandards] = useState<StandardItem[]>([])
  const [projects, setProjects] = useState(loadProjects)
  const [activeProjectId, setActiveProjectId] = useState(() => window.localStorage.getItem(storageKeys.activeProjectId) || loadProjects()[0]?.id || '')
  const [selectedStandardCollection, setSelectedStandardCollection] = useState('全部')
  const [selectedStandardChapter, setSelectedStandardChapter] = useState('全部')
  const [databaseCollections, setDatabaseCollections] = useState<DatabaseCollection[]>([])
  const [databaseStatus, setDatabaseStatus] = useState('正在连接数据库')
  const [activeProjectTab, setActiveProjectTab] = useState<ProjectDetailTab>('清单对比')
  const [businessPage, setBusinessPage] = useState(1)
  const [issueScope, setIssueScope] = useState('all')
  const [notice, setNotice] = useState('标准库为全局基础数据，项目清单按项目导入后与标准库对比。')
  const standardInputRef = useRef<HTMLInputElement>(null)
  const projectInputRef = useRef<HTMLInputElement>(null)
  const projectImportModeRef = useRef<ProjectImportMode>('new')

  const activeProject = projects.find((project) => project.id === activeProjectId) ?? projects[0]
  const projectItems = activeProject?.items ?? []
  const matchResults = useMemo(() => matchProjectItems(projectItems, standards), [projectItems, standards])
  const issueScopeOptions = useMemo<IssueScopeOption[]>(() => {
    const allOption: IssueScopeOption = {
      key: 'all',
      label: '全部',
      kind: 'all',
      totalCount: matchResults.length,
      issueCount: matchResults.filter((item) => item.issue !== '正常').length,
    }
    const optionMap = new Map<string, IssueScopeOption>()

    for (const item of matchResults) {
      const scope = getProjectScopeFromText(item.specialty)
      const parent = scope.unitProject ? { kind: 'unit' as const, label: scope.unitProject } : { kind: 'work' as const, label: scope.work }
      const divisionParentLabel = scope.unitProject ? `${scope.unitProject} / ${scope.work}` : scope.work
      const scopeEntries = [
        { ...parent, level: 0 },
        ...(scope.unitProject
          ? [
              {
                kind: 'work' as const,
                label: scope.work,
                parentLabel: scope.unitProject,
                level: 1,
              },
            ]
          : []),
        ...(scope.division
          ? [
              {
                kind: 'division' as const,
                label: scope.division,
                parentLabel: divisionParentLabel,
                level: scope.unitProject ? 2 : 1,
              },
            ]
          : []),
      ]

      for (const option of scopeEntries) {
        const key = getIssueScopeKey(option.kind, option.label, option.parentLabel)
        const current = optionMap.get(key) ?? {
          key,
          label: option.label,
          kind: option.kind,
          parentLabel: option.parentLabel,
          level: option.level,
          totalCount: 0,
          issueCount: 0,
        }
        current.totalCount += 1
        if (item.issue !== '正常') current.issueCount += 1
        optionMap.set(key, current)
      }
    }

    const options = Array.from(optionMap.values())
    const parents = options
      .filter((option) => option.level === 0)
      .sort((a, b) => b.issueCount - a.issueCount || b.totalCount - a.totalCount || a.label.localeCompare(b.label, 'zh-CN'))
    const children = options
      .filter((option) => option.level !== 0)
      .sort((a, b) => b.issueCount - a.issueCount || b.totalCount - a.totalCount || a.label.localeCompare(b.label, 'zh-CN'))

    return [
      allOption,
      ...parents.flatMap((parent) => {
        const workChildren = children.filter((child) => child.kind === 'work' && child.parentLabel === parent.label)
        const directDivisions = children.filter((child) => child.kind === 'division' && child.parentLabel === parent.label)

        return [
          parent,
          ...workChildren.flatMap((work) => [
            work,
            ...children.filter((child) => child.kind === 'division' && child.parentLabel === `${parent.label} / ${work.label}`),
          ]),
          ...directDivisions,
        ]
      }),
    ]
  }, [matchResults])
  const issueItems = matchResults.filter((item) => item.issue !== '正常')
  const matchedCount = matchResults.filter((item) => item.issue !== '未匹配').length
  const checkedCount = standards.filter((item) => item.status === '已校对').length
  const businessPageCount = Math.max(1, Math.ceil(projectItems.length / businessPageSize))
  const businessPageStart = (businessPage - 1) * businessPageSize
  const visibleBusinessItems = projectItems.slice(businessPageStart, businessPageStart + businessPageSize)
  const businessSummary = useMemo(() => {
    return projectItems.reduce(
      (summary, item) => {
        const tenderQuantity = item.quantity || 0
        const estimatedQuantity = item.estimatedQuantity === undefined || item.estimatedQuantity === 0 ? tenderQuantity : item.estimatedQuantity
        const bidUnitPrice = item.bidUnitPrice || 0
        const bidAmount = tenderQuantity * bidUnitPrice
        const estimatedRevenue = estimatedQuantity * bidUnitPrice
        const revenueDelta = estimatedRevenue - bidAmount
        const changedCount = estimatedQuantity === tenderQuantity ? 0 : 1

        return {
          bidAmount: summary.bidAmount + bidAmount,
          estimatedRevenue: summary.estimatedRevenue + estimatedRevenue,
          revenueDelta: summary.revenueDelta + revenueDelta,
          changedCount: summary.changedCount + changedCount,
        }
      },
      { bidAmount: 0, estimatedRevenue: 0, revenueDelta: 0, changedCount: 0 },
    )
  }, [projectItems])
  const standardCollections = useMemo<StandardCollection[]>(() => {
    const groups = new Map<string, StandardItem[]>()
    for (const item of standards) {
      const key = getStandardCollectionKey(item)
      const items = groups.get(key) ?? []
      items.push(item)
      groups.set(key, items)
    }

    return Array.from(groups.entries()).map(([key, items]) => ({
      key,
      name: getStandardCollectionName(key),
      source: getStandardCollectionSource(key),
      count: items.length,
      chapterCount: new Set(items.map((item) => item.chapter).filter(Boolean)).size,
    }))
  }, [standards])
  const visibleStandardBase = useMemo(
    () => {
      if (selectedStandardCollection === '全部') return standards
      if (selectedStandardCollection.startsWith('db:')) {
        const collectionId = Number(selectedStandardCollection.slice(3))
        return standards.filter((item) => item.collectionId === collectionId)
      }
      return standards.filter((item) => getStandardCollectionKey(item) === selectedStandardCollection)
    },
    [selectedStandardCollection, standards],
  )
  const standardChapters = useMemo(() => Array.from(new Set(visibleStandardBase.map((item) => item.chapter || '未分章节'))), [visibleStandardBase])
  const visibleStandards = useMemo(
    () => (selectedStandardChapter === '全部' ? visibleStandardBase : visibleStandardBase.filter((item) => (item.chapter || '未分章节') === selectedStandardChapter)),
    [selectedStandardChapter, visibleStandardBase],
  )

  useEffect(() => {
    void refreshDatabaseCollections()
    void refreshDatabaseProjects()
  }, [])

  useEffect(() => {
    setBusinessPage(1)
    setIssueScope('all')
  }, [activeProjectId, activeProjectTab])

  useEffect(() => {
    if (businessPage > businessPageCount) setBusinessPage(businessPageCount)
  }, [businessPage, businessPageCount])

  async function refreshDatabaseCollections() {
    try {
      const nextCollections = await fetchDatabaseCollections()
      setDatabaseCollections(nextCollections)
      setDatabaseStatus(nextCollections.length ? `数据库已连接，${nextCollections.length} 个资料集` : '数据库已连接，暂无资料集')
      if (nextCollections.length) {
        await openAllDatabaseCollections(nextCollections)
      } else {
        setStandards([])
        setSelectedStandardCollection('全部')
        setSelectedStandardChapter('全部')
      }
    } catch {
      setDatabaseCollections([])
      setDatabaseStatus('数据库未连接，当前显示浏览器缓存')
    }
  }

  async function refreshDatabaseProjects() {
    try {
      const databaseProjects = await fetchDatabaseProjects()
      if (databaseProjects.length) {
        setProjects(databaseProjects)
        saveStoredItems(storageKeys.projects, databaseProjects)
        if (!databaseProjects.some((project) => project.id === activeProjectId)) {
          setActiveProjectId(databaseProjects[0].id)
          window.localStorage.setItem(storageKeys.activeProjectId, databaseProjects[0].id)
        }
        return
      }

      setProjects([])
      setActiveProjectId('')
      window.localStorage.removeItem(storageKeys.projects)
      window.localStorage.removeItem(storageKeys.projectItems)
      window.localStorage.removeItem(storageKeys.activeProjectId)
    } catch {
      setNotice('数据库项目读取失败，当前使用浏览器缓存。')
    }
  }

  async function openDatabaseCollection(collection: DatabaseCollection) {
    try {
      if (!standards.some((item) => item.collectionId === collection.id)) {
        const nextStandards = await fetchAllDatabaseCollectionItems(databaseCollections.length ? databaseCollections : [collection])
        setStandards(nextStandards)
        saveStoredItems(storageKeys.standards, nextStandards)
      }
      setSelectedStandardCollection(`db:${collection.id}`)
      setSelectedStandardChapter('全部')
      setNotice(`当前查看“${collection.name}”，共 ${collection.item_count} 条。项目匹配仍使用全部标准库。`)
    } catch {
      setNotice('数据库资料集读取失败，请确认本地 API 是否运行。')
    }
  }

  async function openAllDatabaseCollections(collections = databaseCollections) {
    try {
      const nextStandards = await fetchAllDatabaseCollectionItems(collections)
      setStandards(nextStandards)
      saveStoredItems(storageKeys.standards, nextStandards)
      setSelectedStandardCollection('全部')
      setSelectedStandardChapter('全部')
      setNotice(collections.length ? `已从数据库打开全部 ${collections.length} 个资料集，共 ${nextStandards.length} 条。` : '数据库暂无资料集。')
    } catch {
      setNotice('数据库资料集读取失败，请确认本地 API 是否运行。')
    }
  }

  function saveProjects(nextProjects: ProjectRecord[]) {
    setProjects(nextProjects)
    saveStoredItems(storageKeys.projects, nextProjects)
  }

  function updateProjectItem(code: string, patch: Partial<ProjectItem>) {
    if (!activeProject) return

    const nextProjects = projects.map((project) =>
      project.id === activeProject.id
        ? {
            ...project,
            items: project.items.map((item) => (item.code === code ? { ...item, ...patch } : item)),
          }
        : project,
    )
    saveProjects(nextProjects)
    void patchProjectItemInDatabase(activeProject.id, code, patch).catch(() => {
      setNotice('经营判断已保存到浏览器缓存，数据库暂时未写入。')
    })
  }

  function openProject(projectId: string) {
    setActiveProjectId(projectId)
    setBusinessPage(1)
    window.localStorage.setItem(storageKeys.activeProjectId, projectId)
    setProjectOpen(true)
  }

  function selectProject(projectId: string) {
    setActiveProjectId(projectId)
    setBusinessPage(1)
    window.localStorage.setItem(storageKeys.activeProjectId, projectId)
    setActiveView('项目管理')
    setProjectOpen(true)
  }

  async function deleteActiveProject() {
    if (!activeProject) return
    const confirmed = window.confirm(`确认删除项目“${activeProject.name}”？\n\n项目清单和经营判断记录会一起删除，此操作不可撤销。`)
    if (!confirmed) return

    try {
      await deleteProjectFromDatabase(activeProject.id)
      const nextProjects = projects.filter((project) => project.id !== activeProject.id)
      saveProjects(nextProjects)
      const nextActiveProject = nextProjects[0]
      setActiveProjectId(nextActiveProject?.id ?? '')
      if (nextActiveProject) {
        window.localStorage.setItem(storageKeys.activeProjectId, nextActiveProject.id)
      } else {
        window.localStorage.removeItem(storageKeys.activeProjectId)
      }
      setProjectOpen(Boolean(nextActiveProject))
      setBusinessPage(1)
      setIssueScope('all')
      setNotice(`已删除项目“${activeProject.name}”。`)
    } catch {
      setNotice('删除项目失败，请确认本地 API 是否运行。')
    }
  }

  async function createProject() {
    const draftProject: ProjectRecord = {
      id: `project-${Date.now()}`,
      name: `新项目 ${projects.length + 1}`,
      area: '待填写',
      updatedAt: '未导入',
      items: [],
    }
    let nextProject = draftProject
    let savedToDatabase = false
    try {
      nextProject = await upsertProjectToDatabase(draftProject)
      savedToDatabase = true
    } catch {
      savedToDatabase = false
    }
    saveProjects([nextProject, ...projects])
    openProject(nextProject.id)
    setNotice(savedToDatabase ? '已创建空项目并写入数据库。' : '已创建空项目，当前保存到浏览器缓存。')
  }

  function chooseProjectFile(mode: ProjectImportMode) {
    projectImportModeRef.current = mode
    projectInputRef.current?.click()
  }

  async function importStandards(file?: File) {
    if (!file) return
    try {
      const rows = await readRows(file)
      const nextStandards = mapStandardRows(rows)
      if (nextStandards.length === 0) {
        setNotice('标准库文件没有识别到有效条目，请检查表头。')
        return
      }
      setStandards(nextStandards)
      saveStoredItems(storageKeys.standards, nextStandards)
      setSelectedStandardCollection('全部')
      setSelectedStandardChapter('全部')
      setActiveView('标准库')
      try {
        await upsertCollectionToDatabase(nextStandards, inferCollectionPayloadFromRows(rows, nextStandards))
        const nextCollections = await fetchDatabaseCollections()
        setDatabaseCollections(nextCollections)
        setDatabaseStatus(nextCollections.length ? `数据库已连接，${nextCollections.length} 个资料集` : '数据库已连接，暂无资料集')
        await openAllDatabaseCollections(nextCollections)
        const totalItems = nextCollections.reduce((sum, collection) => sum + collection.item_count, 0)
        setNotice(`已导入并更新数据库资料集 ${nextStandards.length} 条。当前全部标准资料共 ${totalItems} 条。`)
      } catch {
        setNotice(`已导入前端缓存 ${nextStandards.length} 条。数据库服务未连接，稍后可重新导入写入数据库。`)
      }
    } catch (error) {
      setNotice(error instanceof Error && error.message === 'PDF_IMPORT_PENDING' ? 'PDF 导入需要后端解析；目前请先用 Excel。' : '标准库文件读取失败，请检查格式。')
    }
  }

  async function importProjectItems(file?: File) {
    if (!file) return
    try {
      const nextItems = mapProjectRows(await readProjectRows(file))
      if (nextItems.length === 0) {
        setNotice('项目清单文件没有识别到有效条目，请检查表头。')
        return
      }

      const today = new Date().toISOString().slice(0, 10)
      const importMode = projectImportModeRef.current
      const fileProjectName = getProjectNameFromFile(file)
      const targetProject =
        importMode === 'current' && activeProject ? activeProject : projects.find((project) => project.name === fileProjectName)
      const shouldRenameCurrentProject =
        Boolean(targetProject) &&
        importMode === 'current' &&
        targetProject?.items.length === 0 &&
        /^新项目\s*\d+$/.test(targetProject?.name ?? '')
      const draftProject: ProjectRecord = targetProject
        ? {
            ...targetProject,
            name: shouldRenameCurrentProject ? fileProjectName : targetProject.name,
            updatedAt: today,
            items: nextItems,
          }
        : {
            id: `project-${Date.now()}`,
            name: fileProjectName,
            area: '未注明',
            updatedAt: today,
            items: nextItems,
          }
      let nextProject = draftProject
      let savedToDatabase = false
      try {
        nextProject = await upsertProjectToDatabase(draftProject)
        savedToDatabase = true
      } catch {
        savedToDatabase = false
      }
      const nextProjects = targetProject
        ? projects.map((project) => (project.id === targetProject.id ? nextProject : project))
        : [nextProject, ...projects]

      saveProjects(nextProjects)
      setActiveProjectId(nextProject.id)
      window.localStorage.setItem(storageKeys.activeProjectId, nextProject.id)
      setActiveView('项目管理')
      setProjectOpen(true)
      setNotice(savedToDatabase ? `已导入“${nextProject.name}”项目清单 ${nextItems.length} 条，并写入数据库。` : `已导入“${nextProject.name}”项目清单 ${nextItems.length} 条，当前保存到浏览器缓存。`)
    } catch (error) {
      setNotice(error instanceof Error && error.message === 'PDF_IMPORT_PENDING' ? 'PDF 导入需要后端解析；目前请先用 Excel。' : '项目清单文件读取失败，请检查格式。')
    }
  }

  function resetSamples() {
    setStandards([])
    setProjects(sampleProjects)
    window.localStorage.removeItem(storageKeys.standards)
    saveStoredItems(storageKeys.projects, sampleProjects)
    setActiveProjectId(sampleProjects[0].id)
    setSelectedStandardCollection('全部')
    setSelectedStandardChapter('全部')
    window.localStorage.setItem(storageKeys.activeProjectId, sampleProjects[0].id)
    setNotice('已恢复项目样例，标准库已清空。')
  }

  function exportResults() {
    downloadCsv(`${activeProject?.name ?? '项目'}-清单匹配结果.csv`, [
      ['项目编码', '匹配编码', '项目名称', '标准名称', '计量单位', '标准单位', '工程数量', '状态', '原因'],
      ...matchResults.map((item) => [item.code, item.matchedCode, item.name, item.standard?.name ?? '', item.unit, item.standard?.unit ?? '', String(item.quantity), item.issue, item.reason]),
    ])
  }

  function exportCurrentStandards(title: string, collection?: DatabaseCollection) {
    const metadata: CollectionPayload = collection
      ? {
          type: collection.type,
          region: collection.region,
          specialty: collection.specialty,
          standardNo: collection.standard_no,
          year: collection.year,
          name: collection.name,
          source: collection.source,
        }
      : inferCollectionPayload(visibleStandardBase)

    downloadCsv(`${toSafeFilename(title)}-标准库.csv`, [
      standardExportHeaders,
      ...visibleStandardBase.map((item) => [
        metadata.type,
        metadata.region,
        metadata.standardNo,
        metadata.year,
        metadata.name,
        item.code,
        item.name,
        item.specialty,
        item.chapter,
        item.unit,
        item.features,
        item.rule,
        item.work,
        item.source || metadata.source,
        item.status,
      ]),
    ])
  }

  function renderProjectList() {
    const totalProjectItems = projects.reduce((sum, project) => sum + project.items.length, 0)
    const totalIssues = projects.reduce((sum, project) => sum + matchProjectItems(project.items, standards).filter((item) => item.issue !== '正常').length, 0)
    const importedProjects = projects.filter((project) => project.items.length > 0).length

    return (
      <>
        <section className="dashboard-hero">
          <div>
            <p className="eyebrow">项目管理</p>
            <h2>工程清单工作台</h2>
            <p className="section-note">从项目进入清单对比和经营判断。导入时按文件名查询已有项目：同名更新，不存在新建。</p>
          </div>
          <div className="actions">
            <button className="ghost-button" onClick={createProject}>
              <Plus size={17} />
              新建空项目
            </button>
            <button className="primary-button" onClick={() => chooseProjectFile('new')}>
              <Upload size={17} />
              导入/查询项目清单
            </button>
          </div>
        </section>
        <section className="stats-grid" aria-label="工作台概况">
          <StatCard label="项目总数" value={`${projects.length}`} tone="green" icon={FolderKanban} />
          <StatCard label="已导入项目" value={`${importedProjects}`} tone="teal" icon={CheckCircle2} />
          <StatCard label="清单条目" value={`${totalProjectItems}`} tone="amber" icon={FileSpreadsheet} />
          <StatCard label="问题提示" value={`${totalIssues}`} tone="red" icon={AlertTriangle} />
        </section>
        <section className="dashboard-grid">
          <div className="panel project-list-panel">
            <div className="panel-header">
              <div>
                <p className="eyebrow">项目列表</p>
                <h3>选择一个项目继续</h3>
              </div>
              <span className="mini-button">{projects.length} 个项目</span>
            </div>
            <div className="project-list">
              {projects.map((project) => {
                const results = matchProjectItems(project.items, standards)
                const issues = results.filter((item) => item.issue !== '正常')
                const matched = results.filter((item) => item.issue !== '未匹配')
                const matchedRate = project.items.length ? Math.round((matched.length / project.items.length) * 100) : 0

                return (
                  <button className="project-row-card" key={project.id} onClick={() => openProject(project.id)}>
                    <div className="project-row-main">
                      <div className="project-row-icon">
                        <FolderKanban size={20} />
                      </div>
                      <div>
                        <h3>{project.name}</h3>
                        <p>
                          {project.area} / 更新：{project.updatedAt}
                        </p>
                      </div>
                    </div>
                    <div className="project-row-progress">
                      <span>{matchedRate}% 匹配</span>
                      <div>
                        <i style={{ width: `${matchedRate}%` }} />
                      </div>
                    </div>
                    <div className="project-row-meta">
                      <span>{project.items.length} 条清单</span>
                      <span>{matched.length} 条匹配</span>
                      <StatusPill tone={project.items.length ? (issues.length ? 'warn' : 'ok') : 'warn'}>{project.items.length ? (issues.length ? `${issues.length} 条提示` : '正常') : '未导入'}</StatusPill>
                    </div>
                  </button>
                )
              })}
            </div>
          </div>

          <aside className="panel dashboard-side-panel">
            <div className="panel-header">
              <div>
                <p className="eyebrow">资料状态</p>
                <h3>全局标准库</h3>
              </div>
              <Database size={20} />
            </div>
            <div className="side-metric">
              <strong>{standards.length}</strong>
              <span>标准条目</span>
            </div>
            <div className="standard-list">
              <div className="standard-row">
                <div>
                  <p>数据库</p>
                  <strong>{databaseCollections.length ? `${databaseCollections.length} 个资料集` : databaseStatus}</strong>
                </div>
              </div>
              <div className="standard-row">
                <div>
                  <p>已校对</p>
                  <strong>{checkedCount} 条</strong>
                </div>
              </div>
            </div>
            <div className="side-actions">
              <button className="ghost-button" onClick={() => setActiveView('标准库')}>
                <Library size={16} />
                查看标准库
              </button>
              <button className="ghost-button" onClick={() => downloadCsv('项目清单模板.csv', [projectHeaders])}>
                <Download size={16} />
                清单模板
              </button>
            </div>
          </aside>
        </section>
      </>
    )
  }

  function renderProjectDetail() {
    if (!activeProject) return renderProjectList()

    return (
      <>
        <section className="project-detail-bar">
          <div className="project-detail-title">
            <button className="icon-button" onClick={() => setProjectOpen(false)} aria-label="返回项目">
              <ArrowLeft size={17} />
            </button>
            <div>
              <p className="eyebrow">
                项目详情 / {activeProject.area} / 更新：{activeProject.updatedAt}
              </p>
              <h2>{activeProject.name}</h2>
            </div>
          </div>
          <div className="actions">
            <button className="danger-button" onClick={deleteActiveProject}>
              <Trash2 size={17} />
              删除项目
            </button>
            <button className="primary-button" onClick={() => chooseProjectFile('current')}>
              <Upload size={17} />
              更新项目清单
            </button>
          </div>
        </section>
        <section className="project-switcher" aria-label="项目切换">
          {projects.map((project) => (
            <button className={activeProject.id === project.id ? 'active' : ''} key={project.id} onClick={() => selectProject(project.id)}>
              <div className="project-switcher-icon">
                <FolderKanban size={18} />
              </div>
              <span className="project-switcher-text">
                <span className="project-switcher-name">{project.name}</span>
                <span className="project-switcher-meta">
                  {project.area} / {project.items.length} 条清单 / 更新：{project.updatedAt}
                </span>
              </span>
              <StatusPill tone={activeProject.id === project.id ? 'ok' : project.items.length ? 'warn' : 'warn'}>{activeProject.id === project.id ? '当前' : '切换'}</StatusPill>
            </button>
          ))}
        </section>
        <section className="stats-grid" aria-label="项目概况">
          <StatCard label="项目清单项" value={`${projectItems.length}`} tone="green" icon={FileSpreadsheet} />
          <StatCard label="已匹配标准" value={`${matchedCount}`} tone="teal" icon={CheckCircle2} />
          <StatCard label="问题提示" value={`${issueItems.length}`} tone="red" icon={AlertTriangle} />
          <StatCard label="全局标准库" value={`${standards.length}`} tone="amber" icon={Database} />
        </section>
        <section className="project-tabs" aria-label="项目功能切换">
          <button className={activeProjectTab === '清单对比' ? 'active' : ''} onClick={() => setActiveProjectTab('清单对比')}>
            <span>清单对比</span>
            <strong>{issueItems.length} 条提示</strong>
          </button>
          <button className={activeProjectTab === '经营判断' ? 'active' : ''} onClick={() => setActiveProjectTab('经营判断')}>
            <span>经营判断</span>
            <strong>{businessSummary.changedCount} 项变化</strong>
          </button>
        </section>
        {activeProjectTab === '清单对比' ? renderComparePanel() : renderBusinessPanel()}
      </>
    )
  }

  function renderBusinessPanel() {
    return (
      <section className="panel business-panel">
        <div className="panel-header">
          <div>
            <p className="eyebrow">经营判断</p>
            <h3>现场预估与收入变化</h3>
            <span className="panel-subtitle">当前项目：{activeProject?.name ?? '未选择项目'}</span>
          </div>
          <div className="summary-strip compact-strip">
            <span>投标金额 {businessSummary.bidAmount.toLocaleString('zh-CN')}</span>
            <span>预计收入 {businessSummary.estimatedRevenue.toLocaleString('zh-CN')}</span>
            <span>收入变化 {businessSummary.revenueDelta.toLocaleString('zh-CN')}</span>
            <span>{businessSummary.changedCount} 项数量变化</span>
          </div>
        </div>

        {projectItems.length > businessPageSize && (
          <div className="table-toolbar">
            <span>
              当前显示 {businessPageStart + 1}-{Math.min(businessPageStart + businessPageSize, projectItems.length)} 条，共 {projectItems.length} 条
            </span>
            <div>
              <button className="mini-button" disabled={businessPage === 1} onClick={() => setBusinessPage((page) => Math.max(1, page - 1))}>
                上一页
              </button>
              <button className="mini-button" disabled={businessPage === businessPageCount} onClick={() => setBusinessPage((page) => Math.min(businessPageCount, page + 1))}>
                下一页
              </button>
            </div>
          </div>
        )}

        <div className="table-wrap" key={`${activeProject?.id ?? 'none'}-business-wrap`}>
          <table className="business-table" key={`${activeProject?.id ?? 'none'}-business-table`}>
            <thead>
              <tr>
                <th>项目编码</th>
                <th>项目名称</th>
                <th>工作内容/项目特征</th>
                <th>单位</th>
                <th>招标量</th>
                <th>控制价单价</th>
                <th>投标单价</th>
                <th>现场预估量</th>
                <th>增减量</th>
                <th>投标金额</th>
                <th>预计收入</th>
                <th>收入变化</th>
                <th>备注</th>
              </tr>
            </thead>
            <tbody>
              {projectItems.length === 0 ? (
                <tr>
                  <td colSpan={13} className="empty-cell">
                    当前项目还没有导入清单。
                  </td>
                </tr>
              ) : (
                visibleBusinessItems.map((item, index) => {
                  const tenderQuantity = item.quantity || 0
                  const estimatedQuantity = item.estimatedQuantity === undefined || item.estimatedQuantity === 0 ? tenderQuantity : item.estimatedQuantity
                  const bidUnitPrice = item.bidUnitPrice || 0
                  const quantityDelta = estimatedQuantity - tenderQuantity
                  const bidAmount = tenderQuantity * bidUnitPrice
                  const estimatedRevenue = estimatedQuantity * bidUnitPrice
                  const revenueDelta = estimatedRevenue - bidAmount

                  return (
                    <tr key={`${activeProject?.id ?? 'none'}-${businessPageStart + index}-${item.code}-business`}>
                      <td className="mono">{item.code}</td>
                      <td>
                        <span className="item-name-cell">{item.name}</span>
                      </td>
                      <td className="feature-cell">
                        <div className="feature-scroll">{item.feature || '-'}</div>
                      </td>
                      <td>{item.unit}</td>
                      <td>{tenderQuantity.toLocaleString('zh-CN')}</td>
                      <td>
                        <input
                          className="table-input"
                          inputMode="decimal"
                          value={item.controlUnitPrice ?? ''}
                          onChange={(event) => updateProjectItem(item.code, { controlUnitPrice: parseOptionalNumber(event.target.value) })}
                        />
                      </td>
                      <td>
                        <input
                          className="table-input"
                          inputMode="decimal"
                          value={item.bidUnitPrice ?? ''}
                          onChange={(event) => updateProjectItem(item.code, { bidUnitPrice: parseOptionalNumber(event.target.value) })}
                        />
                      </td>
                      <td>
                        <input
                          className="table-input"
                          inputMode="decimal"
                          value={estimatedQuantity || ''}
                          onChange={(event) => updateProjectItem(item.code, { estimatedQuantity: parseOptionalNumber(event.target.value) })}
                        />
                      </td>
                      <td>
                        <span className={quantityDelta >= 0 ? 'profit positive' : 'profit negative'}>{quantityDelta.toLocaleString('zh-CN')}</span>
                      </td>
                      <td>{bidAmount.toLocaleString('zh-CN')}</td>
                      <td>{estimatedRevenue.toLocaleString('zh-CN')}</td>
                      <td>
                        <span className={revenueDelta >= 0 ? 'profit positive' : 'profit negative'}>{revenueDelta.toLocaleString('zh-CN')}</span>
                      </td>
                      <td>
                        <input className="note-input" value={item.note || ''} onChange={(event) => updateProjectItem(item.code, { note: event.target.value })} />
                      </td>
                    </tr>
                  )
                })
              )}
            </tbody>
          </table>
        </div>
      </section>
    )
  }

  function renderComparePanel() {
    return (
      <section className="panel">
        <div className="panel-header">
          <div>
            <p className="eyebrow">问题清单</p>
            <h3>先提示，不定案</h3>
          </div>
          <button className="ghost-button" onClick={exportResults}>
            <Download size={16} />
            导出结果
          </button>
        </div>
        <div className="issue-scope-list">
          {issueScopeOptions.map((option) => (
            <button className={[issueScope === option.key ? 'active' : '', option.level ? 'child' : '', option.level === 2 ? 'grandchild' : ''].filter(Boolean).join(' ')} key={option.key} onClick={() => setIssueScope(option.key)}>
              <span>
                {getIssueScopeLabel(option)}
                <strong>{option.label}</strong>
              </span>
              <span className="issue-scope-count">
                {option.issueCount} / {option.totalCount}
              </span>
            </button>
          ))}
        </div>
      </section>
    )
  }

  function renderStandards() {
    const selectedDatabaseCollection = databaseCollections.find((collection) => selectedStandardCollection === `db:${collection.id}`)
    const standardTitle = selectedDatabaseCollection?.name ?? (selectedStandardCollection === '全部' ? '全部标准资料' : getStandardCollectionName(selectedStandardCollection))

    return (
      <>
        <section className="page-title">
          <div>
            <p className="eyebrow">资料库</p>
            <h2>选择要查看的计量标准</h2>
          </div>
          <div className="actions">
            <span className="mini-button">{databaseStatus}</span>
            <button className="primary-button" onClick={() => standardInputRef.current?.click()}>
              <Upload size={17} />
              导入标准库
            </button>
          </div>
        </section>

        <section className="library-grid">
          <button
            className={`library-card ${selectedStandardCollection === '全部' ? 'active' : ''}`}
            onClick={() => {
              if (databaseCollections.length) {
                void openAllDatabaseCollections()
                return
              }
              setSelectedStandardCollection('全部')
              setSelectedStandardChapter('全部')
            }}
          >
            <div className="project-card-top">
              <div className="stat-icon green">
                <Library size={22} />
              </div>
              <StatusPill tone="ok">全部</StatusPill>
            </div>
            <h3>全部标准资料</h3>
            <p>查看当前已经导入的所有计量标准条目。</p>
            <div className="summary-strip">
              <span>{standards.length} 条</span>
              <span>{databaseCollections.length || standardCollections.length} 个资料集</span>
              <span>{checkedCount} 条已校对</span>
            </div>
          </button>

          {databaseCollections.length
            ? databaseCollections.map((collection) => (
                <button className={`library-card ${selectedStandardCollection === `db:${collection.id}` ? 'active' : ''}`} key={collection.id} onClick={() => void openDatabaseCollection(collection)}>
                  <div className="project-card-top">
                    <div className="stat-icon green">
                      <BookOpen size={22} />
                    </div>
                    <StatusPill tone="ok">{collection.type}</StatusPill>
                  </div>
                  <h3>{collection.name}</h3>
                  <p>{formatCollectionMeta(collection)}</p>
                  <div className="summary-strip">
                    <span>{collection.item_count} 条</span>
                    <span>{collection.year}</span>
                    <span>{collection.status === 'active' ? '启用' : collection.status}</span>
                  </div>
                </button>
              ))
            : standardCollections.map((collection) => (
                <button
                  className={`library-card ${selectedStandardCollection === collection.key ? 'active' : ''}`}
                  key={collection.key}
                  onClick={() => {
                    setSelectedStandardCollection(collection.key)
                    setSelectedStandardChapter('全部')
                  }}
                >
                  <div className="project-card-top">
                    <div className="stat-icon green">
                      <BookOpen size={22} />
                    </div>
                    <StatusPill tone="ok">计量标准</StatusPill>
                  </div>
                  <h3>{collection.name}</h3>
                  <p>{collection.source}</p>
                  <div className="summary-strip">
                    <span>{collection.count} 条</span>
                    <span>{collection.chapterCount || 1} 个章节</span>
                  </div>
                </button>
              ))}
        </section>

        <section className="panel library-panel">
          <div className="panel-header">
            <div>
              <p className="eyebrow">当前查看</p>
              <h3>{standardTitle}</h3>
            </div>
            <div className="actions">
              <span className="mini-button">{visibleStandards.length} 条</span>
              <button className="ghost-button" onClick={() => exportCurrentStandards(standardTitle, selectedDatabaseCollection)}>
                <Download size={16} />
                导出资料集
              </button>
            </div>
          </div>

          <div className="chapter-strip">
            <button className={selectedStandardChapter === '全部' ? 'active' : ''} onClick={() => setSelectedStandardChapter('全部')}>
              全部章节
            </button>
            {standardChapters.map((chapter) => (
              <button className={selectedStandardChapter === chapter ? 'active' : ''} key={chapter} onClick={() => setSelectedStandardChapter(chapter)}>
                {chapter}
              </button>
            ))}
          </div>

          <div className="table-wrap">
            <table>
              <thead>
                <tr>
                  <th>标准编码</th>
                  <th>项目名称</th>
                  <th>专业</th>
                  <th>章节</th>
                  <th>单位</th>
                  <th>项目特征</th>
                  <th>工程量计算规则</th>
                  <th>工作内容</th>
                </tr>
              </thead>
              <tbody>
                {visibleStandards.map((item) => (
                  <tr key={`${item.code}-${item.name}`}>
                    <td className="mono">{item.code}</td>
                    <td>{item.name}</td>
                    <td>{item.specialty}</td>
                    <td>{item.chapter}</td>
                    <td>{item.unit}</td>
                    <td className="long-cell">{item.features}</td>
                    <td className="long-cell">{item.rule}</td>
                    <td className="long-cell">{item.work}</td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </section>
      </>
    )
  }

  function renderReports() {
    return (
      <>
        <section className="page-title">
          <div>
            <p className="eyebrow">报表中心</p>
            <h2>问题汇总与导出</h2>
          </div>
          <button className="primary-button" onClick={exportResults}>
            <Download size={17} />
            导出对比结果
          </button>
        </section>
        {renderComparePanel()}
      </>
    )
  }

  function renderCostPage() {
    return (
      <>
        <section className="page-title">
          <div>
            <p className="eyebrow">成本测算</p>
            <h2>当前先做数量与收入判断</h2>
          </div>
        </section>

        <section className="project-switcher" aria-label="项目切换">
          {projects.map((project) => (
            <button className={activeProject?.id === project.id ? 'active' : ''} key={project.id} onClick={() => selectProject(project.id)}>
              <div className="project-switcher-icon">
                <FolderKanban size={18} />
              </div>
              <span className="project-switcher-text">
                <span className="project-switcher-name">{project.name}</span>
                <span className="project-switcher-meta">
                  {project.area} / {project.items.length} 条清单 / 更新：{project.updatedAt}
                </span>
              </span>
              <StatusPill tone={activeProject?.id === project.id ? 'ok' : project.items.length ? 'warn' : 'warn'}>
                {activeProject?.id === project.id ? '当前' : '切换'}
              </StatusPill>
            </button>
          ))}
        </section>

        <section className="notice-bar">
          <span>这里暂不处理企业定额成本，只记录控制价、投标单价、现场预估量和收入变化。</span>
        </section>

        {renderBusinessPanel()}
      </>
    )
  }

  function renderSettings() {
    return (
      <section className="panel">
        <div className="panel-header">
          <div>
            <p className="eyebrow">设置</p>
            <h3>本地数据</h3>
          </div>
          <button className="ghost-button" onClick={resetSamples}>
            <RefreshCw size={16} />
            恢复样例
          </button>
        </div>
        <div className="issue-list">
          <div className="issue-item ok">
            <Database size={18} />
            <div>
              <strong>SQLite 是主要数据库</strong>
              <span>标准库和项目清单优先写入本地 SQLite；浏览器缓存只作为离线兜底。</span>
            </div>
          </div>
          <div className="issue-item warn">
            <AlertTriangle size={18} />
            <div>
              <strong>项目清单是项目数据</strong>
              <span>每个项目独立保存清单、对比结果和经营判断字段，切换项目后只看当前项目。</span>
            </div>
          </div>
        </div>
      </section>
    )
  }

  return (
    <div className="app-shell">
      <aside className="sidebar">
        <div className="brand">
          <div className="brand-mark">
            <BookOpen size={22} />
          </div>
          <div>
            <h1>清单校核</h1>
            <p>本地标准库</p>
          </div>
        </div>
        <nav className="nav-list" aria-label="主导航">
          {navItems.map((item) => {
            const Icon = item.icon
            return (
              <button className={activeView === item.label ? 'active' : ''} key={item.label} onClick={() => setActiveView(item.label as ViewKey)}>
                <Icon size={18} />
                <span>{item.label}</span>
              </button>
            )
          })}
        </nav>
        <div className="sidebar-note">
          <Settings2 size={18} />
          <div>
            <strong>数据关系</strong>
            <span>全局标准库 / 项目清单 / 对比结果</span>
          </div>
        </div>
      </aside>

      <main className="workspace">
        <input ref={standardInputRef} className="file-input" type="file" accept=".csv,.xlsx,.xls,.pdf" onChange={(event) => void importStandards(event.target.files?.[0])} />
        <input
          ref={projectInputRef}
          className="file-input"
          type="file"
          accept=".csv,.xlsx,.xls,.pdf"
          onChange={(event) => {
            void importProjectItems(event.target.files?.[0])
            event.target.value = ''
          }}
        />

        <header className="topbar">
          <div>
            <p className="eyebrow">本地原型</p>
            <h2>{activeView}</h2>
            <div className="topbar-meta">
              <span>当前项目：{activeProject?.name ?? '未选择'}</span>
              <span>标准库 {standards.length} 条</span>
              <span>{databaseStatus}</span>
            </div>
          </div>
        </header>

        <section className="notice-bar">
          <span>{notice}</span>
        </section>

        {activeView === '项目管理' && (projectOpen ? renderProjectDetail() : renderProjectList())}
        {activeView === '标准库' && renderStandards()}
        {activeView === '报表中心' && renderReports()}
        {activeView === '成本测算' && renderCostPage()}
        {activeView === '设置' && renderSettings()}
      </main>
    </div>
  )
}
