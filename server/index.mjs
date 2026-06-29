import { mkdirSync } from 'node:fs'
import { createServer } from 'node:http'
import { dirname, resolve } from 'node:path'
import { DatabaseSync } from 'node:sqlite'

const dbPath = resolve('data/cost-checker.sqlite')
mkdirSync(dirname(dbPath), { recursive: true })

const db = new DatabaseSync(dbPath)
db.exec(`
  PRAGMA foreign_keys = ON;
  PRAGMA journal_mode = WAL;

  CREATE TABLE IF NOT EXISTS collections (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    type TEXT NOT NULL,
    region TEXT NOT NULL,
    specialty TEXT NOT NULL,
    standard_no TEXT NOT NULL,
    year TEXT NOT NULL,
    name TEXT NOT NULL,
    source TEXT NOT NULL DEFAULT '',
    status TEXT NOT NULL DEFAULT 'active',
    imported_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP,
    updated_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP,
    UNIQUE(type, region, specialty, standard_no, year)
  );

  CREATE TABLE IF NOT EXISTS standard_items (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    collection_id INTEGER NOT NULL REFERENCES collections(id) ON DELETE CASCADE,
    code TEXT NOT NULL,
    name TEXT NOT NULL,
    chapter TEXT NOT NULL DEFAULT '',
    unit TEXT NOT NULL DEFAULT '',
    features TEXT NOT NULL DEFAULT '',
    rule TEXT NOT NULL DEFAULT '',
    work TEXT NOT NULL DEFAULT '',
    status TEXT NOT NULL DEFAULT 'pending',
    UNIQUE(collection_id, code, name)
  );

  CREATE TABLE IF NOT EXISTS projects (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    name TEXT NOT NULL,
    region TEXT NOT NULL DEFAULT '',
    status TEXT NOT NULL DEFAULT 'active',
    created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP,
    updated_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP
  );

  CREATE TABLE IF NOT EXISTS project_items (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    project_id INTEGER NOT NULL REFERENCES projects(id) ON DELETE CASCADE,
    code TEXT NOT NULL,
    name TEXT NOT NULL,
    feature TEXT NOT NULL DEFAULT '',
    unit TEXT NOT NULL DEFAULT '',
    quantity REAL NOT NULL DEFAULT 0,
    specialty TEXT NOT NULL DEFAULT '',
    control_unit_price REAL,
    bid_unit_price REAL,
    estimated_quantity REAL,
    note TEXT NOT NULL DEFAULT ''
  );
`)

function ensureColumn(table, column, definition) {
  const columns = db.prepare(`PRAGMA table_info(${table})`).all()
  if (!columns.some((item) => item.name === column)) {
    db.exec(`ALTER TABLE ${table} ADD COLUMN ${column} ${definition}`)
  }
}

ensureColumn('project_items', 'control_unit_price', 'REAL')
ensureColumn('project_items', 'bid_unit_price', 'REAL')
ensureColumn('project_items', 'estimated_quantity', 'REAL')
ensureColumn('project_items', 'note', "TEXT NOT NULL DEFAULT ''")

const collectionList = db.prepare(`
  SELECT
    c.*,
    COUNT(si.id) AS item_count
  FROM collections c
  LEFT JOIN standard_items si ON si.collection_id = c.id
  WHERE c.status = 'active'
  GROUP BY c.id
  ORDER BY c.updated_at DESC, c.id DESC
`)

const collectionById = db.prepare('SELECT * FROM collections WHERE id = ?')
const collectionItemsById = db.prepare('SELECT * FROM standard_items WHERE collection_id = ? ORDER BY code, id')
const projectList = db.prepare(`
  SELECT
    p.*,
    COUNT(pi.id) AS item_count
  FROM projects p
  LEFT JOIN project_items pi ON pi.project_id = p.id
  WHERE p.status = 'active'
  GROUP BY p.id
  ORDER BY p.updated_at DESC, p.id DESC
`)
const projectById = db.prepare('SELECT * FROM projects WHERE id = ?')
const projectByName = db.prepare("SELECT * FROM projects WHERE name = ? AND status = 'active' ORDER BY id DESC LIMIT 1")
const projectItemsByProjectId = db.prepare('SELECT * FROM project_items WHERE project_id = ? ORDER BY id')
const projectItemByProjectAndCode = db.prepare('SELECT * FROM project_items WHERE project_id = ? AND code = ? ORDER BY id LIMIT 1')

const upsertCollection = db.prepare(`
  INSERT INTO collections (type, region, specialty, standard_no, year, name, source, updated_at)
  VALUES (?, ?, ?, ?, ?, ?, ?, CURRENT_TIMESTAMP)
  ON CONFLICT(type, region, specialty, standard_no, year)
  DO UPDATE SET
    name = excluded.name,
    source = excluded.source,
    status = 'active',
    updated_at = CURRENT_TIMESTAMP
  RETURNING id
`)

const deleteCollectionItems = db.prepare('DELETE FROM standard_items WHERE collection_id = ?')
const insertStandardItem = db.prepare(`
  INSERT INTO standard_items (collection_id, code, name, chapter, unit, features, rule, work, status)
  VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
`)
const insertProject = db.prepare(`
  INSERT INTO projects (name, region, status, updated_at)
  VALUES (?, ?, 'active', CURRENT_TIMESTAMP)
  RETURNING id
`)
const updateProject = db.prepare(`
  UPDATE projects
  SET name = ?, region = ?, status = 'active', updated_at = CURRENT_TIMESTAMP
  WHERE id = ?
`)
const deleteProjectById = db.prepare('DELETE FROM projects WHERE id = ?')
const deleteProjectItems = db.prepare('DELETE FROM project_items WHERE project_id = ?')
const insertProjectItem = db.prepare(`
  INSERT INTO project_items (
    project_id,
    code,
    name,
    feature,
    unit,
    quantity,
    specialty,
    control_unit_price,
    bid_unit_price,
    estimated_quantity,
    note
  )
  VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
`)
const updateProjectItem = db.prepare(`
  UPDATE project_items
  SET
    control_unit_price = ?,
    bid_unit_price = ?,
    estimated_quantity = ?,
    note = ?
  WHERE project_id = ? AND code = ?
`)

function readJson(request) {
  return new Promise((resolveJson, reject) => {
    let body = ''
    request.on('data', (chunk) => {
      body += chunk
    })
    request.on('end', () => {
      try {
        resolveJson(body ? JSON.parse(body) : {})
      } catch (error) {
        reject(error)
      }
    })
    request.on('error', reject)
  })
}

function sendJson(response, status, payload) {
  response.writeHead(status, {
    'content-type': 'application/json; charset=utf-8',
    'access-control-allow-origin': '*',
    'access-control-allow-methods': 'GET,POST,DELETE,OPTIONS',
    'access-control-allow-headers': 'content-type',
  })
  response.end(JSON.stringify(payload))
}

function normalizePayloadValue(value, fallback = '') {
  return String(value ?? fallback).trim()
}

function normalizePayloadNumber(value, fallback = 0) {
  const number = Number(value)
  return Number.isFinite(number) ? number : fallback
}

function normalizeOptionalNumber(value) {
  if (value === undefined || value === null || value === '') return null
  const number = Number(value)
  return Number.isFinite(number) ? number : null
}

function mapProject(row, items) {
  return {
    id: String(row.id),
    name: row.name,
    area: row.region || '未注明',
    updatedAt: String(row.updated_at ?? '').slice(0, 10) || '未导入',
    items: items.map((item) => ({
      code: item.code,
      name: item.name,
      feature: item.feature,
      unit: item.unit,
      quantity: item.quantity,
      specialty: item.specialty,
      controlUnitPrice: item.control_unit_price ?? undefined,
      bidUnitPrice: item.bid_unit_price ?? undefined,
      estimatedQuantity: item.estimated_quantity ?? undefined,
      note: item.note || undefined,
    })),
  }
}

function getProjectWithItems(projectId) {
  const project = projectById.get(projectId)
  if (!project) return null
  return mapProject(project, projectItemsByProjectId.all(projectId))
}

function upsertStandardCollection(payload) {
  const collection = payload.collection ?? {}
  const items = Array.isArray(payload.items) ? payload.items : []
  const metadata = {
    type: normalizePayloadValue(collection.type, '计量标准') || '计量标准',
    region: normalizePayloadValue(collection.region, '未注明') || '未注明',
    specialty: normalizePayloadValue(collection.specialty, '未分专业') || '未分专业',
    standardNo: normalizePayloadValue(collection.standardNo, '未注明') || '未注明',
    year: normalizePayloadValue(collection.year, '未注明') || '未注明',
    name: normalizePayloadValue(collection.name, '未命名资料集') || '未命名资料集',
    source: normalizePayloadValue(collection.source),
  }

  let collectionId
  db.exec('BEGIN')
  try {
    const result = upsertCollection.get(
      metadata.type,
      metadata.region,
      metadata.specialty,
      metadata.standardNo,
      metadata.year,
      metadata.name,
      metadata.source,
    )
    collectionId = result.id
    deleteCollectionItems.run(collectionId)

    for (const item of items) {
      insertStandardItem.run(
        collectionId,
        normalizePayloadValue(item.code),
        normalizePayloadValue(item.name),
        normalizePayloadValue(item.chapter),
        normalizePayloadValue(item.unit),
        normalizePayloadValue(item.features),
        normalizePayloadValue(item.rule),
        normalizePayloadValue(item.work),
        normalizePayloadValue(item.status, 'pending') || 'pending',
      )
    }

    db.exec('COMMIT')
  } catch (error) {
    db.exec('ROLLBACK')
    throw error
  }

  return {
    collection: collectionById.get(collectionId),
    itemCount: items.length,
  }
}

function upsertProjectRecord(payload) {
  const project = payload.project ?? {}
  const items = Array.isArray(project.items) ? project.items : []
  const numericId = Number(project.id)
  const existingProject = Number.isInteger(numericId) && numericId > 0 ? projectById.get(numericId) : projectByName.get(normalizePayloadValue(project.name))
  const metadata = {
    name: normalizePayloadValue(project.name, '未命名项目') || '未命名项目',
    region: normalizePayloadValue(project.area, '未注明') || '未注明',
  }

  let projectId
  db.exec('BEGIN')
  try {
    if (existingProject) {
      projectId = existingProject.id
      updateProject.run(metadata.name, metadata.region, projectId)
    } else {
      projectId = insertProject.get(metadata.name, metadata.region).id
    }

    deleteProjectItems.run(projectId)
    for (const item of items) {
      insertProjectItem.run(
        projectId,
        normalizePayloadValue(item.code),
        normalizePayloadValue(item.name),
        normalizePayloadValue(item.feature),
        normalizePayloadValue(item.unit),
        normalizePayloadNumber(item.quantity),
        normalizePayloadValue(item.specialty),
        normalizeOptionalNumber(item.controlUnitPrice),
        normalizeOptionalNumber(item.bidUnitPrice),
        normalizeOptionalNumber(item.estimatedQuantity),
        normalizePayloadValue(item.note),
      )
    }

    db.exec('COMMIT')
  } catch (error) {
    db.exec('ROLLBACK')
    throw error
  }

  return {
    project: getProjectWithItems(projectId),
    itemCount: items.length,
  }
}

function updateProjectItemFields(projectId, code, patch) {
  const project = projectById.get(projectId)
  if (!project) return null
  const item = projectItemByProjectAndCode.get(projectId, code)
  if (!item) return null

  updateProjectItem.run(
    Object.prototype.hasOwnProperty.call(patch, 'controlUnitPrice') ? normalizeOptionalNumber(patch.controlUnitPrice) : item.control_unit_price,
    Object.prototype.hasOwnProperty.call(patch, 'bidUnitPrice') ? normalizeOptionalNumber(patch.bidUnitPrice) : item.bid_unit_price,
    Object.prototype.hasOwnProperty.call(patch, 'estimatedQuantity') ? normalizeOptionalNumber(patch.estimatedQuantity) : item.estimated_quantity,
    Object.prototype.hasOwnProperty.call(patch, 'note') ? normalizePayloadValue(patch.note) : item.note,
    projectId,
    code,
  )

  db.prepare('UPDATE projects SET updated_at = CURRENT_TIMESTAMP WHERE id = ?').run(projectId)
  return getProjectWithItems(projectId)
}

function deleteProjectRecord(projectId) {
  const project = projectById.get(projectId)
  if (!project) return false
  deleteProjectById.run(projectId)
  return true
}

async function handleRequest(request, response) {
  const url = new URL(request.url ?? '/', `http://${request.headers.host}`)

  if (request.method === 'OPTIONS') {
    sendJson(response, 204, {})
    return
  }

  try {
    if (request.method === 'GET' && url.pathname === '/api/health') {
      sendJson(response, 200, { ok: true, dbPath })
      return
    }

    if (request.method === 'GET' && url.pathname === '/api/collections') {
      sendJson(response, 200, { collections: collectionList.all() })
      return
    }

    if (request.method === 'GET' && url.pathname === '/api/projects') {
      const projects = projectList.all().map((project) => getProjectWithItems(project.id))
      sendJson(response, 200, { projects })
      return
    }

    const projectDeleteMatch = url.pathname.match(/^\/api\/projects\/(\d+)$/)
    if (request.method === 'DELETE' && projectDeleteMatch) {
      const deleted = deleteProjectRecord(Number(projectDeleteMatch[1]))
      if (!deleted) {
        sendJson(response, 404, { error: 'Project not found' })
        return
      }
      sendJson(response, 200, { ok: true })
      return
    }

    const collectionItemsMatch = url.pathname.match(/^\/api\/collections\/(\d+)\/items$/)
    if (request.method === 'GET' && collectionItemsMatch) {
      const collectionId = Number(collectionItemsMatch[1])
      sendJson(response, 200, {
        collection: collectionById.get(collectionId),
        items: collectionItemsById.all(collectionId),
      })
      return
    }

    if (request.method === 'POST' && url.pathname === '/api/projects/upsert') {
      const payload = await readJson(request)
      sendJson(response, 200, upsertProjectRecord(payload))
      return
    }

    const projectItemPatchMatch = url.pathname.match(/^\/api\/projects\/(\d+)\/items\/([^/]+)$/)
    if (request.method === 'POST' && projectItemPatchMatch) {
      const projectId = Number(projectItemPatchMatch[1])
      const code = decodeURIComponent(projectItemPatchMatch[2])
      const payload = await readJson(request)
      const project = updateProjectItemFields(projectId, code, payload.patch ?? {})
      if (!project) {
        sendJson(response, 404, { error: 'Project item not found' })
        return
      }
      sendJson(response, 200, { project })
      return
    }

    if (request.method === 'POST' && url.pathname === '/api/collections/upsert') {
      const payload = await readJson(request)
      sendJson(response, 200, upsertStandardCollection(payload))
      return
    }

    sendJson(response, 404, { error: 'Not found' })
  } catch (error) {
    sendJson(response, 500, { error: error instanceof Error ? error.message : 'Unknown error' })
  }
}

const port = Number(process.env.COST_CHECKER_API_PORT ?? 8787)
createServer((request, response) => {
  void handleRequest(request, response)
}).listen(port, '127.0.0.1', () => {
  console.log(`Cost Checker API listening on http://127.0.0.1:${port}`)
  console.log(`SQLite database: ${dbPath}`)
})
