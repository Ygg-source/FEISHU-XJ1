import { bitable } from '@lark-base-open/js-sdk'
import type { IOpenCellValue, IRecord, IRecordValue, ITable } from '@lark-base-open/js-sdk'
import { planCopy, supportsInput } from './copy.ts'
import type { Rule } from './copy.ts'

const pageSize = 200
const batchSize = 200

export function errorMessage(error: unknown) {
  return error instanceof Error ? error.message : String(error)
}

export async function loadTable() {
  const table = await bitable.base.getActiveTable()
  const [tables, fields] = await Promise.all([bitable.base.getTableMetaList(), loadFields(table)])
  return { table, tables, fields }
}

export async function switchTable(id: string) {
  if (!await bitable.ui.switchToTable(id)) throw new Error('飞书未能切换到所选数据表')
  const context = await loadTable()
  if (context.table.id !== id) throw new Error('当前数据表已变化，请刷新')
  return context
}

export function watchTable(onChange: (id: string | null) => void) {
  return bitable.base.onSelectionChange(({ data }) => onChange(data.tableId))
}

async function loadFields(table: ITable) {
  const fields = await table.getFieldList()
  return Promise.all(fields.map((field) => field.getMeta()))
}

async function requireActiveTable(id: string) {
  const table = await bitable.base.getActiveTable()
  if (table.id !== id) throw new Error('当前数据表已变化，请刷新字段并重新预览')
  return table
}

async function readRecords(table: ITable, stringValue = false) {
  const records: IRecord[] = []
  const ids = new Set<string>()
  const tokens = new Set<number>()
  let pageToken: number | undefined
  while (true) {
    const page = await table.getRecordsByPage({ pageSize, pageToken, stringValue })
    for (const record of page.records) {
      if (ids.has(record.recordId)) throw new Error('分页读取时记录发生变化，请重新预览')
      ids.add(record.recordId)
      records.push(record)
    }
    if (!page.hasMore) return records
    if (page.pageToken == null || tokens.has(page.pageToken)) throw new Error('飞书未返回有效的下一页游标')
    pageToken = page.pageToken
    tokens.add(pageToken)
  }
}

export async function previewCopy(tableId: string, filterId: string, targetId: string, rules: Rule[]) {
  const table = await requireActiveTable(tableId)
  const fields = await loadFields(table)
  const filter = fields.find(({ id }) => id === filterId)
  const target = fields.find(({ id }) => id === targetId)
  if (!filter || !target || !supportsInput(target)) throw new Error('字段已变化，请刷新字段后重新选择')
  if (filter.id === target.id) throw new Error('请选择两个不同的字段')

  const records = await readRecords(table)
  let values: Map<string, IOpenCellValue> | undefined
  if (!supportsInput(filter)) {
    const display = await readRecords(table, true)
    const byId = new Map(display.map(({ recordId, fields }) => [recordId, fields[filterId]]))
    if (display.length !== records.length || records.some(({ recordId }) => !byId.has(recordId))) {
      throw new Error('两次分页读取的记录不一致，请重新预览')
    }
    values = byId
  }
  await requireActiveTable(tableId)
  return planCopy(records, fields, filter, target, rules, values)
}

export type Progress = {
  total: number
  succeeded: number
  failed: number
  unconfirmed: number
  error?: string
}

export async function writeCopies(
  tableId: string,
  copies: IRecordValue[],
  onProgress: (progress: Progress) => void,
) {
  const table = await requireActiveTable(tableId)
  const { isSync } = await table.getMeta()
  if (isSync) throw new Error('同步数据表无法新增记录')
  let progress: Progress = { total: copies.length, succeeded: 0, failed: 0, unconfirmed: 0 }
  onProgress(progress)
  for (let i = 0; i < copies.length; i += batchSize) {
    await requireActiveTable(tableId)
    const batch = copies.slice(i, i + batchSize)
    try {
      const ids = await table.addRecords(batch)
      if (!Array.isArray(ids)) throw new Error('飞书未返回新增记录 ID')
      const succeeded = new Set(ids.filter((id) => typeof id === 'string' && id.length > 0)).size
      if (succeeded > batch.length) throw new Error('飞书返回了超出本批数量的记录 ID')
      progress = {
        ...progress,
        succeeded: progress.succeeded + succeeded,
        failed: progress.failed + batch.length - succeeded,
      }
    } catch (error) {
      onProgress({ ...progress, unconfirmed: batch.length, error: errorMessage(error) })
      return
    }
    onProgress(progress)
  }
}
