import { FieldType, IOpenSegmentType } from '@lark-base-open/js-sdk'
import type {
  IFieldMeta, IOpenCellValue, IOpenSegment, IOpenSingleSelect, IOpenUrlSegment,
  IRecord, IRecordValue,
} from '@lark-base-open/js-sdk'

export type Rule = {
  id: number
  filter: string
  original: string
  replacement: string
}

const textTypes = new Set<FieldType>([FieldType.Text, FieldType.Barcode])
const numberTypes = new Set<FieldType>([
  FieldType.Number, FieldType.Currency, FieldType.Progress, FieldType.Rating,
])
const writableTypes = new Set<FieldType>([
  ...textTypes, ...numberTypes, FieldType.Phone, FieldType.Email, FieldType.Url, FieldType.DateTime,
  FieldType.Checkbox, FieldType.SingleSelect, FieldType.MultiSelect, FieldType.User,
  FieldType.Attachment, FieldType.SingleLink, FieldType.DuplexLink, FieldType.Location,
  FieldType.GroupChat,
])

export function supportsInput(field: IFieldMeta) {
  return isWritable(field) && (
    textTypes.has(field.type) || numberTypes.has(field.type) ||
    field.type === FieldType.Phone || field.type === FieldType.Email || field.type === FieldType.Url ||
    field.type === FieldType.DateTime || field.type === FieldType.Checkbox ||
    field.type === FieldType.SingleSelect || field.type === FieldType.MultiSelect
  )
}

function isWritable(field: IFieldMeta) {
  return writableTypes.has(field.type) &&
    !(field.property && 'title' in field.property && 'color' in field.property)
}

function selection(field: IFieldMeta, name: string): IOpenSingleSelect {
  const options = field.property && 'options' in field.property ? field.property.options : []
  const option = options.find((item) => item.name === name)
  if (!option) throw new Error(`选项「${name}」不存在`)
  return { id: option.id, text: option.name }
}

function inputValue(field: IFieldMeta, text: string): IOpenCellValue {
  if (textTypes.has(field.type)) return [{ type: IOpenSegmentType.Text, text }]
  if (field.type === FieldType.Phone || field.type === FieldType.Email) return text
  if (numberTypes.has(field.type)) {
    const value = Number(text)
    if (!/^[+-]?(?:\d+\.?\d*|\.\d+)(?:e[+-]?\d+)?$/i.test(text) || !Number.isFinite(value)) {
      throw new Error('请输入有效数字')
    }
    if (field.type === FieldType.Progress && (value < 0 || value > 1)) {
      throw new Error('进度值必须介于 0 和 1 之间')
    }
    if (field.type === FieldType.Rating && field.property && 'rating' in field.property &&
        (!Number.isInteger(value) || value < field.property.min || value > field.property.max)) {
      throw new Error(`评分必须是 ${field.property.min} 到 ${field.property.max} 的整数`)
    }
    return value
  }
  switch (field.type) {
    case FieldType.Checkbox:
      if (text === 'true' || text === '1') return true
      if (text === 'false' || text === '0') return false
      throw new Error('复选框请输入 true、false、1 或 0')
    case FieldType.DateTime: {
      if (/^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}(?::\d{2}(?:\.\d{1,3})?)?(?:Z|[+-]\d{2}:\d{2})$/.test(text)) {
        const value = Date.parse(text)
        const day = Date.parse(`${text.slice(0, 10)}T00:00:00Z`)
        if (Number.isFinite(value) && Number.isFinite(day) && new Date(day).toISOString().slice(0, 10) === text.slice(0, 10)) {
          return value
        }
      }
      throw new Error('请输入带时区的 ISO 日期时间')
    }
    case FieldType.Url:
      if (!URL.canParse(text) || !/^https?:\/\/[^\s]+$/i.test(text)) throw new Error('请输入 HTTP 或 HTTPS 链接')
      return [{ type: IOpenSegmentType.Url, text, link: text }]
    case FieldType.SingleSelect:
      return selection(field, text)
    case FieldType.MultiSelect: {
      let names: unknown
      try {
        names = JSON.parse(text)
      } catch {
        throw new Error('多选值请使用 JSON 数组，例如 ["甲","乙"]')
      }
      if (!Array.isArray(names) || names.some((name) => typeof name !== 'string')) {
        throw new Error('多选值请使用 JSON 字符串数组')
      }
      return [...new Set<string>(names)].map((name) => selection(field, name))
    }
    default:
      throw new Error('此字段类型不支持在规则中输入')
  }
}

function valueKey(field: IFieldMeta, value: IOpenCellValue | undefined) {
  if (field.type === FieldType.MultiSelect) {
    return JSON.stringify(((value ?? []) as IOpenSingleSelect[]).map(({ id }) => id).sort())
  }
  if (value == null) return undefined
  if (textTypes.has(field.type)) {
    return typeof value === 'string' ? value : (value as IOpenSegment[]).map(({ text }) => text).join('')
  }
  if (field.type === FieldType.Url) {
    const links = value as IOpenUrlSegment[]
    return links.length === 1 ? links[0].link : undefined
  }
  if (field.type === FieldType.SingleSelect) return (value as IOpenSingleSelect).id
  return value
}

export function inputHint(field?: IFieldMeta) {
  switch (field?.type) {
    case FieldType.Checkbox: return '复选框用 true、false、1 或 0'
    case FieldType.SingleSelect: return '单选用已有选项名称'
    case FieldType.MultiSelect: return '多选用 JSON 数组，如 ["甲","乙"]'
    case FieldType.DateTime: return '日期用带时区的 ISO 时间，如 2026-12-03T08:00:00+08:00'
    case FieldType.Progress: return '进度用 0 到 1 的小数'
    default: return field && !supportsInput(field) ? '用飞书显示的完整值' : ''
  }
}

// Excel 会给含换行、制表符或引号的单元格加引号，并将内部引号写成双引号。
export function parseExcel(text: string) {
  const rows: string[][] = []
  let row: string[] = []
  let cell = ''
  let quoted = false
  let closed = false
  for (let i = 0; i < text.length; i++) {
    const char = text[i]
    if (quoted) {
      if (char === '"' && text[i + 1] === '"') {
        cell += '"'
        i++
      } else if (char === '"') {
        quoted = false
        closed = true
      } else {
        cell += char
      }
    } else if (char === '\t' || char === '\r' || char === '\n') {
      row.push(cell)
      cell = ''
      closed = false
      if (char !== '\t') {
        rows.push(row)
        row = []
        if (char === '\r' && text[i + 1] === '\n') i++
      }
    } else if (closed) {
      throw new Error('粘贴内容的引号格式有误')
    } else if (char === '"' && cell === '') {
      quoted = true
    } else {
      cell += char
    }
  }
  if (quoted) throw new Error('粘贴内容的引号未闭合')
  row.push(cell)
  rows.push(row)
  const populated = rows.filter((item) => item.some((value) => value !== ''))
  if (!populated.length || populated.some((item) => item.length !== 3 || item.includes(''))) {
    throw new Error('请复制三列完整规则，依次为筛选值、原值、新值')
  }
  return populated.map(([filter, original, replacement]) => ({ filter, original, replacement }))
}

export function planCopy(
  records: IRecord[],
  fields: IFieldMeta[],
  filter: IFieldMeta,
  target: IFieldMeta,
  rules: Rule[],
  displayValues?: Map<string, IOpenCellValue>,
) {
  const nativeFilter = supportsInput(filter)
  const writable = fields.filter(isWritable)
  const counts = new Map<number, number>()
  const matched = new Set<string>()
  const copies: { sourceId: string; value: IRecordValue }[] = []
  rules.forEach((rule, index) => {
    if (rule.filter === '' && rule.original === '' && rule.replacement === '') return
    try {
      if (rule.filter === '' || rule.original === '' || rule.replacement === '') {
        throw new Error('请填写全部三列')
      }
      const filterKey = nativeFilter ? valueKey(filter, inputValue(filter, rule.filter)) : rule.filter
      const originalKey = valueKey(target, inputValue(target, rule.original))
      const replacement = inputValue(target, rule.replacement)
      let count = 0
      for (const record of records) {
        const from = record.fields
        const candidate = nativeFilter ? valueKey(filter, from[filter.id]) : displayValues?.get(record.recordId)
        if (candidate !== filterKey || valueKey(target, from[target.id]) !== originalKey) continue
        const fields: IRecordValue['fields'] = {}
        for (const { id } of writable) {
          if (Object.hasOwn(from, id)) fields[id] = from[id]
        }
        fields[target.id] = replacement
        copies.push({ sourceId: record.recordId, value: { fields } })
        matched.add(record.recordId)
        count++
      }
      counts.set(rule.id, count)
    } catch (error) {
      throw new Error(`规则第 ${index + 1} 行：${error instanceof Error ? error.message : String(error)}`)
    }
  })
  if (!counts.size) throw new Error('请至少填写一条规则')
  return { counts, matched: matched.size, copies }
}

export type CopyPlan = ReturnType<typeof planCopy>
