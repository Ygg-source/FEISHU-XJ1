import assert from 'node:assert/strict'
import { test } from 'node:test'
import { bitable, FieldType, IOpenSegmentType } from '@lark-base-open/js-sdk'
import type { IFieldMeta, IRecord } from '@lark-base-open/js-sdk'
import { previewCopy, writeCopies } from '../src/base.ts'
import { parseExcel, planCopy } from '../src/copy.ts'

const meta = (id: string, type: FieldType, property: unknown = null) =>
  ({ id, name: id, type, property }) as IFieldMeta
const text = (text: string) => [{ type: IOpenSegmentType.Text as const, text }]

test('copies each exact match from the original records, preserving writable values only', () => {
  const station = meta('station', FieldType.SingleSelect, {
    options: [{ id: 's1', name: '自动拧紧' }, { id: 's2', name: '手动拧紧' }],
  })
  const number = meta('code', FieldType.Text)
  const fields = [
    station, number, meta('qty', FieldType.Number), meta('checked', FieldType.Checkbox),
    meta('people', FieldType.User), meta('auto', FieldType.AutoNumber), meta('formula', FieldType.Formula),
  ]
  const records: IRecord[] = ['PA40090', 'PA40090', 'PA40080', 'PA40090 '].map((code, index) => ({
    recordId: `rec${index}`,
    fields: {
      station: index === 2 ? { id: 's2', text: '手动拧紧' } : { id: 's1', text: '自动拧紧' },
      code: text(code),
      qty: index,
      checked: false,
      people: [{ id: 'u1', name: '测试人员' }],
      auto: '001',
      formula: 13,
    },
  }))
  const rules = parseExcel(
    '自动拧紧\tPA40090\tPA40010\r\n自动拧紧\tPA40090\tPA40020\r\n' +
    '手动拧紧\tPA40080\tPA40030\r\n自动拧紧\tPA40010\tPA40040\r\n',
  ).map((row, id) => ({ id, ...row }))
  const plan = planCopy(records, fields, station, number, rules)
  assert.equal(plan.matched, 3)
  assert.deepEqual([...plan.counts.values()], [2, 2, 1, 0])
  assert.deepEqual(plan.copies.map(({ sourceId, value }) => [sourceId, value.fields.code]), [
    ['rec0', text('PA40010')], ['rec1', text('PA40010')], ['rec0', text('PA40020')],
    ['rec1', text('PA40020')], ['rec2', text('PA40030')],
  ])
  assert.deepEqual(plan.copies[0].value.fields, {
    station: { id: 's1', text: '自动拧紧' },
    code: text('PA40010'), qty: 0, checked: false, people: [{ id: 'u1', name: '测试人员' }],
  })
  assert.deepEqual(records[0].fields.code, text('PA40090'))
})

test('handles Excel quoting and creates typed replacement values', () => {
  const rows = parseExcel('"甲""乙"\t0\t12.5\r\n"两\n行"\t1\t2\r\n')
  assert.deepEqual(rows, [
    { filter: '甲"乙', original: '0', replacement: '12.5' },
    { filter: '两\n行', original: '1', replacement: '2' },
  ])
  assert.throws(() => parseExcel('甲\t乙'), /三列完整规则/)
  const filter = meta('label', FieldType.Text)
  const target = meta('value', FieldType.Number)
  const records = [{ recordId: 'r', fields: { label: text('甲"乙'), value: 0 } }]
  const plan = planCopy(records, [filter, target], filter, target, [{ ...rows[0], id: 1 }])
  assert.equal(plan.copies[0].value.fields.value, 12.5)
})

test('follows the page cursor and stops submitting after an unconfirmed batch', async (t) => {
  const fields = [meta('station', FieldType.Text), meta('code', FieldType.Text)]
  const source = (recordId: string) => ({
    recordId, fields: { station: text('自动拧紧'), code: text('PA40090') },
  })
  const tokens: (number | undefined)[] = []
  const batches: number[] = []
  const table = {
    id: 'table',
    getMeta: async () => ({ isSync: false }),
    getFieldList: async () => fields.map((field) => ({ getMeta: async () => field })),
    getRecordsByPage: async ({ pageSize, pageToken }: { pageSize: number; pageToken?: number }) => {
      assert.equal(pageSize, 200)
      tokens.push(pageToken)
      return pageToken === undefined
        ? { records: [source('r1')], hasMore: true, pageToken: 7 }
        : { records: [source('r2')], hasMore: false }
    },
    addRecords: async (batch: unknown[]) => {
      batches.push(batch.length)
      if (batches.length === 2) throw new Error('SDK response timed out')
      return Array.from({ length: batch.length - 1 }, (_, index) => `saved${index}`)
    },
  }
  t.mock.method(bitable.base, 'getActiveTable', async () => table)
  const plan = await previewCopy('table', 'station', 'code', [
    { id: 1, filter: '自动拧紧', original: 'PA40090', replacement: 'PA40010' },
  ])
  assert.deepEqual(tokens, [undefined, 7])
  assert.equal(plan.copies.length, 2)
  const history: Parameters<Parameters<typeof writeCopies>[2]>[0][] = []
  await writeCopies('table', Array.from({ length: 402 }, () => plan.copies[0].value), (progress) => {
    history.push(progress)
  })
  assert.deepEqual(batches, [200, 200])
  assert.deepEqual(history.at(-1), {
    total: 402, succeeded: 199, failed: 1, unconfirmed: 200, error: 'SDK response timed out',
  })
})
