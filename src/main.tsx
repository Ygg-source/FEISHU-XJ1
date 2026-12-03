import { useCallback, useEffect, useRef, useState } from 'react'
import type { ClipboardEvent } from 'react'
import { createRoot } from 'react-dom/client'
import { errorMessage, loadTable, previewCopy, switchTable, watchTable, writeCopies } from './base.ts'
import type { Progress } from './base.ts'
import { inputHint, parseExcel, supportsInput } from './copy.ts'
import type { CopyPlan, Rule } from './copy.ts'
import './styles.css'

type Context = Awaited<ReturnType<typeof loadTable>>
const columns = [
  ['filter', '筛选值'],
  ['original', '原值'],
  ['replacement', '新值'],
] as const

let nextRuleId = 0
function newRule(values = { filter: '', original: '', replacement: '' }): Rule {
  return { id: ++nextRuleId, ...values }
}

function App() {
  const embedded = window.parent !== window
  const [context, setContext] = useState<Context>()
  const tableRef = useRef<string>(undefined)
  const [hostTableId, setHostTableId] = useState<string | null>()
  const [filterId, setFilterId] = useState('')
  const [targetId, setTargetId] = useState('')
  const [rules, setRules] = useState(() => [newRule()])
  const [plan, setPlan] = useState<CopyPlan>()
  const [progress, setProgress] = useState<Progress>()
  const [busy, setBusy] = useState('')
  const locked = useRef(false)
  const [error, setError] = useState('')
  const [notice, setNotice] = useState('')

  const invalidate = useCallback(() => {
    setPlan(undefined)
    setError('')
    setNotice('')
  }, [])

  const run = useCallback(async (label: string, action: () => Promise<void>) => {
    if (locked.current) return
    locked.current = true
    setBusy(label)
    try {
      await action()
    } catch (error) {
      setError(errorMessage(error))
    } finally {
      locked.current = false
      setBusy('')
    }
  }, [])

  const refresh = useCallback((id?: string) => run('正在读取数据表和字段…', async () => {
    invalidate()
    const next = await (id ? switchTable(id) : loadTable())
    if (tableRef.current !== next.table.id) {
      setFilterId('')
      setTargetId('')
      setProgress(undefined)
    }
    tableRef.current = next.table.id
    setHostTableId(next.table.id)
    setContext(next)
  }), [invalidate, run])

  useEffect(() => {
    if (!embedded) return
    void refresh()
    return watchTable((id) => {
      setHostTableId(id)
      if (id && id !== tableRef.current && !locked.current) void refresh()
    })
  }, [embedded, refresh])

  const filter = context?.fields.find(({ id }) => id === filterId)
  const target = context?.fields.find(({ id }) => id === targetId)
  const tableMeta = context?.tables.find(({ id }) => id === context.table.id)
  const tableChanged = Boolean(context && hostTableId !== context.table.id)
  const canPreview = Boolean(context && !tableChanged && filter && target && filterId !== targetId && !tableMeta?.isSync)

  function paste(event: ClipboardEvent<HTMLTextAreaElement>, index: number) {
    const plain = event.clipboardData.getData('text/plain')
    if (!plain.includes('\t') && !/\r|\n/.test(plain.trimEnd())) return
    event.preventDefault()
    try {
      const imported = parseExcel(plain).map(newRule)
      invalidate()
      setRules((current) => {
        const row = current[index]
        const blank = columns.every(([key]) => row[key] === '')
        return [...current.slice(0, index), ...imported, ...current.slice(index + Number(blank))]
      })
      setNotice(`已粘贴 ${imported.length} 条规则`)
    } catch (error) {
      setError(errorMessage(error))
    }
  }

  function preview() {
    if (!context || !canPreview) return
    void run('正在分页读取并匹配记录…', async () => {
      invalidate()
      setPlan(await previewCopy(context.table.id, filterId, targetId, rules))
    })
  }

  function execute() {
    if (!context || !canPreview || !plan?.copies.length) return
    void run('正在重新读取执行前的记录…', async () => {
      invalidate()
      setProgress(undefined)
      const fresh = await previewCopy(context.table.id, filterId, targetId, rules)
      if (JSON.stringify(fresh.copies) !== JSON.stringify(plan.copies)) {
        setPlan(fresh)
        setNotice('匹配来源或复制内容已变化，已更新预览。请核对后再次执行。')
        return
      }
      setBusy('正在批量新增记录…')
      await writeCopies(context.table.id, fresh.copies.map(({ value }) => value), setProgress)
    })
  }

  const done = progress ? progress.succeeded + progress.failed : 0

  return (
    <main>
      <header>
        <h1>批量复制记录</h1>
        <p>按规则匹配模板，替换字段后新增到当前数据表。</p>
      </header>

      <fieldset disabled={Boolean(busy) || !embedded} className="panel">
        <legend>数据表和字段</legend>
        <div className="table-picker">
          <label>当前数据表
            <select value={context?.table.id ?? ''} onChange={(event) => void refresh(event.target.value)}>
              {!context && <option value="">未读取数据表</option>}
              {context?.tables.map(({ id, name }) => <option key={id} value={id}>{name}</option>)}
            </select>
          </label>
          <button type="button" onClick={() => void refresh()}>刷新</button>
        </div>
        <div className="field-picker">
          <label>筛选字段
            <select value={filterId} onChange={(event) => { setFilterId(event.target.value); invalidate() }}>
              <option value="">请选择</option>
              {context?.fields.map(({ id, name }) => <option key={id} value={id} disabled={id === targetId}>{name}</option>)}
            </select>
          </label>
          <label>复制及替换字段
            <select value={targetId} onChange={(event) => { setTargetId(event.target.value); invalidate() }}>
              <option value="">请选择</option>
              {context?.fields.filter(supportsInput).map(({ id, name }) =>
                <option key={id} value={id} disabled={id === filterId}>{name}</option>)}
            </select>
          </label>
        </div>
        {!embedded && <p className="hint">请在飞书多维表格的插件边栏打开此页面，以连接数据表。</p>}
        {tableChanged && <p className="hint">飞书已切换数据表，请刷新后继续。</p>}
        {tableMeta?.isSync && <p className="hint">当前是同步数据表，无法新增记录。</p>}
      </fieldset>

      <fieldset disabled={Boolean(busy)} className="panel">
        <legend>复制规则</legend>
        <p className="hint">从 Excel 复制「筛选值、原值、新值」三列，在任意规则格粘贴。</p>
        {inputHint(filter) && <p className="hint">筛选值 · {inputHint(filter)}</p>}
        {inputHint(target) && <p className="hint">原值与新值 · {inputHint(target)}</p>}
        <table>
          <colgroup><col /><col /><col /><col className="row-count" /><col className="row-action" /></colgroup>
          <thead><tr>
            {columns.map(([key, label]) => <th key={key} scope="col">{label}</th>)}
            <th scope="col" className="center">命中</th>
            <th scope="col"><span className="sr-only">操作</span></th>
          </tr></thead>
          <tbody>
            {rules.map((rule, index) => (
              <tr key={rule.id}>
                {columns.map(([key, label]) => (
                  <td key={key}>
                    <textarea rows={1} spellCheck={false} aria-label={`第 ${index + 1} 行${label}`}
                      value={rule[key]} onPaste={(event) => paste(event, index)}
                      onChange={(event) => {
                        const value = event.target.value
                        invalidate()
                        setRules((current) => current.map((item) => item.id === rule.id ? { ...item, [key]: value } : item))
                      }} />
                  </td>
                ))}
                <td className="center">{plan?.counts.get(rule.id) ?? '—'}</td>
                <td className="center">
                  <button type="button" className="remove" aria-label={`删除第 ${index + 1} 条规则`} onClick={() => {
                    invalidate()
                    setRules((current) => current.length === 1 ? [newRule()] : current.filter(({ id }) => id !== rule.id))
                  }}>×</button>
                </td>
              </tr>
            ))}
          </tbody>
        </table>
        <button type="button" className="add" onClick={() => {
          invalidate()
          setRules((current) => [...current, newRule()])
        }}>＋ 新增规则</button>
      </fieldset>

      <section className="panel execution" aria-label="预览与执行">
        <dl className="totals">
          <div><dt>匹配记录</dt><dd>{plan?.matched ?? '—'}</dd></div>
          <div><dt>预计新增</dt><dd>{plan?.copies.length ?? '—'}</dd></div>
        </dl>
        <div className="actions">
          <button type="button" disabled={!canPreview || Boolean(busy)} onClick={preview}>预览匹配</button>
          <button type="button" className="primary" disabled={!canPreview || Boolean(busy) || !plan?.copies.length}
            onClick={execute}>执行复制</button>
        </div>

        <div role="status">
          {busy && <p className="hint">{busy}</p>}
          {notice && <p className="hint">{notice}</p>}
          {plan?.copies.length === 0 && <p className="hint">当前规则没有匹配记录。</p>}
          {progress && (
            <div className="progress">
              <progress aria-label="新增进度" value={done} max={progress.total} />
              <p>已确认 {done} / {progress.total} · 成功 {progress.succeeded} · 失败 {progress.failed}</p>
              {progress.unconfirmed > 0 && <p>结果待核对 {progress.unconfirmed} 条，请先在表中核对该批再继续。</p>}
              {!busy && done + progress.unconfirmed < progress.total &&
                <p>未提交 {progress.total - done - progress.unconfirmed} 条</p>}
            </div>
          )}
        </div>
        {(error || progress?.error) && <p className="error" role="alert">{error || progress?.error}</p>}
      </section>
    </main>
  )
}

createRoot(document.getElementById('root')!).render(<App />)
