import assert from 'node:assert/strict';
import test from 'node:test';
import { Worker } from 'node:worker_threads';
import { readFile } from 'node:fs/promises';
import { loadWpsHost } from './wps-fixture.js';
import { executeComputation } from '../packages/agents/src/execution.js';
import { DoubaoAdapter } from '../packages/agents/src/doubao.js';

const data = {
  Data: [
    ['Month', 'Amount'],
    ['June', '1.10'],
    ['June', '2.20'],
    ['July', '4.50'],
  ],
};
const chartArgs = {
  rangeId: 'r1',
  chartType: 'line',
  title: 'Bill',
  categoryColumn: 0,
  valueColumns: [1],
  aggregation: 'sum',
};
async function staged() {
  const m = await loadWpsHost(data);
  m.select(1, 1, 4, 2);
  const d = m.host.beginRead('context');
  const reply = m.host.executeQuery(
    d.snapshotId,
    'officebridge_create_chart',
    chartArgs,
  );
  return { m, d, reply };
}

test('the bundled execution worker computes and validates real chart plans on a different thread without host access', async () => {
  const { m, reply } = await staged();
  const bundle = await readFile(
    new URL(
      '../apps/wps-addin/.generated/execution-worker.js',
      import.meta.url,
    ),
    'utf8',
  );
  const worker = new Worker(
    'const {parentPort}=require("node:worker_threads");globalThis.postMessage=x=>parentPort.postMessage(x);parentPort.on("message",data=>globalThis.onmessage({data}));' +
      bundle,
    { eval: true },
  );
  try {
    const result = new Promise<any>((resolve, reject) => {
      worker.on('message', (m) => {
        if (m.type === 'result') resolve(m.result);
        else if (m.type === 'error') reject(new Error(m.message));
      });
      worker.on('error', reject);
    });
    assert.ok(worker.threadId > 0);
    worker.postMessage({
      operation: 'prepare',
      payload: { snapshot: reply.snapshot, plan: reply.plan },
    });
    const output = await result;
    assert.equal(output.valid, true);
    assert.deepEqual(output.summary.series[0].values, [3.3, 4.5]);
    assert.match(output.formulas[0], /3\.3,4\.5/);
    assert.equal(m.sheets[0].ChartObjects().Count, 0);
  } finally {
    await worker.terminate();
  }
});

test('all query computations share one pure dispatcher and staged edits survive separate worker jobs', async () => {
  const m = await loadWpsHost({
    Data: [
      ['Name', 'Amount'],
      [' a ', 10],
      ['b', 20],
    ],
  });
  m.select(1, 1, 3, 2);
  const operations: string[] = [];
  const compute = async (operation: string, payload: unknown) => {
    operations.push(operation);
    await Promise.resolve();
    return executeComputation(operation, m.clone(payload));
  };
  const d = await m.host.beginReadAsync('context', m.host.describe('context'), {
    compute,
  });
  await m.host.executeQueryAsync(
    d.snapshotId,
    'officebridge_inspect_range',
    { rangeId: 'r1' },
    { compute },
  );
  const stats = await m.host.executeQueryAsync(
    d.snapshotId,
    'officebridge_summarize_range',
    { rangeId: 'r1', columns: [1] },
    { compute },
  );
  assert.equal(stats.result.groups[0].columns[0].sum, 30);
  await m.host.executeQueryAsync(
    d.snapshotId,
    'officebridge_clean_range',
    { rangeId: 'r1' },
    { compute },
  );
  const second = await m.host.executeQueryAsync(
    d.snapshotId,
    'officebridge_propose_edits',
    { edits: [{ rangeId: 'r1', row: 2, column: 1, value: 50 }] },
    { compute },
  );
  assert.equal(second.plan.edits.length, 2);
  assert.ok(operations.includes('summary'));
  assert.ok(operations.includes('inspect'));
  assert.ok(operations.includes('tool'));
  assert.equal(m.sheets[0].Cells.Item(2, 1).Value2, ' a ');
  await m.host.applyAsync(second.plan, {
    prepare: async (snapshot: unknown, plan: unknown) =>
      executeComputation('prepare', { snapshot, plan }),
  });
  assert.equal(m.sheets[0].Cells.Item(2, 1).Value2, 'a');
  assert.equal(m.sheets[0].Cells.Item(3, 2).Value2, 50);
  await m.host.undoAsync();
  assert.equal(m.sheets[0].Cells.Item(2, 1).Value2, ' a ');
});

test('async range reads and structure baseline preparation yield, cancel without publishing, and release for a fresh task', async () => {
  const m = await loadWpsHost({
    Data: Array.from({ length: 2000 }, (_, i) => [i, i + 1]),
  });
  m.select(1, 1, 2000, 2);
  const controller = new AbortController();
  let heartbeats = 0;
  const timer = setInterval(() => {
    heartbeats++;
    controller.abort();
  }, 1);
  try {
    await assert.rejects(
      m.host.beginReadAsync('context', m.host.describe('context'), {
        signal: controller.signal,
      }),
      /停止/,
    );
  } finally {
    clearInterval(timer);
  }
  assert.ok(heartbeats > 0);
  m.select(1, 1);
  const d = await m.host.beginReadAsync('context', m.host.describe('context'));
  const stop = new AbortController();
  const compute = async (op: string, payload: any) => {
    if (op === 'snapshot') stop.abort();
    return executeComputation(op, m.clone(payload));
  };
  await assert.rejects(
    m.host.executeQueryAsync(
      d.snapshotId,
      'officebridge_insert_columns',
      { rangeId: 'r1', column: 0, count: 1 },
      { signal: stop.signal, compute },
    ),
    /停止/,
  );
  assert.equal(m.sheets[0].Cells.Item(1, 1).Value2, 0);
  await assert.rejects(
    m.host.executeQueryAsync(d.snapshotId, 'officebridge_read_range', {
      rangeId: 'r1',
    }),
    /失效/,
  );
});

test('chart staging/apply/undo never scan unrelated sheets or read source formats; later border changes are preserved', async () => {
  const m = await loadWpsHost({ ...data, Other: [[99]] });
  m.select(1, 1, 4, 2);
  const d = m.host.beginRead('context');
  const item = m.sheets[0].Cells.Item;
  m.sheets[0].Cells.Item = (r: number, c: number) =>
    new Proxy(item(r, c), {
      get(target, key) {
        if (
          [
            'Font',
            'Interior',
            'NumberFormat',
            'Borders',
            'RowHeight',
            'ColumnWidth',
          ].includes(String(key))
        )
          throw new Error('unnecessary format read');
        return Reflect.get(target, key);
      },
    });
  m.sheets[1].Cells.Item = () => {
    throw new Error('unrelated cell read');
  };
  const reply = m.host.executeQuery(
    d.snapshotId,
    'officebridge_create_chart',
    chartArgs,
  );
  await m.host.applyAsync(reply.plan);
  assert.equal(m.sheets[0].ChartObjects().Count, 1);
  assert.equal(m.host.queryMetrics().styleReads, 0);
  assert.ok(m.host.chartMetrics().yields > 0);
  m.host.undo();
  assert.equal(m.sheets[0].ChartObjects().Count, 0);
});

test('chart bulk verification uses matrix reads with a per-cell fallback and rejects same-result formula drift', async () => {
  const { m, reply } = await staged();
  let bulk = 0;
  const range = m.sheets[0].Range,
    item = m.sheets[0].Cells.Item;
  m.sheets[0].Range = (address: string) => {
    const target = range(address),
      match = /^([A-Z]+)(\d+):([A-Z]+)(\d+)$/.exec(address);
    if (!match) return target;
    const col = (s: string) =>
        [...s].reduce((v, c) => v * 26 + c.charCodeAt(0) - 64, 0),
      a = col(match[1]!),
      b = col(match[3]!);
    return Object.defineProperties(target, {
      Value2: {
        get() {
          bulk++;
          return Array.from({ length: +match[4]! - +match[2]! + 1 }, (_, r) =>
            Array.from(
              { length: b - a + 1 },
              (_, c) => item(+match[2]! + r, a + c).Value2,
            ),
          );
        },
      },
      HasFormula: {
        get() {
          return false;
        },
      },
    });
  };
  await m.host.applyAsync(reply.plan);
  assert.ok(bulk > 0);
  assert.ok(m.host.chartMetrics().bulkReads > 0);
  const n = await loadWpsHost({
    Data: [
      ['x', 'y'],
      [10, 1],
      [10, 2],
    ],
  });
  n.sheets[0].Cells.Item(2, 2).Formula = '=SUM(A2:A2)';
  n.select(1, 1, 3, 2);
  const d = n.host.beginRead('context');
  const { aggregation: _aggregation, ...rawChart } = chartArgs;
  const p = n.host.executeQuery(
    d.snapshotId,
    'officebridge_create_chart',
    rawChart,
  );
  n.sheets[0].Cells.Item(2, 2).Formula = '=SUM(A3:A3)';
  await assert.rejects(n.host.applyAsync(p.plan), /公式.*变化/);
  assert.equal(n.sheets[0].ChartObjects().Count, 0);
});

test('stop and edits between async checks and commit prevent chart creation; late-read references still protect application', async () => {
  for (const mode of ['stop', 'change', 'file']) {
    const { m, reply } = await staged();
    const controller = new AbortController();
    await assert.rejects(
      m.host.applyAsync(reply.plan, {
        signal: controller.signal,
        onProgress() {
          if (mode === 'stop') controller.abort();
          else if (mode === 'file') m.book.FullName = 'Other.xlsx';
          else m.sheets[0].Cells.Item(2, 2).Value2 = '999';
        },
      }),
      /停止|变化|切换/,
    );
    assert.equal(m.sheets[0].ChartObjects().Count, 0);
  }
  const m = await loadWpsHost({ ...data, Other: [[99]] });
  m.select(1, 1, 4, 2);
  const d = m.host.beginRead('context');
  const p = m.host.executeQuery(
    d.snapshotId,
    'officebridge_create_chart',
    chartArgs,
  );
  const r = m.host.executeQuery(d.snapshotId, 'officebridge_resolve_range', {
    target: 'sheet',
    sheetName: 'Other',
  });
  m.host.executeQuery(d.snapshotId, 'officebridge_read_range', {
    rangeId: r.result.rangeId,
  });
  m.sheets[1].Cells.Item(1, 1).Value2 = 100;
  await assert.rejects(m.host.applyAsync(p.plan), /变化/);
  assert.equal(m.sheets[0].ChartObjects().Count, 0);
});

test('async chart commits restore redraw settings after success and configuration failure without leaking new charts', async () => {
  for (const fail of [false, true])
    for (const updating of [false, true]) {
      const { m, reply } = await staged();
      m.app.ScreenUpdating = updating;
      m.sheets[0].failNextSeries = fail;
      if (fail) await assert.rejects(m.host.applyAsync(reply.plan), /已恢复/);
      else await m.host.applyAsync(reply.plan);
      assert.equal(m.app.ScreenUpdating, updating);
      assert.equal(m.sheets[0].ChartObjects().Count, fail ? 0 : 1);
    }
});

test('stopping a queued recovery preserves the applied chart and its recovery record', async () => {
  const { m, reply } = await staged();
  await m.host.applyAsync(reply.plan);
  const stop = new AbortController();
  stop.abort();
  await assert.rejects(m.host.undoAsync({ signal: stop.signal }), /停止/);
  assert.equal(m.sheets[0].ChartObjects().Count, 1);
  assert.equal(m.host.canUndo(), true);
});

test('row application reports phase timings without weakening apply and restore checks', async () => {
  const m = await loadWpsHost({ Data: [['name'], ['old']] });
  m.select(1, 1, 2, 1);
  const d = m.host.beginRead('context');
  const reply = m.host.executeQuery(d.snapshotId, 'officebridge_insert_rows', {
    rangeId: d.ranges[0].id,
    row: 2,
    count: 1,
    values: [['new']],
  });
  let timing: any;
  await m.host.applyAsync(reply.plan, {
    onTiming: (value: any) => {
      timing = value;
    },
  });
  for (const key of [
    'prepareMs',
    'precheckMs',
    'sourceCheckMs',
    'baselineCheckMs',
    'nativeWriteAndVerifyMs',
    'recoveryCaptureMs',
    'totalMs',
  ])
    assert.ok(Number.isFinite(timing[key]) && timing[key] >= 0);
  assert.equal(m.sheets[0].Cells.Item(3, 1).Value2, 'new');
  m.host.undo();
  assert.equal(m.sheets[0].Cells.Item(2, 1).Value2, 'old');
});

function enableMatrixHost(m: Awaited<ReturnType<typeof loadWpsHost>>) {
  const sheet = m.sheets[0],
    originalItem = sheet.Cells.Item,
    originalRange = sheet.Range;
  let formatReads = 0;
  const seen = new WeakSet<object>();
  sheet.Cells.Item = (r: number, c: number) => {
    const cell = originalItem(r, c);
    if (!seen.has(cell)) {
      seen.add(cell);
      cell.Font = new Proxy(cell.Font, {
        get(target, key) {
          if (key === 'Name') formatReads++;
          return Reflect.get(target, key);
        },
      });
    }
    return cell;
  };
  const matrix = (range: any) => {
    if (!range?.Rows || !range?.Columns || !range.Row || !range.Column)
      return range;
    Object.defineProperty(range, 'HasFormula', {
      configurable: true,
      get() {
        for (let r = 0; r < range.Rows.Count; r++)
          for (let c = 0; c < range.Columns.Count; c++)
            if (originalItem(range.Row + r, range.Column + c).HasFormula)
              return true;
        return false;
      },
    });
    Object.defineProperty(range, 'Value2', {
      configurable: true,
      get() {
        return Array.from({ length: range.Rows.Count }, (_, r) =>
          Array.from(
            { length: range.Columns.Count },
            (_, c) => originalItem(range.Row + r, range.Column + c).Value2,
          ),
        );
      },
    });
    return range;
  };
  const proxy = new Proxy(sheet, {
    get(target, key) {
      if (key === 'UsedRange') return matrix(target.UsedRange);
      if (key === 'Range')
        return (address: string) => matrix(originalRange(address));
      return Reflect.get(target, key);
    },
  });
  const get = m.book.Worksheets.Item;
  m.book.Worksheets.Item = (value: any) => {
    const result = get(value);
    return result === sheet ? proxy : result;
  };
  m.app.ActiveSheet = proxy;
  return {
    reset() {
      formatReads = 0;
    },
    reads() {
      return formatReads;
    },
  };
}

test('a 160 by 39 table appends the selected record with one compact confirmation and verifies the pinned source', async () => {
  const rows = Array.from({ length: 160 }, (_, r) =>
    Array.from({ length: 39 }, (_, c) =>
      r === 0 ? `Column ${c + 1}` : `row ${r} col ${c} ${'x'.repeat(32)}`,
    ),
  );
  rows[159]![0] = '00123456789012345\t';
  const m = await loadWpsHost({ Data: rows });
  enableMatrixHost(m);
  m.sheets[0].Cells.Item(160, 1).CurrentRegion = m.sheets[0].Range('A1:AM160');
  m.select(160, 1, 1, 39);
  const start = () => m.clone(m.host.beginRead('context'));
  const original = start();
  const region = m.host.executeQuery(
    original.snapshotId,
    'officebridge_resolve_range',
    { target: 'region' },
  ).range;
  assert.equal(region.address, 'A1:AM160');
  assert.throws(
    () =>
      m.host.executeQuery(original.snapshotId, 'officebridge_read_range', {
        rangeId: region.id,
        fields: ['values', 'formulas', 'styles'],
      }),
    /本轮读取内容超过 512 KB/,
  );

  let sends = 0;
  let changeDuringReply: 'source' | 'boundary' | undefined;
  const adapter = new DoubaoAdapter({
    fastPlanning: true,
    connect: async () => ({
      conversationId: undefined,
      async send(text) {
        sends++;
        const frame = JSON.parse(text);
        assert.equal(frame.requirement, '在末尾追加一条相同记录');
        assert.deepEqual(frame.ranges.inline[0].values, [rows[159]]);
        const range = frame.tableContext.range;
        assert.equal(frame.tableContext.header.values.length, 39);
        assert.equal(frame.tableContext.sample.values.length, 39);
        assert.deepEqual(frame.appendCandidate, {
          source: {
            rangeId: frame.ranges.inline[0].rangeId,
            address: 'A160:AM160',
          },
          target: {
            rangeId: range.id,
            sheetName: 'Data',
            insertAtRow: 161,
            columnCount: 39,
          },
        });
        assert.equal(frame.tools.length, 5);
        const insert = frame.tools.find(
          (tool: { name: string }) => tool.name === 'officebridge_insert_rows',
        );
        assert.equal(insert.inputSchema.properties.confirmAppend.const, true);
        if (changeDuringReply === 'source')
          m.sheets[0].Cells.Item(160, 1).Value2 = 'changed after send';
        if (changeDuringReply === 'boundary') {
          m.sheets[0].Cells.Item(161, 1).Value2 = 'new tail after send';
          m.sheets[0].Cells.Item(160, 1).CurrentRegion =
            m.sheets[0].Range('A1:AM161');
        }
        return {
          conversationId: '7111111111111',
          runId: String(8111111111110 + sends),
          text: JSON.stringify({
            protocol: 'officebridge/1',
            requestId: frame.requestId,
            type: 'tools',
            finish: true,
            calls: [
              {
                name: 'officebridge_insert_rows',
                arguments: { confirmAppend: true },
              },
            ],
          }),
        };
      },
      async cancel() {
        return true;
      },
      close() {},
    }),
  });
  try {
    const { id } = await adapter.openConversation(
      undefined,
      undefined,
      undefined,
      'data-entry',
    );
    const run = async (snapshot: ReturnType<typeof start>) => {
      const events = [];
      for await (const event of adapter.run({
        requestId: 'confirmed-append',
        prompt: '在末尾追加一条相同记录',
        workbook: snapshot,
        conversationId: id,
        signal: new AbortController().signal,
        hostTool: async (name, args) => {
          try {
            return m.clone(
              await m.host.executeQueryAsync(snapshot.snapshotId, name, args),
            );
          } catch (error) {
            throw new Error((error as Error).message);
          }
        },
      }))
        events.push(event);
      return events;
    };
    const events = await run(start());
    assert.equal(sends, 1);
    assert.equal(
      events.at(-1)?.type,
      'complete',
      JSON.stringify(events.filter((e) => e.type === 'error')),
    );
    const proposal = events.find((event) => event.type === 'proposal');
    assert.ok(proposal?.type === 'proposal' && proposal.snapshot);
    assert.deepEqual(
      proposal.snapshot.ranges.map((r) => r.address),
      ['A160:AM160'],
    );
    assert.equal(m.sheets[0].Cells.Item(161, 1).Value2, null);
    const result = await m.host.applyAsync(proposal.plan);
    assert.equal(result.rowChanges[0].row, 161);
    for (let col = 1; col <= 39; col++)
      assert.equal(
        m.sheets[0].Cells.Item(161, col).Value2,
        rows[159]![col - 1],
      );
    m.host.undo();
    assert.equal(m.sheets[0].Cells.Item(161, 1).Value2, null);
    assert.equal(m.sheets[0].Cells.Item(160, 1).Value2, rows[159]![0]);
    changeDuringReply = 'source';
    m.sheets[0].Cells.Item(160, 1).CurrentRegion =
      m.sheets[0].Range('A1:AM160');
    const stale = await run(start());
    assert.ok(
      stale.some(
        (event) => event.type === 'error' && /变化|变动/.test(event.message),
      ),
      JSON.stringify(stale.filter((event) => event.type === 'error')),
    );
    assert.ok(stale.every((event) => event.type !== 'proposal'));
    assert.equal(m.sheets[0].Cells.Item(161, 1).Value2, null);
    m.sheets[0].Cells.Item(160, 1).Value2 = rows[159]![0];
    changeDuringReply = 'boundary';
    const moved = await run(start());
    assert.ok(
      moved.some(
        (event) =>
          event.type === 'error' && /连续区域已变化/.test(event.message),
      ),
    );
    assert.ok(moved.every((event) => event.type !== 'proposal'));
    assert.equal(m.sheets[0].Cells.Item(161, 1).Value2, 'new tail after send');
  } finally {
    adapter.dispose();
  }
});

test('data entry appends a duplicate paste locally and passes explicit edits to the same model conversation', async () => {
  const record = ['  Invoice', '00123456789012345\t', 12.48, ''];
  const m = await loadWpsHost({
    Data: [['Type', 'Reference', 'Amount', 'Note'], record],
  });
  enableMatrixHost(m);
  m.sheets[0].Cells.Item(2, 2).CurrentRegion = m.sheets[0].Range('A1:D2');
  m.select(2, 2, 1, 1);
  const modelCalls: { requirement: string; instructions: string }[] = [];
  const adapter = new DoubaoAdapter({
    fastPlanning: true,
    connect: async () => ({
      conversationId: undefined,
      async send(text) {
        const frame = JSON.parse(text);
        modelCalls.push(frame);
        return {
          conversationId: '7111111111111',
          runId: '8111111111111',
          text: JSON.stringify({
            protocol: 'officebridge/1',
            requestId: frame.requestId,
            type: 'final',
            text: '已识别修改指令。',
          }),
        };
      },
      async cancel() {
        return true;
      },
      close() {},
    }),
  });
  try {
    const { id } = await adapter.openConversation(
      undefined,
      undefined,
      undefined,
      'data-entry',
    );
    const run = async (prompt: string) => {
      const snapshot = m.clone(m.host.beginRead('context'));
      const events = [];
      for await (const event of adapter.run({
        requestId: 'default-append',
        prompt,
        workbook: snapshot,
        conversationId: id,
        signal: new AbortController().signal,
        hostTool: async (name, args) =>
          m.clone(
            await m.host.executeQueryAsync(snapshot.snapshotId, name, args),
          ),
      }))
        events.push(event);
      return events;
    };
    const events = await run('  Invoice\t"00123456789012345\t"\t12.48\t');
    assert.equal(modelCalls.length, 0);
    assert.equal(events.at(-1)?.type, 'complete', JSON.stringify(events));
    assert.ok(
      events.some((e) => e.type === 'timing' && e.phase === 'local_data_entry'),
    );
    const proposal = events.find((event) => event.type === 'proposal');
    assert.ok(proposal?.type === 'proposal');
    assert.deepEqual(m.clone(proposal.plan.rowChanges?.[0]?.values), [record]);
    assert.equal(m.sheets[0].Cells.Item(3, 1).Value2, null);
    const result = await m.host.applyAsync(proposal.plan);
    assert.equal(result.rowChanges[0].row, 3);
    for (let column = 1; column <= 3; column++) {
      assert.equal(
        m.sheets[0].Cells.Item(2, column).Value2,
        record[column - 1],
      );
      assert.equal(
        m.sheets[0].Cells.Item(3, column).Value2,
        record[column - 1],
      );
    }
    m.host.undo();
    assert.equal(m.sheets[0].Cells.Item(3, 1).Value2, null);
    const revised = await run('把选中的编号改成 002。');
    assert.equal(revised.at(-1)?.type, 'complete', JSON.stringify(revised));
    assert.equal(modelCalls.length, 1);
    assert.equal(modelCalls[0]?.requirement, '把选中的编号改成 002。');
    assert.match(
      modelCalls[0]!.instructions,
      /默认按当前表的列结构追加到表尾，允许重复/,
    );
    assert.match(modelCalls[0]!.instructions, /明确要求修改、查重或指定位置/);
  } finally {
    adapter.dispose();
  }
});

test('plain tail append avoids full-sheet extra-format scans and preserves untouched formatting on undo', async () => {
  const m = await loadWpsHost({
    Data: [
      ['name', 'amount'],
      ...Array.from({ length: 155 }, () => ['old', 1]),
    ],
  });
  const meter = enableMatrixHost(m);
  m.select(1, 1, 156, 2);
  const d = m.host.beginRead('context');
  const reply = m.host.executeQuery(d.snapshotId, 'officebridge_insert_rows', {
    rangeId: d.ranges[0].id,
    row: 156,
    count: 1,
    values: [['new', 2]],
  });
  meter.reset();
  await m.host.applyAsync(reply.plan);
  assert.ok(
    meter.reads() < 30,
    'extra formatting must be read only for the affected tail rows',
  );
  assert.equal(m.sheets[0].Cells.Item(157, 1).Value2, 'new');
  m.sheets[0].Cells.Item(3, 1).Font.Italic = true;
  m.host.undo();
  assert.equal(m.sheets[0].Cells.Item(3, 1).Font.Italic, true);
  assert.equal(m.sheets[0].Cells.Item(156, 1).Value2, 'old');
  assert.equal(m.sheets[0].Cells.Item(157, 1).Value2, null);
});

test('plain append still rejects later source values, formulas and inserted-row formatting changes', async () => {
  for (const change of ['value', 'formula', 'tail-style']) {
    const m = await loadWpsHost({ Data: [['name'], ['old']] });
    enableMatrixHost(m);
    m.select(1, 1, 2, 1);
    const d = m.host.beginRead('context');
    const reply = m.host.executeQuery(
      d.snapshotId,
      'officebridge_insert_rows',
      { rangeId: d.ranges[0].id, row: 2, count: 1, values: [['new']] },
    );
    if (change === 'value') {
      m.sheets[0].Cells.Item(2, 1).Value2 = 'changed';
      assert.throws(() => m.host.apply(reply.plan));
    } else if (change === 'formula') {
      m.sheets[0].Cells.Item(2, 1).Formula = '=1+1';
      assert.throws(() => m.host.apply(reply.plan));
    } else {
      m.host.apply(reply.plan);
      m.sheets[0].Cells.Item(3, 1).Font.Italic = true;
      assert.throws(() => m.host.undo());
      assert.equal(m.sheets[0].Cells.Item(3, 1).Value2, 'new');
    }
  }
});

test('plain append failures restore the source or explicitly disable uncertain recovery', async () => {
  for (const failure of [
    'failNextCellWrite',
    'failNextRowOperation',
    'failRowAfterMutation',
  ]) {
    const m = await loadWpsHost({ Data: [['name'], ['old']] });
    enableMatrixHost(m);
    m.select(1, 1, 2, 1);
    const d = m.host.beginRead('context');
    const reply = m.host.executeQuery(
      d.snapshotId,
      'officebridge_insert_rows',
      { rangeId: d.ranges[0].id, row: 2, count: 1, values: [['new']] },
    );
    m.sheets[0][failure] = true;
    assert.throws(
      () => m.host.apply(reply.plan),
      failure === 'failNextCellWrite' ? /已恢复/ : /无法确认/,
    );
    assert.equal(m.sheets[0].Cells.Item(2, 1).Value2, 'old');
    assert.equal(m.host.canUndo(), false);
  }
});

test('formula workbooks and middle-row insertions retain the full structural validation path', async () => {
  for (const formula of [false, true]) {
    const m = await loadWpsHost({ Data: [['name'], ['old']] });
    enableMatrixHost(m);
    if (formula) m.sheets[0].Cells.Item(2, 1).Formula = '=1+1';
    m.select(1, 1, 2, 1);
    const d = m.host.beginRead('context');
    const reply = m.host.executeQuery(
      d.snapshotId,
      'officebridge_insert_rows',
      {
        rangeId: d.ranges[0].id,
        row: formula ? 2 : 1,
        count: 1,
        values: [['new']],
      },
    );
    let timing: any;
    await m.host.applyAsync(reply.plan, { onTiming: (x: any) => (timing = x) });
    assert.equal(timing.appendOnly, false);
    m.host.undo();
    if (formula) assert.equal(m.sheets[0].Cells.Item(2, 1).Formula, '=1+1');
    else assert.equal(m.sheets[0].Cells.Item(2, 1).Value2, 'old');
  }
});
