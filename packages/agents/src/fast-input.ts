import {
  ToolParameterError,
  type WorkbookDescriptor,
} from '../../protocol/src/on-demand.js';

/** Only the model-facing copy is reduced; host scope and snapshot stay intact. */
export function compactPlanningContext(value: unknown): unknown {
  if (
    !value ||
    typeof value !== 'object' ||
    !('inline' in value) ||
    !Array.isArray(value.inline) ||
    Buffer.byteLength(JSON.stringify(value.inline)) <= 8192
  )
    return value;
  const { inline, ...metadata } = value as WorkbookDescriptor;
  const preview = inline!.flatMap((range) => {
    const first = {
      rangeId: range.rangeId,
      rowOffset: 0,
      values: range.values.slice(0, 2),
      complete: false,
    };
    if (range.values.length <= 2) return [first];
    const rowOffset = Math.max(2, range.values.length - 2);
    return [
      first,
      {
        rangeId: range.rangeId,
        rowOffset,
        values: range.values.slice(rowOffset),
        complete: false,
      },
    ];
  });
  return {
    ...metadata,
    ...(metadata.navigation
      ? { navigation: { ...metadata.navigation, selectionProvided: false } }
      : {}),
    preview: Buffer.byteLength(JSON.stringify(preview)) <= 8192 ? preview : [],
    note: '完整选区值保留在宿主，preview 仅为范围开头和末尾样例，rowOffset 为原范围内行偏移，不代表完整内容或重新定义范围尺寸。统计使用本地统计工具，其他数据按需 read_range。不得用样例推断未读取的值。',
  };
}

export const inputTableSchema = {
  type: 'object',
  properties: {
    format: { type: 'string', enum: ['csv', 'tsv', 'json'] },
    removePrefix: {
      type: 'string',
      description:
        'Exact instruction prefix, including spaces, to remove from the original message.',
    },
    removeSuffix: {
      type: 'string',
      description:
        'Exact instruction suffix, including spaces, to remove from the original message.',
    },
    columns: {
      type: 'array',
      items: { type: 'string' },
      description: 'Field order for JSON object records.',
    },
    numberColumns: {
      type: 'array',
      items: { type: 'integer', minimum: 0 },
      description: 'Explicit zero-based numeric columns. Never identifiers.',
    },
  },
  required: ['format'],
  additionalProperties: false,
};

function invalid(message: string): never {
  throw new ToolParameterError('inputTable', 'inputTable：' + message);
}

/** Strict quoted-field parsing preserves whitespace, leading zeros and embedded tabs. */
export function parseDelimited(text: string, delimiter: string): string[][] {
  if (text.startsWith('\uFEFF')) text = text.slice(1);
  const rows: string[][] = [];
  let row: string[] = [];
  let field = '';
  let quoted = false;
  let closed = false;
  for (let i = 0; i < text.length; i++) {
    const char = text[i]!;
    if (quoted) {
      if (char !== '"') field += char;
      else if (text[i + 1] === '"') {
        field += '"';
        i++;
      } else {
        quoted = false;
        closed = true;
      }
      continue;
    }
    if (char === delimiter || char === '\n' || char === '\r') {
      row.push(field);
      field = '';
      closed = false;
      if (char !== delimiter) {
        rows.push(row);
        row = [];
        if (char === '\r' && text[i + 1] === '\n') i++;
      }
    } else if (char === '"' && field === '' && !closed) quoted = true;
    else {
      if (closed || char === '"')
        invalid('引号位置无效，请核对输入格式及首尾指令边界。');
      field += char;
    }
  }
  if (quoted) invalid('引号未闭合。');
  if (field || row.length || closed) {
    row.push(field);
    rows.push(row);
  }
  return rows;
}

export function resolveInputTable(
  name: string,
  args: Record<string, unknown>,
  prompt: string,
): Record<string, unknown> {
  if (!Object.hasOwn(args, 'inputTable')) return args;
  if (
    ![
      'officebridge_insert_rows',
      'officebridge_insert_columns',
      'officebridge_propose_result_sheet',
    ].includes(name)
  )
    invalid('这个工具不支持输入表引用。');
  if (Object.hasOwn(args, 'values'))
    invalid('values 与 inputTable 只能提供一项。');
  const input = args.inputTable as Record<string, unknown>;
  if (
    !input ||
    typeof input !== 'object' ||
    Array.isArray(input) ||
    Object.keys(input).some(
      (key) => !Object.hasOwn(inputTableSchema.properties, key),
    )
  )
    invalid('字段无效。');
  let text = prompt;
  if (input.removePrefix !== undefined) {
    if (
      typeof input.removePrefix !== 'string' ||
      !input.removePrefix ||
      !text.startsWith(input.removePrefix)
    )
      invalid('removePrefix 必须精确匹配原消息开头。');
    text = text.slice(input.removePrefix.length);
  }
  if (input.removeSuffix !== undefined) {
    if (
      typeof input.removeSuffix !== 'string' ||
      !input.removeSuffix ||
      !text.endsWith(input.removeSuffix)
    )
      invalid('removeSuffix 必须精确匹配原消息结尾。');
    text = text.slice(0, -input.removeSuffix.length);
  }
  let rows: unknown;
  if (input.format === 'csv' || input.format === 'tsv') {
    if (input.columns !== undefined) invalid('columns 仅用于 JSON 对象记录。');
    rows = parseDelimited(text, input.format === 'csv' ? ',' : '\t');
  } else if (input.format === 'json') {
    try {
      rows = JSON.parse(text);
    } catch {
      invalid('JSON 格式无效。');
    }
    if (input.columns !== undefined) {
      const columns = input.columns;
      if (
        !Array.isArray(columns) ||
        !columns.length ||
        columns.some((key) => typeof key !== 'string') ||
        new Set(columns).size !== columns.length
      )
        invalid('columns 必须为不重复的字段名。');
      const records = Array.isArray(rows) ? rows : [rows];
      rows = records.map((record) => {
        if (
          !record ||
          typeof record !== 'object' ||
          Array.isArray(record) ||
          Object.keys(record).length !== columns.length ||
          columns.some((key) => !Object.hasOwn(record, key))
        )
          invalid('JSON 对象字段与 columns 不一致。');
        return columns.map((key) => (record as Record<string, unknown>)[key]);
      });
    }
  } else invalid('format 必须为 csv、tsv 或 json。');
  if (!Array.isArray(rows) || !rows.length || rows.length > 10000)
    invalid('必须包含有效的数据行。');
  const width = Array.isArray(rows[0]) ? rows[0].length : 0;
  if (!width || rows.length * width > 100000) invalid('列数或单元格数量无效。');
  for (const row of rows) {
    if (!Array.isArray(row) || row.length !== width)
      invalid('每行列数必须一致。');
    for (const value of row) {
      if (
        value !== null &&
        !['string', 'number', 'boolean'].includes(typeof value)
      )
        invalid('单元格只支持文本、数字、布尔值或 null。');
      if (
        typeof value === 'number' &&
        (!Number.isFinite(value) ||
          (Number.isInteger(value) && !Number.isSafeInteger(value)))
      )
        invalid('数字超出安全精度，长编号应使用字符串。');
    }
  }
  if (input.numberColumns !== undefined) {
    const columns = input.numberColumns;
    if (
      !Array.isArray(columns) ||
      columns.some(
        (column) => !Number.isInteger(column) || column < 0 || column >= width,
      ) ||
      new Set(columns).size !== columns.length
    )
      invalid('numberColumns 必须为范围内不重复的列偏移。');
    for (const row of rows)
      for (const column of columns) {
        const original = row[column];
        if (
          typeof original !== 'number' &&
          (typeof original !== 'string' ||
            !/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$/.test(original))
        )
          invalid('指定数字列包含非数值或空白，不能自动清洗转换。');
        const number = Number(original);
        if (
          !Number.isFinite(number) ||
          (Number.isInteger(number) && !Number.isSafeInteger(number))
        )
          invalid('指定数字列超出安全精度。');
        row[column] = number;
      }
  }
  const { inputTable: _input, ...resolved } = args;
  return { ...resolved, values: rows };
}
