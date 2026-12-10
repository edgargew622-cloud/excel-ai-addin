import test from "node:test";
import assert from "node:assert/strict";
import {
  executeConditionalFormatPlan,
  executeCreateTablePlan,
  executeFreezePanesPlan,
  prepareConditionalFormatPlan,
  prepareCreateTablePlan,
  prepareFreezePanesPlan
} from "./sheetFormatPlans";
import { PLANNED_TOOLS } from "./plans";
import { clear as clearUndo, depth as undoDepth, setUndoMonitorReady, undoLast } from "./undo";

const letter = (index: number) => String.fromCharCode(64 + index);

/**
 * Лист «Сотрудники»: шапка и шесть строк, как в format-smoke.xlsx. Макет
 * хранит закрепление, правила условного форматирования и таблицы честно,
 * а режимы порчи показывают случаи, когда Excel сделал не то, что просили.
 */
function staffSheet(options: {
  headers?: unknown[];
  fillIgnored?: boolean;
  existingTable?: string;
  freezeIgnored?: boolean;
  /** Ручное оформление, оставшееся с прошлых проверок. */
  headerFill?: string;
  insideBorder?: string;
  /**
   * Свойства правила, которые Excel «не принял» (S3.2): fill, font, bold,
   * operator, formula1, text, min, mid, max, bar, range.
   */
  ignore?: string[];
  /** Сводная на листе: её область, например "H1:I5" (10.9). */
  pivotAt?: string;
} = {}) {
  const headers = options.headers ?? ["ФИО", "Должность", "Отдел", "Оклад", "Комментарий"];
  const grid: unknown[][] = [
    headers,
    ["Иванов Иван", "Ведущий специалист", "Продажи", 185000, "Перевод"],
    ["Петрова Анна", "Бухгалтер", "Финансы", 95000, "—"],
    ["Сидоров Пётр", "Руководитель", "Развитие", 240000, "Испытательный срок"],
    ["Кузнецова Мария", "Аналитик", "Финансы", 120000, "—"],
    ["Смирнов Олег", "Инженер", "Производство", 110000, "Отпуск"],
    ["Попова Елена", "Юрист", "Правовой", 150000, "—"]
  ];
  const freeze = { rows: 0, columns: 0 };
  const rules: any[] = [];
  const tables: any[] = [];
  let nextRule = 1;

  if (options.existingTable) {
    tables.push({
      name: "Старая",
      getRange: () => ({ address: `Сотрудники!${options.existingTable}`, load: () => undefined })
    });
  }

  function makeRange(address: string): any {
    const match = /^([A-Z])(\d+):([A-Z])(\d+)$/.exec(address)!;
    const columnIndex = match[1].charCodeAt(0) - 65;
    const rowIndex = Number(match[2]) - 1;
    const columnCount = match[3].charCodeAt(0) - 65 - columnIndex + 1;
    const rowCount = Number(match[4]) - rowIndex;
    const slice = () => Array.from({ length: rowCount }, (_, r) =>
      Array.from({ length: columnCount }, (_, c) => grid[rowIndex + r]?.[columnIndex + c] ?? ""));
    return {
      address: `Сотрудники!${address}`,
      rowIndex,
      columnIndex,
      rowCount,
      columnCount,
      load: () => undefined,
      get values() { return slice(); },
      get formulas() { return slice(); },
      format: {
        protection: { locked: false, load: () => undefined },
        fill: { color: "#FFFFFF", load: () => undefined },
        borders: { getItem: () => ({ style: options.insideBorder ?? "None", load: () => undefined }) }
      },
      getRow: () => ({ format: { fill: { color: options.headerFill ?? "#FFFFFF", load: () => undefined } } }),
      getOffsetRange: () => ({
        getResizedRange: () => ({ format: { fill: { color: "#FFFFFF", load: () => undefined } } })
      }),
      conditionalFormats: {
        get items() { return rules; },
        load: () => undefined,
        add: (type: string) => {
          const rule = makeRule(type, address);
          rules.push(rule);
          return rule;
        },
        getItem: (id: string) => ({
          delete: () => { rules.splice(rules.findIndex((rule) => rule.id === id), 1); }
        })
      }
    };
  }

  /**
   * Правило условного форматирования так, как его отдаёт Excel (замер
   * 24 сентября 2026 года): цвета заглавными, незаданные цвет текста
   * и жирность — null, формула условия со знаком равенства.
   */
  function makeRule(type: string, address: string): any {
    const ignored = (name: string) => options.ignore?.includes(name) === true;
    const format = () => ({
      fill: {
        _color: null as string | null,
        get color() { return this._color; },
        set color(value: string | null) {
          this._color = options.fillIgnored || ignored("fill") ? "#FFFFFF" : String(value).toUpperCase();
        },
        load: () => undefined
      },
      font: {
        _color: null as string | null,
        _bold: null as boolean | null,
        get color() { return this._color; },
        set color(value: string | null) { this._color = ignored("font") ? null : String(value).toUpperCase(); },
        get bold() { return this._bold; },
        set bold(value: boolean | null) { this._bold = ignored("bold") ? null : value; },
        load: () => undefined
      }
    });
    const cellValue: any = {
      format: format(),
      _rule: null as any,
      get rule() { return this._rule; },
      set rule(value: any) {
        this._rule = {
          formula1: ignored("formula1") ? "=0" : `=${String(value.formula1).replace(/^=/, "")}`,
          formula2: value.formula2 === undefined ? null : `=${String(value.formula2).replace(/^=/, "")}`,
          operator: ignored("operator") ? "EqualTo" : value.operator
        };
      },
      load: () => undefined
    };
    const textComparison: any = {
      format: format(),
      _rule: null as any,
      get rule() { return this._rule; },
      set rule(value: any) { this._rule = { operator: value.operator, text: ignored("text") ? "" : value.text }; },
      load: () => undefined
    };
    const colorScale: any = {
      _criteria: null as any,
      get criteria() { return this._criteria; },
      set criteria(value: any) {
        const point = (name: string, item: any) => (item ? { ...item, color: ignored(name) ? "#000000" : String(item.color).toUpperCase() } : null);
        this._criteria = {
          minimum: point("min", value.minimum),
          midpoint: ignored("mid") ? null : point("mid", value.midpoint),
          maximum: point("max", value.maximum)
        };
      },
      load: () => undefined
    };
    const positiveFormat: any = {
      _fill: null as string | null,
      get fillColor() { return this._fill; },
      set fillColor(value: string) { this._fill = ignored("bar") ? "#638EC6" : String(value).toUpperCase(); },
      load: () => undefined
    };
    const custom: any = {
      format: format(),
      rule: {
        _formula: null as string | null,
        get formula() { return this._formula; },
        set formula(value: string) {
          // Замер: на синтаксической ошибке Excel отказывает, а пустое правило остаётся.
          if (value.includes(">>")) throw Object.assign(new Error("Аргумент недопустим"), { code: "InvalidArgument" });
          this._formula = ignored("formula") ? "=TRUE" : `=${value.replace(/^=/, "")}`;
        },
        load: () => undefined
      },
      load: () => undefined
    };
    // Замер 28.09.2026: нижний критерий Excel заполняет сам («Percent ≥ 0»),
    // порог отдаёт без «=», поля — со служебным @odata.type.
    const iconSet: any = {
      style: "ThreeArrows",
      reverseIconOrder: false,
      showIconOnly: false,
      _criteria: [] as any[],
      get criteria() { return this._criteria; },
      set criteria(value: any[]) {
        this._criteria = value.map((item, index) => index === 0
          ? { "@odata.type": "Microsoft.ExcelServices.ConditionalIconCriterion", type: "Percent", operator: "GreaterThanOrEqual", formula: "0", customIcon: { index: -1, set: "Invalid" } }
          : { "@odata.type": "Microsoft.ExcelServices.ConditionalIconCriterion", type: item.type, operator: item.operator, formula: ignored("threshold") && index === 1 ? "50" : String(item.formula).replace(/^=/, ""), customIcon: { index: -1, set: "Invalid" } });
      },
      load: () => undefined
    };
    const where = ignored("range") ? address.replace(/:.*$/, "") : address;
    nextRule++;
    // Замер 24 сентября 2026 года: ID — номер правила в списке, приоритет —
    // место в нём же; новое правило встаёт последним, приоритет 0 поднимает наверх.
    return {
      get id() { return String(rules.indexOf(this)); },
      type,
      get priority() { return rules.indexOf(this); },
      set priority(value: number) {
        rules.splice(rules.indexOf(this), 1);
        rules.splice(Math.min(value, rules.length), 0, this);
      },
      load: () => undefined,
      getRangeOrNullObject: () => ({ isNullObject: false, address: `Сотрудники!${where}`, load: () => undefined }),
      cellValue,
      textComparison,
      colorScale,
      custom,
      dataBar: { positiveFormat, load: () => undefined },
      iconSet
    };
  }

  const sheet: any = {
    id: "sheet-1",
    name: "Сотрудники",
    load: () => undefined,
    ...(options.pivotAt ? { pivotTables: { load: () => undefined, items: [{ name: "СвОклады", layout: { getRange: () => ({ address: `Сотрудники!${options.pivotAt}`, load: () => undefined }) } }] } } : {}),
    protection: { protected: false, load: () => undefined },
    autoFilter: { enabled: false, load: () => undefined },
    freezePanes: {
      getLocationOrNullObject: () => {
        const { rows, columns } = freeze;
        const address = rows && columns ? `Сотрудники!A1:${letter(columns)}${rows}`
          : rows ? `Сотрудники!$1:$${rows}`
          : columns ? `Сотрудники!$A:$${letter(columns)}`
          : "";
        return { isNullObject: !rows && !columns, address, load: () => undefined };
      },
      unfreeze: () => { if (!options.freezeIgnored) { freeze.rows = 0; freeze.columns = 0; } },
      freezeRows: (count: number) => { if (!options.freezeIgnored) freeze.rows = count; },
      freezeColumns: (count: number) => { if (!options.freezeIgnored) freeze.columns = count; },
      freezeAt: (range: any) => {
        if (options.freezeIgnored) return;
        freeze.rows = range.rowCount;
        freeze.columns = range.columnCount;
      }
    },
    getRangeByIndexes: (row: number, column: number, rows: number, columns: number) =>
      ({ rowIndex: row, columnIndex: column, rowCount: rows, columnCount: columns, load: () => undefined }),
    getRange: (address: string) => makeRange(address.replace(/\$/g, "")),
    tables: {
      get items() { return tables; },
      load: () => undefined,
      add: (address: string) => {
        const table: any = {
          name: `Таблица${tables.length + 1}`,
          style: "TableStyleMedium2",
          showHeaders: true,
          load: () => undefined,
          getRange: () => ({ address: `Сотрудники!${address}`, load: () => undefined }),
          // Так Excel поступает с шапкой: пустые заголовки получают имена.
          getHeaderRowRange: () => ({
            values: [grid[0].map((value, index) => (value === "" || value === null ? `Столбец${index + 1}` : String(value)))],
            load: () => undefined
          })
        };
        tables.push(table);
        return table;
      }
    }
  };

  (globalThis as any).Office = {
    context: { document: { url: "C:/format-smoke.xlsx" }, requirements: { isSetSupported: () => true } }
  };
  (globalThis as any).Excel = {
    run: async (fn: any) => fn({
      workbook: {
        application: { calculationMode: "automatic", load: () => undefined },
        worksheets: { getActiveWorksheet: () => sheet, getItem: () => sheet },
        tables: {
          getItemOrNullObject: (name: string) => ({
            isNullObject: !tables.some((table) => table.name === name),
            load: () => undefined
          })
        }
      },
      sync: async () => undefined
    })
  };
  const addRule = (type: string, address: string) => { const rule = makeRule(type, address); rules.push(rule); return rule; };
  return { grid, freeze, rules, tables, makeRule, addRule };
}

test("the three new tools go through the plan registry", () => {
  for (const name of ["freeze_panes", "add_conditional_format", "create_table"]) {
    assert.ok(PLANNED_TOOLS.includes(name), name);
  }
});

/* --- закрепление ---------------------------------------------------------- */

test("freezing the header row is verified by where Excel says the panes are", async () => {
  const state = staffSheet();
  const plan = await prepareFreezePanesPlan({ sheet: "Сотрудники", rows: 1 });
  assert.equal(plan.beforeText, "ничего не закреплено");
  assert.equal(plan.expectedText, "строки 1–1");

  const result = await executeFreezePanesPlan(plan) as any;
  assert.equal(result.executionState, "verified");
  assert.deepEqual(state.freeze, { rows: 1, columns: 0 });
  assert.equal(result.after, "строки 1–1");
});

test("rows and columns together are frozen at one corner", async () => {
  const state = staffSheet();
  const plan = await prepareFreezePanesPlan({ sheet: "Сотрудники", rows: 1, columns: 1 });
  const result = await executeFreezePanesPlan(plan) as any;
  assert.equal(result.executionState, "verified");
  assert.deepEqual(state.freeze, { rows: 1, columns: 1 });
});

test("asking for the freeze already in place changes nothing and says so", async () => {
  const state = staffSheet();
  state.freeze.rows = 1;
  await assert.rejects(() => prepareFreezePanesPlan({ sheet: "Сотрудники", rows: 1 }), /уже закреплено/);
});

test("a manual freeze between preview and confirmation cancels the operation", async () => {
  const state = staffSheet();
  const plan = await prepareFreezePanesPlan({ sheet: "Сотрудники", rows: 1 });
  state.freeze.columns = 2;
  await assert.rejects(() => executeFreezePanesPlan(plan), (error: any) => {
    assert.equal(error.executionState, "failed_before_write");
    return true;
  });
});

test("a freeze Excel ignored is reported, not counted as done", async () => {
  staffSheet({ freezeIgnored: true });
  const plan = await prepareFreezePanesPlan({ sheet: "Сотрудники", rows: 1 });
  await assert.rejects(() => executeFreezePanesPlan(plan), (error: any) => {
    assert.match(error.message, /не изменилось/);
    assert.equal(error.executionState, "applied");
    return true;
  });
});

test("undo puts the earlier freeze back", async () => {
  const state = staffSheet();
  setUndoMonitorReady(true);
  try {
    const plan = await prepareFreezePanesPlan({ sheet: "Сотрудники", rows: 1 });
    const result = await executeFreezePanesPlan(plan) as any;
    assert.equal(result.undoable, true);
    assert.match(await undoLast(), /закрепление на листе Сотрудники/);
    assert.deepEqual(state.freeze, { rows: 0, columns: 0 });
  } finally {
    clearUndo();
    setUndoMonitorReady(false);
  }
});

/* --- условное форматирование ------------------------------------------------ */

test("a highlight rule predicts its matches and is verified by reading the rule back", async () => {
  const state = staffSheet();
  const plan = await prepareConditionalFormatPlan({
    sheet: "Сотрудники", address: "D2:D7", rule: "greaterThan", value: 150000, fillColor: "#FFC7CE"
  });
  assert.equal(plan.prediction?.matches, 2, "185 000 и 240 000");
  assert.deepEqual(plan.prediction?.sample, ["D2", "D4"]);
  assert.match(plan.prediction?.note ?? "", /оценка панели/);

  const result = await executeConditionalFormatPlan(plan) as any;
  assert.equal(result.executionState, "verified");
  assert.equal(result.rulesAfter, 1);
  assert.equal(state.rules[0].cellValue.rule.operator, "GreaterThan");
  assert.equal(state.rules[0].cellValue.rule.formula1, "=150000", "Excel хранит условие со знаком равенства");
});

test("a rule Excel stored with the wrong colour is named as a mismatch", async () => {
  staffSheet({ fillIgnored: true });
  const plan = await prepareConditionalFormatPlan({
    sheet: "Сотрудники", address: "D2:D7", rule: "greaterThan", value: 150000, fillColor: "#FFC7CE"
  });
  await assert.rejects(() => executeConditionalFormatPlan(plan), (error: any) => {
    assert.match(error.message, /цвет заливки/);
    assert.equal(error.executionState, "applied");
    return true;
  });
});

test("an existing rule is announced, and one added meanwhile stops the operation", async () => {
  const state = staffSheet();
  const first = await prepareConditionalFormatPlan({ sheet: "Сотрудники", address: "D2:D7", rule: "dataBar" });
  await executeConditionalFormatPlan(first);

  const second = await prepareConditionalFormatPlan({
    sheet: "Сотрудники", address: "D2:D7", rule: "lessThan", value: 100000, bold: true
  });
  assert.match(second.existingNote ?? "", /не заменит/);

  // Пока висит предпросмотр, кто-то добавил ещё одно правило руками.
  const manual = state.makeRule("CellValue", "D2:D7");
  manual.cellValue.rule = { formula1: "1", operator: "GreaterThan" };
  state.rules.push(manual);
  await assert.rejects(() => executeConditionalFormatPlan(second), (error: any) => {
    assert.equal(error.executionState, "failed_before_write");
    return true;
  });
});

test("undo removes exactly the rule that was added", async () => {
  const state = staffSheet();
  setUndoMonitorReady(true);
  try {
    const plan = await prepareConditionalFormatPlan({
      sheet: "Сотрудники", address: "C2:C7", rule: "textContains", text: "финанс", fillColor: "#C6EFCE"
    });
    assert.equal(plan.prediction?.matches, 2, "две строки отдела «Финансы»");
    await executeConditionalFormatPlan(plan);
    assert.equal(state.rules.length, 1);
    assert.equal(undoDepth(), 1);
    await undoLast();
    assert.equal(state.rules.length, 0);
  } finally {
    clearUndo();
    setUndoMonitorReady(false);
  }
});

/* --- сверка всех запрошенных свойств (S3.2) ----------------------------------- */

const HIGHLIGHT = {
  sheet: "Сотрудники", address: "D2:D7", rule: "greaterThan", value: 150000,
  fillColor: "#FFC7CE", fontColor: "#9C0006", bold: true
};

test("every requested property of a highlight rule is read back", async () => {
  // План стабилизации, S3.2: цвет текста и жирность записывались, но не
  // сверялись — правило без них выглядело проверенным.
  for (const [property, name] of [
    ["fill", /цвет заливки/], ["font", /цвет текста/], ["bold", /жирн/],
    ["operator", /оператор/], ["formula1", /значение/], ["range", /область/]
  ] as const) {
    staffSheet({ ignore: [property] });
    const plan = await prepareConditionalFormatPlan(HIGHLIGHT);
    await assert.rejects(() => executeConditionalFormatPlan(plan), (error: any) => {
      assert.equal(error.executionState, "applied", property);
      assert.match(error.message, name, property);
      return true;
    });
  }
  staffSheet();
  const result = await executeConditionalFormatPlan(await prepareConditionalFormatPlan(HIGHLIGHT)) as any;
  assert.equal(result.executionState, "verified");
});

test("a text rule checks its text, fill, font colour and boldness", async () => {
  const request = {
    sheet: "Сотрудники", address: "C2:C7", rule: "textContains", text: "финанс",
    fillColor: "#C6EFCE", fontColor: "#006100", bold: false
  };
  // Прежде у такого правила сверялся только текст: заливка читалась,
  // но не сравнивалась.
  for (const [property, name] of [["fill", /цвет заливки/], ["font", /цвет текста/], ["bold", /жирн/], ["text", /текст условия/]] as const) {
    staffSheet({ ignore: [property] });
    const plan = await prepareConditionalFormatPlan(request);
    await assert.rejects(() => executeConditionalFormatPlan(plan), (error: any) => {
      assert.match(error.message, name, property);
      return true;
    });
  }
  staffSheet();
  assert.equal((await executeConditionalFormatPlan(await prepareConditionalFormatPlan(request)) as any).executionState, "verified");
});

test("a colour scale checks all three points, and a midpoint nobody asked for is not accepted", async () => {
  const request = {
    sheet: "Сотрудники", address: "D2:D7", rule: "colorScale",
    minColor: "#F8696B", midColor: "#FFEB84", maxColor: "#63BE7B"
  };
  for (const [property, name] of [["min", /минимум/], ["mid", /середин/], ["max", /максимум/]] as const) {
    staffSheet({ ignore: [property] });
    const plan = await prepareConditionalFormatPlan(request);
    await assert.rejects(() => executeConditionalFormatPlan(plan), (error: any) => {
      assert.match(error.message, name, property);
      return true;
    });
  }
  staffSheet();
  assert.equal((await executeConditionalFormatPlan(await prepareConditionalFormatPlan(request)) as any).executionState, "verified");
});

test("a data bar checks its colour and its area", async () => {
  for (const [property, name] of [["bar", /цвет полосы/], ["range", /область/]] as const) {
    staffSheet({ ignore: [property] });
    const plan = await prepareConditionalFormatPlan({ sheet: "Сотрудники", address: "D2:D7", rule: "dataBar", barColor: "#FF0000" });
    await assert.rejects(() => executeConditionalFormatPlan(plan), (error: any) => {
      assert.match(error.message, name, property);
      return true;
    });
  }
});

test("an existing rule edited after the preview, under the same ID, stops the operation", async () => {
  // План стабилизации, S3.2: прежние правила сверялись по числу и ID —
  // правка их содержимого проходила незамеченной.
  const state = staffSheet();
  await executeConditionalFormatPlan(await prepareConditionalFormatPlan(HIGHLIGHT));
  const plan = await prepareConditionalFormatPlan({ sheet: "Сотрудники", address: "D2:D7", rule: "dataBar" });

  state.rules[0].cellValue.format.fill.color = "#00FF00";
  await assert.rejects(() => executeConditionalFormatPlan(plan), (error: any) => {
    assert.equal(error.executionState, "failed_before_write");
    assert.match(error.message, /изменились после предпросмотра/);
    return true;
  });
  assert.equal(state.rules.length, 1, "новое правило не добавлялось");

  // То же с условием и с приоритетом.
  state.rules[0].cellValue.format.fill.color = "#FFC7CE";
  const again = await prepareConditionalFormatPlan({ sheet: "Сотрудники", address: "D2:D7", rule: "dataBar" });
  state.rules[0].cellValue.rule = { formula1: "100000", operator: "GreaterThan" };
  await assert.rejects(() => executeConditionalFormatPlan(again), (error: any) => error.executionState === "failed_before_write");
});

/* --- таблица -------------------------------------------------------------- */

test("a table is created with the chosen style and checked against the plan", async () => {
  staffSheet();
  const plan = await prepareCreateTablePlan({ sheet: "Сотрудники", address: "A1:E7", style: "TableStyleMedium9" });
  assert.deepEqual(plan.headerProblems, []);
  assert.equal(plan.undoAvailable, false);
  assert.match(plan.undoNote, /Преобразовать в диапазон/);

  const result = await executeCreateTablePlan(plan) as any;
  assert.equal(result.executionState, "verified");
  assert.equal(result.style, "TableStyleMedium9");
  assert.equal(result.address, "A1:E7");
  assert.equal(result.renamedHeaders, undefined);
});

test("headers Excel renames are warned about before and named after", async () => {
  staffSheet({ headers: ["ФИО", "", "Отдел", "Оклад", "Комментарий"] });
  const plan = await prepareCreateTablePlan({ sheet: "Сотрудники", address: "A1:E7" });
  assert.ok(plan.headerProblems.some((text) => /пустой заголовок/.test(text)));

  const result = await executeCreateTablePlan(plan) as any;
  assert.deepEqual(result.renamedHeaders, [{ column: 2, before: "", after: "Столбец2" }]);
  assert.match(result.renamedNote, /Назови это пользователю/);
});

test("a table overlapping another is refused before anything is attempted", async () => {
  staffSheet({ existingTable: "D1:F4" });
  await assert.rejects(() => prepareCreateTablePlan({ sheet: "Сотрудники", address: "A1:E7" }), /пересекается с таблицей Старая/);
});

test("data edited between preview and confirmation stops the table", async () => {
  const state = staffSheet();
  const plan = await prepareCreateTablePlan({ sheet: "Сотрудники", address: "A1:E7" });
  state.grid[3][3] = 999;
  await assert.rejects(() => executeCreateTablePlan(plan), (error: any) => {
    assert.equal(error.executionState, "failed_before_write");
    return true;
  });
  assert.equal(state.tables.length, 0, "таблица не создана");
});

test("a style that does not exist is refused up front", async () => {
  staffSheet();
  await assert.rejects(() => prepareCreateTablePlan({ sheet: "Сотрудники", address: "A1:E7", style: "Синий" }), /не существует/);
});

test("the priority a rule actually got is reported, not promised in advance", async () => {
  staffSheet();
  const first = await prepareConditionalFormatPlan({
    sheet: "Сотрудники", address: "D2:D7", rule: "greaterThan", value: 150000, fillColor: "#FFC7CE"
  });
  await executeConditionalFormatPlan(first);

  // Проверка 18 сентября 2026 года: карточка обещала, что победит новое
  // правило, а в файле шкала встала второй и под прежней заливкой не видна.
  const second = await prepareConditionalFormatPlan({
    sheet: "Сотрудники", address: "D2:D7", rule: "colorScale", minColor: "#F8696B", maxColor: "#63BE7B"
  });
  assert.doesNotMatch(second.existingNote ?? "", /добавленное позже/);
  const result = await executeConditionalFormatPlan(second) as any;
  // Как в интерфейсе Excel: новое правило встаёт выше прежних.
  assert.equal(result.priority, 1);
  assert.match(result.priorityNote, /действует новое/);

  const third = await prepareConditionalFormatPlan({
    sheet: "Сотрудники", address: "D2:D7", rule: "dataBar", order: "last"
  });
  assert.match(third.existingNote ?? "", /нового видно не будет/);
  const below = await executeConditionalFormatPlan(third) as any;
  assert.equal(below.priority, 3);
  assert.match(below.priorityNote, /действуют прежние правила выше него/);
});

test("a formula rule is set for the top-left cell and read back as written", async () => {
  staffSheet();
  const plan = await prepareConditionalFormatPlan({
    sheet: "Сотрудники", address: "A2:E7", rule: "formula", formula: '$C2="Продажи"', fillColor: "#FFC7CE"
  });
  assert.equal(plan.request.formula, '=$C2="Продажи"');
  assert.equal(plan.prediction, undefined);
  const result = await executeConditionalFormatPlan(plan) as any;
  assert.equal(result.executionState, "verified");
  assert.match(result.note, /оценки у панели нет/);
});

test("a formula Excel stored differently is not reported as set", async () => {
  staffSheet({ ignore: ["formula"] });
  const plan = await prepareConditionalFormatPlan({
    sheet: "Сотрудники", address: "A2:E7", rule: "formula", formula: "=$D2>150000", fillColor: "#FFC7CE"
  });
  await assert.rejects(() => executeConditionalFormatPlan(plan), (error: any) => error.executionState === "applied" && /формула =TRUE вместо =\$D2>150000/.test(error.message));
});

test("a formula Excel refuses leaves no empty rule behind", async () => {
  const sheet = staffSheet();
  await executeConditionalFormatPlan(await prepareConditionalFormatPlan({
    sheet: "Сотрудники", address: "D2:D7", rule: "greaterThan", value: 1, fillColor: "#FFFF00"
  }));
  const plan = await prepareConditionalFormatPlan({
    sheet: "Сотрудники", address: "D2:D7", rule: "formula", formula: "=$D2>>5", fillColor: "#FFC7CE"
  });
  await assert.rejects(() => executeConditionalFormatPlan(plan), (error: any) => error.executionState === "failed_before_write" && /правила области совпадают/.test(error.message));
  assert.equal(sheet.rules.length, 1);
});

test("conditional formatting verifies a rejected write in a fresh Office context", async () => {
  const sheet = staffSheet();
  const plan = await prepareConditionalFormatPlan({
    sheet: "Сотрудники", address: "D2:D7", rule: "lessThan", value: 0.25, fillColor: "#C6EFCE"
  });
  const run = (Excel as any).run;
  let contexts = 0;
  let blockedContextReads = 0;
  (Excel as any).run = (fn: any) => {
    contexts++;
    return run((ctx: any) => {
      let failed = false;
      const sync = ctx.sync;
      ctx.sync = async () => {
        if (failed) {
          blockedContextReads++;
          throw new Error("Context is no longer usable");
        }
        if (contexts === 1 && sheet.rules.length) {
          sheet.rules.length = 0; // Excel rejected the write before changing the workbook.
          failed = true;
          throw new Error("Текущий выделенный фрагмент недопустим для этой операции.");
        }
        return sync();
      };
      return fn(ctx);
    });
  };
  await assert.rejects(() => executeConditionalFormatPlan(plan), (error: any) =>
    error.executionState === "failed_before_write" && /правила области совпадают/.test(error.message));
  assert.equal(contexts, 2);
  assert.equal(blockedContextReads, 0);
  assert.equal(sheet.rules.length, 0);
});

test("undo removes the agent's rule even after another rule moved above it", async () => {
  setUndoMonitorReady(true);
  try {
    const sheet = staffSheet();
    await executeConditionalFormatPlan(await prepareConditionalFormatPlan({
      sheet: "Сотрудники", address: "D2:D7", rule: "greaterThan", value: 1, fillColor: "#FFFF00"
    }));
    await executeConditionalFormatPlan(await prepareConditionalFormatPlan({
      sheet: "Сотрудники", address: "D2:D7", rule: "greaterThan", value: 150000, fillColor: "#FF0000", order: "last"
    }));
    // Правило пользователя встаёт наверх: номера двух прежних сдвигаются.
    const user = sheet.addRule("CellValue", "D2:D7");
    user.cellValue.format.fill.color = "#00B050";
    user.cellValue.rule = { formula1: "0", operator: "GreaterThan" };
    user.priority = 0;
    await undoLast();
    assert.deepEqual(sheet.rules.map((rule: any) => rule.cellValue.format.fill.color), ["#00B050", "#FFFF00"]);
  } finally {
    clearUndo();
    setUndoMonitorReady(false);
  }
});

test("manual formatting that will hide the table style is named before creation", async () => {
  staffSheet({ headerFill: "#1F4E79", insideBorder: "Continuous" });
  const plan = await prepareCreateTablePlan({ sheet: "Сотрудники", address: "A1:E7" });
  assert.match(plan.manualFormattingWarning ?? "", /заливка шапки, границы ячеек/);

  staffSheet();
  const clean = await prepareCreateTablePlan({ sheet: "Сотрудники", address: "A1:E7" });
  assert.equal(clean.manualFormattingWarning, undefined);
});

/* --- значки (этап 8, 8.3.1) ------------------------------------------------------ */

test("an icon set is added with the thresholds Excel uses by default, and every part is read back", async () => {
  staffSheet();
  const plan = await prepareConditionalFormatPlan({ sheet: "Сотрудники", address: "D2:D7", rule: "iconSet", iconStyle: "ThreeTrafficLights1" });
  assert.match(plan.ruleText, /значки ThreeTrafficLights1: пороги 33%, 67%/);
  const result = await executeConditionalFormatPlan(plan) as any;
  assert.equal(result.executionState, "verified");
});

test("own number thresholds, reversed order and icons only are set and checked; a threshold Excel changed is named", async () => {
  staffSheet();
  const args = { sheet: "Сотрудники", address: "D2:D7", rule: "iconSet", iconStyle: "ThreeArrows", thresholds: [25, 45], thresholdType: "number", reverseIcons: true, showIconOnly: true };
  assert.equal((await executeConditionalFormatPlan(await prepareConditionalFormatPlan(args)) as any).executionState, "verified");

  staffSheet({ ignore: ["threshold"] });
  await assert.rejects(async () => executeConditionalFormatPlan(await prepareConditionalFormatPlan(args)), (error: any) => {
    assert.equal(error.executionState, "applied");
    assert.match(error.message, /порог 1: Number GreaterThanOrEqual 50 вместо Number ≥ 25/);
    return true;
  });
});

test("wrong icon thresholds are refused before the card", async () => {
  staffSheet();
  const base = { sheet: "Сотрудники", address: "D2:D7", rule: "iconSet" };
  await assert.rejects(() => prepareConditionalFormatPlan({ ...base, iconStyle: "FiveRating", thresholds: [10, 20] }), /нужно 4 порога/);
  await assert.rejects(() => prepareConditionalFormatPlan({ ...base, thresholds: [60, 30] }), /по возрастанию/);
  await assert.rejects(() => prepareConditionalFormatPlan({ ...base, thresholdType: "number" }), /укажите сами пороги/);
});

test("10.9: conditional formatting on a pivot's cells is refused before Excel, with the manual way", async () => {
  // Замер 07.10.2026: любое правило на ячейках сводной Excel отвергает («ресурс не существует»).
  staffSheet({ pivotAt: "D1:E7" });
  await assert.rejects(
    () => prepareConditionalFormatPlan({ sheet: "Сотрудники", address: "D2:D7", rule: "greaterThan", value: 150000, fillColor: "#FFC7CE" }),
    /сводной «СвОклады».*Ко всем ячейкам, содержащим значения для поля.*не выполнялась/s
  );
  // Рядом со сводной — как обычно.
  staffSheet({ pivotAt: "H1:I5" });
  await prepareConditionalFormatPlan({ sheet: "Сотрудники", address: "D2:D7", rule: "greaterThan", value: 150000, fillColor: "#FFC7CE" });
});
