import "./style.css";
import "igniteui-webcomponents/themes/light/bootstrap.css";

import {
  Localization,
  ModuleManager,
} from "@infragistics/igniteui-webcomponents-core";
import {
  ExcelLocaleJa,
  IgcExcelModule,
} from "@infragistics/igniteui-webcomponents-excel";
import {
  IgcSpreadsheetComponent,
  IgcSpreadsheetModule,
  SpreadsheetLocaleJa,
} from "@infragistics/igniteui-webcomponents-spreadsheet";

ModuleManager.register(IgcExcelModule, IgcSpreadsheetModule);

Localization.register("spreadsheet", new SpreadsheetLocaleJa());
Localization.register("excel", new ExcelLocaleJa());

const spreadsheet = document.getElementById(
  "spreadsheet",
) as IgcSpreadsheetComponent;
const output = document.getElementById("selection-output") as HTMLPreElement;

// ダミーデータ(1行目はヘッダー)
const data = [
  ["ID", "商品名", "カテゴリ", "単価", "数量"],
  [1001, "ノートPC", "PC", 98000, 1],
  [1002, "マウス", "周辺機器", 2500, 4],
  [1003, "キーボード", "周辺機器", 4800, 7],
  [1004, "モニター", "ディスプレイ", 32000, 10],
];
const initialWs = spreadsheet.activeWorksheet;
data.forEach((row, r) =>
  row.forEach((v, c) => initialWs.rows(r).setCellValue(c, v)),
);

// 列・行・全体選択で固まらないよう、読み取るセル数に上限を設ける
const MAX_CELLS = 2000;

const showSelection = () => {
  // シートが切り替わる場合があるため、毎回アクティブなワークシートを取得する
  const ws = spreadsheet.activeWorksheet;
  const blocks = [];
  const ranges = spreadsheet.activeSelection.cellRanges;
  for (let i = 0; i < ranges.count; i++) {
    const r = ranges.item(i);
    const cols = Math.min(r.lastColumn - r.firstColumn + 1, MAX_CELLS);
    const rows = Math.min(
      r.lastRow - r.firstRow + 1,
      Math.max(1, Math.floor(MAX_CELLS / cols)),
    );
    // 行ごとに1行で表示する
    const lines = [];
    for (let row = r.firstRow; row < r.firstRow + rows; row++) {
      const values = [];
      for (let col = r.firstColumn; col < r.firstColumn + cols; col++) {
        values.push(JSON.stringify(ws.rows(row).getCellValue(col)));
      }
      lines.push(`      [${values.join(", ")}]`);
    }
    const address = `${r.firstRow + 1}行${r.firstColumn + 1}列〜${r.lastRow + 1}行${r.lastColumn + 1}列`;
    blocks.push(
      `  {\n    "address": "${address}",\n    "values": [\n${lines.join(",\n")}\n    ]\n  }`,
    );
  }
  output.textContent = `[\n${blocks.join(",\n")}\n]`;
};

spreadsheet.selectionChanged = showSelection;
spreadsheet.activeCellChanged = showSelection;
