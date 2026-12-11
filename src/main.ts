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
  IgcSpreadsheetModule,
  SpreadsheetLocaleJa,
} from "@infragistics/igniteui-webcomponents-spreadsheet";

ModuleManager.register(IgcExcelModule, IgcSpreadsheetModule);

Localization.register("spreadsheet", new SpreadsheetLocaleJa());
Localization.register("excel", new ExcelLocaleJa());
