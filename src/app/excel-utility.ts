import { saveAs } from 'file-saver';
import { Workbook, WorkbookFormat, WorkbookLoadOptions, WorkbookSaveOptions } from 'igniteui-angular-excel';

export class ExcelUtility {
  public static getExtension(format: WorkbookFormat): string {
    switch (format) {
      case WorkbookFormat.StrictOpenXml:
      case WorkbookFormat.Excel2007:
        return '.xlsx';
      case WorkbookFormat.Excel2007MacroEnabled:
        return '.xlsm';
      case WorkbookFormat.Excel2007MacroEnabledTemplate:
        return '.xltm';
      case WorkbookFormat.Excel2007Template:
        return '.xltx';
      case WorkbookFormat.Excel97To2003:
        return '.xls';
      case WorkbookFormat.Excel97To2003Template:
        return '.xlt';
    }
    return '';
  }

  public static async loadFromUrl(url: string): Promise<Workbook> {
    const response = await fetch(url);
    const data = new Uint8Array(await response.arrayBuffer());
    return new Promise<Workbook>((resolve, reject) => {
      Workbook.load(data, new WorkbookLoadOptions(), (w) => resolve(w), (e) => reject(e));
    });
  }

  public static save(workbook: Workbook, fileNameWithoutExtension: string): Promise<string> {
    return new Promise<string>((resolve, reject) => {
      const opt = new WorkbookSaveOptions();
      opt.type = 'blob';

      workbook.save(
        opt,
        (d) => {
          const fileName = fileNameWithoutExtension + ExcelUtility.getExtension(workbook.currentFormat);
          saveAs(d as Blob, fileName);
          resolve(fileName);
        },
        (e) => reject(e),
      );
    });
  }
}
