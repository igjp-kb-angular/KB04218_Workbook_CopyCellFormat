import { Component } from '@angular/core';
import { ExcelUtility } from '../excel-utility';

@Component({
  selector: 'app-loader',
  templateUrl: './loader.component.html',
  styleUrls: ['./loader.component.scss']
})
export class LoaderComponent {

  constructor() { }

  public onClick(): void {
    ExcelUtility.loadFromUrl('../../assets/MyBook1.xlsx').then((workbook) => {

      // セルの値と書式を、右列にコピー
      for (let i = 1; i <= 3; i++) {
        const cellToCopy = workbook.worksheets(0).rows(i).cells(1);
        // セルに適用されている書式を取得する
        const cellFormat = cellToCopy.getResolvedCellFormat();
        // セルの値をコピーする
        workbook.worksheets(0).rows(i).cells(2).value = cellToCopy.value;
        // 右列に書式を適用する
        workbook.worksheets(0).rows(i).cells(2).cellFormat.setFormatting(cellFormat);
      }
      // Workbook の保存
      ExcelUtility.save(workbook, 'updated workbook');
    });
  }
}
