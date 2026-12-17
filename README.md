# Workbook セルの書式をコピーする

Ignite UI for Angular の Excel ライブラリ (`igniteui-angular-excel`) で、あるセルの書式を別のセルにコピーするサンプルです。
セルに適用されている書式は `getResolvedCellFormat` メソッドで取得し、別のセルへは `cellFormat.setFormatting` メソッドで適用します。
このサンプルでは、ボタンをクリックすると Excel ファイルを読み込み、2 列目のセルの値と書式を 3 列目にコピーして、`updated workbook.xlsx` として保存します。

詳しい解説は、KB 記事「[Workbook セルの書式をコピーする](https://kb.jp.infragistics.com/?p=4218)」を参照してください。

## ポイント

- [src/app/home/home.ts](src/app/home/home.ts): 1 から 3 行目について、`getResolvedCellFormat` で取得した書式を、右の列のセルに `setFormatting` で適用しています。
- [src/app/excel-utility.ts](src/app/excel-utility.ts): Workbook の読み込みと保存を行う補助クラスです。
- [public/assets/MyBook1.xlsx](public/assets/MyBook1.xlsx): コピー元の書式を設定した Excel ファイルです。

## 実行方法

Node.js と npm が必要です。以下のコマンドで実行できます。

```powershell
npm ci
npm run dev
```

## ライセンス

このリポジトリは Unlicense で公開されています。詳細は [LICENSE](LICENSE) を参照してください。
