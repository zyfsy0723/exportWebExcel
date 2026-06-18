# exportWebExcel

浏览器 Console 版 `vxe-table` 分页结果导出脚本。

## 使用方式

1. 在查询页执行 SQL，并把表格翻到第 1 页。
2. 打开浏览器 DevTools Console。
3. 粘贴 `export-vxe-table.js` 的全部内容并执行。
4. 脚本会自动翻页、回到第 1 页，并下载 `.xls` 文件。

## 文件

- `export-vxe-table.js`: 自动识别分页请求并导出表格数据。
