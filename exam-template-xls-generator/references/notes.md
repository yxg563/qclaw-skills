# references/notes.md

## 内置模板说明
- Excel 模板固定为 tpl_import_question.xls
- Word 模板固定为 tpl_import_question.docx
- 当前主要走 Excel 导入模板输出流程

## 已验证经验
1. 不能只用 pandas 直接导出最终文件，否则样式容易丢失。
2. 对于 `.xls` 模板，应优先使用 `xlrd + xlutils.copy` 复制模板再写入。
3. `.xlsx/.csv` 可作为资料输入，但输出仍应优先保持为 `.xls`。
4. 第一行说明、第二行表头必须与模板严格一致。
5. 用户更关注“导入可用”和“格式一致”，而不只是内容正确。
