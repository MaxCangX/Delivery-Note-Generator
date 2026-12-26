# 贡献指南

使用 Windows 和 Node.js 26.13.1，在干净检出中运行 `npm ci`。执行 `node scripts/synthetic.js` 后在 PowerShell 设置 `$env:SYNTHETIC_QA='1'`，运行 `npm run verify` 和 `npm run test:updates`。

请附简体中文变更说明、预期行为、验证环境和结果。提交前检查暂存区的文件名及内容。仅使用虚构数据，不提交本机路径、日志、数据库、原始 Excel、签名密钥或含客户资料的截图。新增迁移要保留 ID、关联和原文件，附恢复测试。

任何涉及更新源、密钥、权限和构建流程的修改都需要维护者单独审查。不得从未受信任的分支运行带凭据的发布任务。
