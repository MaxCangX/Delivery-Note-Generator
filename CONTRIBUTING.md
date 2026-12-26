# 贡献指南

使用 Windows 和 Node.js 26.13.1，在干净检出中运行 `npm ci`。执行 `node scripts/synthetic.js` 后在 PowerShell 设置 `$env:SYNTHETIC_QA='1'`，运行 `npm run verify` 和 `npm run test:updates`。

请附简体中文变更说明、预期行为、验证环境和结果。提交前检查暂存区的文件名及内容。仅使用虚构数据，不提交本机路径、日志、数据库、原始 Excel、签名密钥或含客户资料的截图。新增迁移要保留 ID、关联和原文件，附恢复测试。

任何涉及更新源、密钥、权限和构建流程的修改都需要维护者单独审查。不得从未受信任的分支运行带凭据的发布任务。

新检出先执行 npm run prepare:public 启用提交历史检查。只从独立公开历史开发，不添加私人仓库远端。每次推送前先检查 git diff 和 npm run audit:public。文本扫描无法判断全部业务语义，新增图片须人工复核并更新允许的对象摘要。不要使用跳过钩子的选项。
