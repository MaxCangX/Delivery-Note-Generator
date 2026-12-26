# 标签与送货单生成器

面向 Windows 的本地桌面应用。导入 Excel 总表后，可按原始顺序筛选、编辑明细，使用自定义模板生成送货单和标签，并保留历史文件。

![软件更新设置，空白测试档案](docs/updates.png)

## 业务功能

- 支持动态表头、覆盖导入、原始序号、字段筛选、排序和编辑。
- 在往来单位中维护多个地址和经手人。默认项会在开单时联动，新增信息可自动记忆。
- 管理公司、模板版本、字段映射、默认模板和 Excel 预览。可分别映射毛重与净重，选择中文纯文本二维码或无二维码标签。
- 支持单据编号、合计、历史重新导出、回收站、SQLite 备份和恢复。

## 安装与更新

项目处于测试候选阶段。仅使用维护者已批准的 Releases 中对应架构的 NSIS 安装程序。Windows ARM64 原生版选 arm64，Windows x64 选 x64。在 ARM64 上运行 x64 旧版时，覆盖安装仍选 x64。退出软件前先通过数据库管理备份，不必卸载旧版。

原有版本没有在线更新模块。首次启用需要手动覆盖安装已获批准的联网版本。本地隔离测试包禁止联网升级。未来启用后可在「设置 → 软件更新」检查版本、控制自动检查及下载、选择渠道、取消下载或稍后安装。默认正式版不接收预发布版本。测试版允许 Beta 和 RC。切回正式版不会降级。

## 数据与隐私

正式库位于 `%APPDATA%\Smart Delivery Note & Label Generator\data\delivery-notes.sqlite`，开发模式使用带 Development 后缀的独立目录。模板和生成历史原件保存在数据库中，手动导出的文件保留在用户选择的位置。更新偏好单独保存在用户目录。业务数据不上传，更新请求只涉及版本检查及发布资源。联网时 GitHub 可见常规网络请求信息。离线仍可使用业务功能。

## 开发与构建

使用 Node.js 26.13.1、npm 11.20.0 和 Windows。在 PowerShell 中运行以下命令。

```powershell
npm.cmd run prepare:public
npm.cmd ci
npm.cmd start
node scripts/synthetic.js
$env:SYNTHETIC_QA='1'
npm.cmd run verify
npm.cmd run test:updates
npm.cmd run release:build -- 1.2.0-rc.2 --isolated
```

构建要求工作区干净，更新日志中存在对应版本，且目标输出目录尚不存在。候选版本按标签在构建时注入，package.json 保留原稳定基线。双架构产物在 release 下。隔离包仅使用一次性测试密钥，不能作为面向用户的联网版本。

详见[发布与恢复指南](docs/RELEASE.md)、[中文更新日志](CHANGELOG.md)、[贡献指南](CONTRIBUTING.md)、[安全说明](SECURITY.md)和[第三方许可](THIRD_PARTY_NOTICES.md)。自有源码采用 [MIT](LICENSE)。请通过仓库 Issues 提交可复现的合成案例，勿附业务文件、真实截图或个人路径。
