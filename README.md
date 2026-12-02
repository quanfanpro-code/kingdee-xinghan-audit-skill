# kingdee-xinghan-audit-skill

面向**金蝶 AI 星瀚**（财务共享平台）总账模块的审计查账取数自动化技能模板。

它是一份可直接落地的 [OpenCLI](https://github.com/jackwener/opencli) 技能：AI 会话加载后，即可在**已登录的本机 Edge 浏览器**（后台运行）里完成查账取数与凭证附件归档，全程**只读**。

## 功能

- **凭证查询**：按核算组织、会计期间、凭证状态筛选，按凭证号精确定位
- **凭证附件下载**：通过查看发票组件（rim_view_invoice）取得附件直链，PDF 原样下载
- **附件合并**：图片附件按凭证合并为一个 PDF（`scripts/merge_attachments.py`，含单元测试）
- **科目余额表 / 明细分类账 / 现金流量表**：内置表单别名与查询 RPC 链（`gl_rpt_accountbalance` / `gl_rpt_subledger` / `gl_rpt_cashflow`），支持程序化翻页取全量数据
- **功能路径手册**：九宫格 → 财务云 → 总账 的完整人工点击路径，照着即可操作

## 工作原理

1. OpenCLI 通过浏览器扩展桥接已登录的 Edge（`--session` 会话管理）；
2. 页面交互全部通过 `eval` 注入 JS 完成（后台窗口下原生输入事件不可用，见 `docs/adr/0001`）；
3. 金蝶星瀚前端所有操作走统一 RPC（`batchInvokeAction.do / invokeAction.do`），技能将其捕获后重放，实现查询与取数的代码化；
4. 附件清单接口返回带票据的直链，直接下载落盘。

## 目录结构

```
├── SKILL.md                # 技能主文档（连接、路径手册、接口例程、失败兜底）
├── CONTEXT.md              # 领域术语表
├── docs/adr/               # 架构决策记录
├── scripts/merge_attachments.py   # 图片/PDF 合并工具
├── tests/                  # 单元测试
└── LICENSE                 # AGPL-3.0
```

## 使用前提

- Windows + 本机安装 Edge，OpenCLI CLI 与浏览器扩展已桥接
- 本机 Python 3.x，已安装 `Pillow`、`pypdf`（附件合并用）
- 目标系统的合法账号与访问权限

## 安全与合规

- 技能**只做查询、导出、下载**，禁止一切写操作（制单/提交/审批/删除），见 `docs/adr/0002`
- 登录凭据仅在当次对话中提供，不写入任何文件
- 批量下载超过 20 个文件前会先向用户确认范围
- 本仓库为**脱敏模板**：所有内网地址、单位名称、组织编码、金额均已替换为占位符；使用前请替换为你自己的环境，并遵守你所在机构的数据保密规定

## 测试

```bash
python -m unittest tests.test_merge_attachments -v
```

## 许可证

[AGPL-3.0](LICENSE)
