---
name: xinghan-audit
description: "当用户需要从某集团财务共享系统（金蝶AI星瀚，入口 http://<门户地址>/uc/）查账取数时使用：查凭证、科目余额表、明细分类账、现金流量表等报表，下载凭证附件（PDF原样下载、图片按凭证合并为一个PDF），以及在已登录的 Edge 中通过 OpenCLI 自动化操作时使用。"
---

# 星瀚审计 查账取数技能（2026-12-02 实勘版）

> 目标系统：某集团「财务共享」平台（金蝶AI星瀚），审计查账账号专用，**全程只读**。
> 依据 `docs/field-notes/2026-12-02-实勘记录.md` 编写，所有"已验证"标注均有实勘出处。

## 一、系统概述

- 门户（用户中心）：`http://<门户地址>/uc/` → 统一身份认证中心 `/ac/`（OIDC SSO）登录 → 工作台 `/uc/#/pc/appHub`
- 财务共享（本技能主战场）：`http://<财务共享SSO服务>/cdjk/iam/idpAuthCenterAuthenticate?client_id=<应用标识>&response_type=code&state=cosmic&redirect_uri=http://<应用服务>/ierp/?formId=home_page` → 金蝶AI星瀚 `<应用服务IP>/ierp/`
- NCC轻量端/重量端（<NCC服务IP>）对审计账号无权限（「无应用访问权限」），**不要走 NCC**
- 金蝶为 SPA：打开功能=页内标签页，URL 不变；表格虚拟渲染；数据交互走 `POST /ierp/form/batchInvokeAction.do|invokeAction.do`（appId+formAlias+action+pageId+params）
- 凭证附件原始文件多为一个多页 PDF（封面页+发票页）；多张凭证可共用同一业务单据的附件

## 二、连接与登录（先做这些）

```bash
opencli doctor                                # Daemon 与 Extension 都要连接
opencli browser --session ncc --window background open "http://<门户地址>/uc/"
opencli browser --session ncc wait time 5
opencli browser --session ncc get url         # appHub=已登录；/ac/ 登录页=需登录
```

- 已登录（落在 appHub）→ 直接用；登录页 → eval 填用户名（placeholder 含"用户名"）、密码（type=password），JS 点击「立即登录」（文本匹配），等待跳回 appHub
- 凭据只在当次对话向用户索取，任何文件/日志不得记录
- **后台窗口下原生 click/type/fill 不可用**（报 Native input requires visible page），全部交互用 eval 注入 JS

### 标签页休眠自愈（每次操作前先检查）

Edge 后台标签会被休眠回收，绑定掉到 about:blank。操作前先 `get url`，若是 about:blank 或 chrome-error，执行一条龙恢复：

```bash
opencli browser --session ncc --window background open "<财务共享SSO入口>"
opencli browser --session ncc wait time 12     # 然后走第四节菜单路径到目标功能
```

## 三、交互铁律

1. 一切页面操作 = eval 注入 JS；点按钮用可见性过滤后的元素（隐藏模板里有同名元素，rect 全 0）
2. 文本匹配优先叶子节点：`子节点为文本节点且 trim 后等于目标文本`
3. 金蝶合成事件规则：普通 input/change 可设值；搜索回车需完整 keydown+keypress+keyup；个别组件只认日历点选（日期区间），此时绕开或用预设选项
4. 跨调用状态只能存 `window.*`；钩子活不过页面重载
5. 抓接口用钩子：包 XMLHttpRequest.open/send 与 window.fetch，记录 url+body；分析时 `decodeURIComponent(body.replace(/\+/g,' '))`
6. 操作节奏：单步不等待；批量循环步间随机 0.5–5 秒；批量下载凭证间随机 2–8 秒

## 四、功能路径手册（人工路径，也是自动化的点击路径）

门户工作台 → 点「财务共享」卡片 → 金蝶首页 → **左上角九宫格**（`.kdfont-quanbuyingyong-xianxing`，坐标约 (22,24)）→ **财务云 → 总账**：

| 功能 | 子菜单位置 |
|------|----------|
| 凭证（列表） | 凭证处理 → 凭证 |
| 科目余额表 | 账表查询 → 科目余额表 |
| 明细分类账（明细账） | 账表查询 → 明细分类账 |
| 总分类账 | 账表查询 → 总分类账 |
| 现金流量表 | 现金流量 → 现金流量表 |
| 账龄分析表 | 往来管理 → 账龄分析表 |

（「最近使用」区可直接点击：凭证、辅助明细账、科目余额表等）

## 五、凭证查询与附件下载（★核心例程，已端到端验证）

### 5.1 查询凭证列表

1. 打开 凭证处理 → 凭证（页内出现「凭证列表」页签）
2. 筛选（自定义组件，均用 JS 点击）：
   - **核算组织**：点击 `input.kd-cq-input`（筛选区左侧）→ 填关键字（原生 setter + input 事件）→ 等联想列表（约 4–7 秒）→ 点选目标公司名
   - **记账日期**：点当前值打开下拉 → 选 本期/上一期/过去三个月…（"自定义"区间只认日历点选，键盘输入会被清空，优先用预设或改走接口）
   - **状态**：点当前值 → 点「全选」（暂存/已提交/已审核/已作废）→ ESC 关闭
3. 点「刷新」出数；列表行内一张凭证跨多行分录（含凭证号/摘要/科目/借贷方）
4. 精确定位：右上「搜索凭证号」输入凭证号后**必须补发完整 keydown+keypress+keyup Enter**
5. 大范围枚举：表格虚拟渲染（屏外行不进 DOM），滚动容器 `.kd-table-body` 赋 scrollTop 后需 dispatchEvent(new Event('scroll',{bubbles:true}))，逐屏收集 5 位凭证号

### 5.2 下载某凭证的附件（已验证两次）

```js
// 1) 详情：点列表中该凭证的凭证号链接 → 打开第三个页签「凭证」（工具栏：辅助明细账/查看发票/查看回单/引出为模式凭证/退出）
// 2) 点「查看发票」可见按钮 → 打开全屏查看发票影像窗，页面自动发 rim loadData
//    可见按钮定位：span.kd-cq-toolbar-group-item(文本=查看发票, rect 可见) 的 parentElement(DIV.kd-cq-btn)，派发 mousedown+mouseup+click
// 3) 钩子记录的最后一条 rim_view_invoice 请求里取 pageId
```

```js
// 4) 重放 loadData 拿附件清单（fetch，credentials: include）
fetch('/ierp/form/batchInvokeAction.do?appId=rim&f=rim_view_invoice&ac=loadData', {
  method: 'POST',
  headers: {'Content-Type': 'application/x-www-form-urlencoded; charset=UTF-8'},
  body: 'pageId=' + pageId + '&appId=rim&params=' + encodeURIComponent(
        JSON.stringify([{key:'', methodName:'loadData', args:[], postData:[]}])),
  credentials: 'include'
}).then(r => r.json())
// 5) 响应 JSON 递归找 {fileName, downloadUrl, fileDocumentType, previewType}
```

```bash
# 6) 直链下载（票据链接无需 Cookie），按凭证落盘
curl -s -o "<输出根>/<组织>/<期间>/<凭证号>/<文件名>" "<downloadUrl>"
# 7) 图片类附件逐张下载后用合并脚本打包；PDF 直接可用
```

- 无附件信号：列表页「查看影像」弹「当前凭证无影像，请先上传影像。」
- pageId 是查看器会话级，会复用；重放返回的是"最近一次绑定凭证"的清单——**每次下载前必须重新点开该凭证的查看发票**

### 5.3 落盘结构

默认根目录 `<输出根目录>\<本地输出目录>\`，按 `<组织>\<期间>\<凭证号>\` 组织；根目录可按用户指定。PDF 原样放；图片附件合并为 `<凭证号>.pdf`（见第七节）。

## 六、余额表 / 明细账 / 报表（查账取数，均已实测出数）

三个账表表单共用同一套 RPC 链（`POST /ierp/form/invokeAction.do?appId=gl&f=<表单别名>&ac=<动作>`，body 同凭证接口）：

| 表单 | 别名 f | 数据动作 |
|------|--------|---------|
| 科目余额表 | `gl_rpt_accountbalance` | `search`(key=reportfilterap) → `getVirtualData`(key=reportlistap, args=[0,200]) |
| 明细分类账 | `gl_rpt_subledger` | 同上 |
| 现金流量表 | `gl_rpt_cashflow` | 同上 |

- **换组织**：`methodName=setItemByNumber, key=orgs, args=["<组织编码>,", 0]`（如 "<组织编码>," = 示例单位A）
- **查询执行**：search 后调 getVirtualData，响应 `setVirtualData` 载荷含 `datacount`（总行数）、列序号映射（number/name/yearbdebitlocal=年初借方/begindebitlocal=期初借方…）与行数据；翻页改 args 起止
- 取数后本地用 openpyxl 写 xlsx（不依赖页面导出按钮）；「下载所有文件/导出」按钮在后台窗口不触发，**不要依赖页面导出**
- 期间筛选在表单过滤区（开始期间/结束期间，值形如「2026年11期」），默认当前会计期间

## 七、附件合并脚本（scripts/merge_attachments.py）

```bash
# 多张图片（或图片+PDF 混合）按顺序合并为一个 PDF；PDF 附件不需要合并
"<本机Python解释器路径>" "C:\BaiduSyncdisk\workbuddy skills\xinghan-audit\scripts\merge_attachments.py" 图1.png 图2.jpg 输出.pdf
```

- 编程接口 `merge_to_pdf(paths, out_path) -> 总页数`；无可用输入抛 ValueError
- 依赖 Pillow + pypdf（本机 Python 3.14 已装，勿重复安装）；测试：`python -m unittest tests.test_merge_attachments -v`

## 八、失败模式与兜底

| 触发 | 一线修复 | 兜底 |
|------|---------|------|
| get url = about:blank / chrome-error | 重走 SSO 入口一条龙（第二节） | 请用户手动打开系统 |
| 原生点击报 Native input | 本就在后台，改 eval JS | 确无可见必要时请用户把 Edge 放前台 |
| 组织联想不出现 | 清空重输、等待 7 秒 | 换关键字（简称/编码） |
| 日期自定义输入被清空 | 改用预设选项（本期/上一期/过去三个月） | 日历点选 |
| 搜索凭证号无反应 | 检查是否补发三事件 Enter | 用列表滚动收集 |
| rim pageId 重放返回旧凭证数据 | 重新点开目标凭证的查看发票后再截 pageId | 确认影像窗标题单据号 |
| 附件 403/下载为空 | 票据过期 → 重新走 5.2 例程刷新直链 | 如实报失败，不伪造文件 |
| 扩展掉线 | 重开 Edge → opencli doctor | 停止并请用户介入 |
| 登录态过期 | 对话中向用户索要凭据重新登录 | 登录失败（密码错/锁定）即停 |

## 九、只读边界与强制闸门

本技能**禁止一切写操作**：制单、提交、审批、删除、修改（决策记录 docs/adr/0002）。查询、导出、附件下载之外的动作一律不做。

🚫 下载/导出前闸门：一次性超过 20 个文件时，先报「单位+期间+凭证号清单+落盘位置」，用户明确同意再执行。凭据、Cookie、票据参数不得写进任何产出物或输出。

## 十、待实勘清单（诚实标注，勿当作已验证）

1. 凭证列表行数据 RPC（当前 UI 枚举+搜索已够用）
2. 图片类附件（非 PDF）的 downloadUrl 实例
3. 查看回单（银行电子回单）的接口形态
4. 各账表导出 Excel 的页面按钮通道（已用 openpyxl 本地生成替代）
