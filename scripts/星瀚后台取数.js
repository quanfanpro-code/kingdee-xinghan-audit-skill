function ({动作, 任务, 标识, 类别, 字段, 值, 页}) {
    const 可见 = e => Boolean(e?.getClientRects().length && getComputedStyle(e).visibility === "visible");
    const 文字 = e => (e?.innerText || "").trim();
    const 标签 = e => 文字(e).replace(/[\s*：:]+/g, "");
    const 是过渡页 = href => !href || href === "about:blank" ||
        /^chrome-extension:\/\/[^/]+\/idle\.html(?:[?#]|$)/i.test(href) ||
        /^(?:edge|chrome):\/\/newtab\/?$/i.test(href);
    if (是过渡页(location.href)) return {错误: "后台页面身份不符，检查登录和业务入口", 未就绪: true};
    const 路径 = new URL(location.href);
    const 失败 = 错误 => ({错误});
    const 成功 = extra => ({完成: true, ...extra});
    const 文档表单 = 路径.searchParams.get("billFormId") || 路径.searchParams.get("formId");
    if (文档表单 !== 标识 || !路径.pathname.endsWith("/ierp/index.html")) {
        return {错误: "后台页面身份不符，检查登录和业务入口", 未就绪: false};
    }

    const fiber = e => e?.[Object.keys(e).find(k => k.startsWith("__reactFiber") || k.startsWith("__reactInternalInstance"))];
    const props = e => e?.[Object.keys(e).find(k => k.startsWith("__reactProps") || k.startsWith("__reactEventHandlers"))];
    const 层 = [...document.querySelectorAll(".kd-cq-modal")].filter(e => 可见(e) && e.querySelector(".kd-cq-reportpanel")).at(-1);
    const 根 = 层 || document;
    const 列表 = 类别 === "列表" || 类别 === "树形列表";
    const 全部状态 = ["暂存", "已提交", "已审核", "已作废"];
    const 状态码 = {暂存: "A", 已提交: "B", 已审核: "C", 已作废: "D"};
    const 目标状态 = Array.isArray(任务.状态) ? 任务.状态 :
        (任务.状态 && 任务.状态 !== "全部" ? [任务.状态] : 全部状态);
    const 状态回显一致 = 文本 => {
        const 当前 = 全部状态.filter(名 => 文本.includes(名));
        return 当前.length === 目标状态.length && 当前.every(名 => 目标状态.includes(名));
    };
    const 控件 = () => [...根.querySelectorAll(列表 ? ".kd-cq-querypanel-compact-item" : ".kd-cq-field")].filter(可见);
    const 控件名 = e => {
        if (列表) return 标签(e.querySelector(".kd-cq-querypanel-compact-item-text"));
        const 名称 = 标签(e.querySelector(".kd-cq-field-title-wrap"));
        if (!名称 && 标识 === "gl_rpt_cashflow" && /^20[0-9]{2}年[0-9]+期$/.test(e.querySelector("input")?.value || "")) return "期间";
        return 名称 || 标签(e);
    };
    const 读取 = names => {
        const 命中 = 控件().filter(e => names.includes(控件名(e)));
        if (命中.length !== 1) return {节点: null, 当前: ""};
        const 节点 = 命中[0];
        const i = [...节点.querySelectorAll("input")].find(e => 可见(e) && e.type === "text");
        const 如实值 = (i?.value || 文字(节点).replace(文字(节点.querySelector(".kd-cq-querypanel-compact-item-text")), "")).trim();
        const 当前 = names.includes("核算组织") ? 如实值.replace(/[；;\s]+$/, "") : 如实值;
        return {节点, 输入: i, 当前};
    };
    const 日报日期 = 键 => {
        const c = 读取(["记账日期"]);
        const 日期 = [...(c.节点?.querySelectorAll("input") || [])].filter(e => 可见(e) && ["text", "date"].includes(e.type));
        const 输入 = 日期[键 === "起日" ? 0 : 1];
        return 日期.length === 2 ? {节点: c.节点, 输入, 当前: 输入.value} : {节点: null, 当前: ""};
    };
    const 单词节点 = (root, labels, selector = "div,span,button,a") =>
        [...root.querySelectorAll(selector)].filter(e => 可见(e) && labels.includes(文字(e))
            && ![...e.children].some(x => 可见(x) && 文字(x) === 文字(e)));

    const 实际字段 = {
        "组织": ["核算组织"], "账簿": ["账簿", "会计账簿", "账簿类型"],
        "开始期间": ["开始期间", "起始期间"], "结束期间": ["结束期间"],
        "期间": ["会计期间", "期间"], "记账截止": ["记账日期"],
        "账龄截止": ["截止日期"], "方案": ["多栏账方案"], "科目": ["科目", "会计科目"]
    };

    function 设置要求() {
        if (类别 === "树形列表") {
            return document.querySelectorAll("th").length ? 成功({待设置: []}) : null;
        }
        if (列表 && !控件().length) {
            const toggle = [...document.querySelectorAll(".kd-cq-querypanel-header-title")].filter(可见);
            if (toggle.length === 1 && !window.__星瀚过滤已展开) {
                props(toggle[0])?.onClick?.();
                window.__星瀚过滤已展开 = true;
            }
            return null;
        }
        const 范围 = [["组织", 任务.组织]];
        if (任务.账簿 && (读取(实际字段.账簿).节点 || !列表)) 范围.push(["账簿", 任务.账簿]);
        if (类别 === "日期报表") 范围.push(["日报日期范围", `${任务.起日}, ${任务.止日}`]);
        else if (类别 === "账龄") 范围.push(["记账截止", 任务.记账截止], ["账龄截止", 任务.账龄截止]);
        else if (标识 === "gl_voucher") {
            if (任务.起日 && 任务.止日) 范围.push(["历史记账日期", 任务.起日 + "," + 任务.止日]);
            else {
                if (!["本期", "上一期"].includes(任务.日期预设)) return 失败("凭证请填写本期或上一期预设，或者指定记账起日与止日");
                范围.push(["凭证日期预设", 任务.日期预设]);
            }
            范围.push(["凭证状态", 目标状态.join(",")]);
        } else if (标识 === "gl_cashflowlist") {
            if (任务.起日 && 任务.止日) 范围.push(["历史记账日期", 任务.起日 + "," + 任务.止日]);
            else if (任务.日期预设) 范围.push(["凭证日期预设", 任务.日期预设]);
            else {
                const periods = new Set([...根.querySelectorAll('td[data-code="period_name"]')].filter(可见)
                    .map(e => 文字(e).replace("第", "").replace(/年0+/, "年")).filter(Boolean));
                if (!periods.size) return null;
                if (periods.size !== 1 || !periods.has(任务.期间)) return 失败("现流明细每项任务只能核对一个会计期间，当前列表的日期与要求的期间不符；请按会计期间拆分任务，或改用页面原生日期范围导出");
            }
        } else if (任务.期间 || 任务.开始期间) {
            const 两端 = 读取(实际字段.开始期间).节点 && 读取(实际字段.结束期间).节点;
            if (两端) 范围.push(["开始期间", 任务.开始期间 || 任务.期间], ["结束期间", 任务.结束期间 || 任务.期间]);
            else {
                if (任务.开始期间 && 任务.结束期间 && 任务.开始期间 !== 任务.结束期间) return 失败("当前报表没有对应的起止期间控件");
                范围.push(["期间", 任务.期间 || 任务.开始期间]);
            }
        }
        if (任务.方案) 范围.push(["方案", 任务.方案]);
        if (任务.维度) 范围.push(["维度", 任务.维度]);
        if (任务.科目) 范围.push(["科目", 任务.科目]);
        const 待设置 = [];
        for (const [键, 值] of 范围) {
            const 候选 = 实际字段[键];
            if (键 === "维度") {
                if (![...根.querySelectorAll('td[data-code="fieldname"]')].some(e => 可见(e) && 文字(e) === 值)) {
                    待设置.push({字段: 键, 值});
                }
                continue;
            }
            if (键 === "凭证日期预设" || 键 === "凭证状态") {
                const s = 读取(键 === "凭证日期预设" ? ["记账日期", "日期"] : ["状态"]).当前;
                const 正确 = 键 === "凭证状态" ? 状态回显一致(s) : s === 值;
                if (!正确) 待设置.push({字段: 键, 值});
                continue;
            }
            if (键 === "历史记账日期") {
                if (显示历史日期() !== 值) 待设置.push({字段: 键, 值});
                continue;
            }
            if (键 === "日报日期范围") {
                const 起 = 日报日期("起日"), 止 = 日报日期("止日");
                if (!起.节点) return 控件().length ? 失败("当前页面无法核实字段「日报日期范围」") : null;
                if (起.当前 !== 任务.起日 || 止.当前 !== 任务.止日) 待设置.push({字段: 键, 值});
                continue;
            }
            const 实值 = 读取(候选);
            if (!实值.节点) {
                if (!控件().length) return null;
                return 失败("当前页面无法核实字段「" + 键 + "」");
            }
            if (实值.当前 !== 值) 待设置.push({字段: 键, 值});
        }
        return 成功({待设置});
    }

    function 按动作(e) {
        for (let 当前 = e, i = 0; 当前 && i < 5; 当前 = 当前.parentElement, i++) {
            const 命令 = props(当前)?.onClick;
            if (typeof 命令 !== "function") continue;
            命令({type: "click", target: e, currentTarget: 当前, nativeEvent: {target: e}, preventDefault() {}, stopPropagation() {}});
            return true;
        }
        return false;
    }

    function 选择器动作(input) {
        const 方法 = new Set();
        for (let f = fiber(input), i = 0; f && i < 12; f = f.return, i++) {
            const p = f.memoizedProps;
            if (typeof p?.onBaseDataSelectItem === "function" && typeof p.onClick === "function") 方法.add(p.onClick);
        }
        if (方法.size !== 1) return false;
        方法.values().next().value();
        return true;
    }

    function 列表筛选命令() {
        const 是状态 = 字段 === "凭证状态";
        const c = 读取(是状态 ? ["状态"] : ["记账日期", "日期"]);
        const 节点 = c.节点?.querySelector(是状态 ? ".kd-cq-select" : "i");
        const p = window.__星瀚页面接口?.组件(节点, p => Array.isArray(p.options) && Array.isArray(p.value) &&
            typeof p.onChange === "function" && p.options.some(x => 是状态 ? x.label === "已作废" : x.label === "上一期" && x.compare));
        if (!p) return 失败("未找到金蝶日期或状态的筛选接口");
        if (是状态) {
            const 选项 = 目标状态.map(名 => p.options.filter(x => x.label === 名));
            if (选项.some(o => o.length !== 1)) return 失败("凭证状态选项无法唯一对应");
            p.onChange(选项.map(o => o[0].value));
        } else if (字段 === "历史记账日期") {
            p.onChange(值.split(","));
        } else {
            const 选项 = p.options.filter(x => x.label === 值 && x.compare);
            if (选项.length !== 1) return 失败("凭证日期预设无法唯一对应");
            p.onChange([选项[0].compare]);
        }
        return 成功({});
    }

    function 打开选择() {
        if (["凭证日期预设", "凭证状态", "历史记账日期"].includes(字段)) {
            return 列表筛选命令();
        }
        const 接口 = window.__星瀚页面接口;
        if (字段 === "日报日期范围") {
            const 输入 = 日报日期("起日").输入;
            const 直接范围 = 接口?.组件(输入, p => p.model?.key === "daterange" && typeof p.onChange === "function");
            if (直接范围) {
                直接范围.onChange(值);
                return 成功({});
            }
            const 日期范围 = 接口?.组件(输入, p => Array.isArray(p.value) && p.value.length === 2 &&
                p.value.every(d => typeof d?.clone === "function") && typeof p.onChange === "function");
            if (!日期范围) return 失败("未找到日报日期范围的设置接口");
            const 日期 = 值.split(", ").map((s, i) => {
                const [年, 月, 日] = s.split("-").map(Number);
                return 日期范围.value[i].clone().date(1).year(年).month(月 - 1).date(日);
            });
            日期范围.onChange(日期);
            return 成功({});
        }
        if (["记账截止", "账龄截止"].includes(字段)) {
            const 输入 = 读取(实际字段[字段]).输入;
            const 控件键 = 字段 === "记账截止" ? "bookeddate" : "expiredate";
            const p = 接口?.组件(输入, p => p.model?.key === 控件键 && typeof p.onChange === "function");
            if (!p) return 失败("未找到「" + 字段 + "」的日期设置接口");
            p.onChange(值);
            return 成功({});
        }
        if (字段 === "维度") {
            const 单元格 = [...根.querySelectorAll('td[data-code="fieldname"]')].filter(可见);
            if (单元格.length !== 1 || 文字(单元格[0])) return 失败("维度条件已有别的值，无法安全覆盖");
            if (!按动作(单元格[0])) return 失败("维度编辑入口未找到");
            return 成功({});
        }
        const c = 读取(实际字段[字段]);
        if (!c.输入) return 失败("当前字段的选择输入框未找到");
        if (!选择器动作(c.输入)) return 失败("当前字段没有唯一可用的基础资料查找动作");
        window.__星瀚选择 = {字段, 值};
        return 成功({});
    }

    function 显示历史日期() {
        const c = 读取(["记账日期", "日期"]);
        const 所见 = 文字(c.节点).match(/[0-9]{4}-[0-9]{2}-[0-9]{2}/g);
        return 所见?.length === 2 ? 所见.join(",") : "";
    }

    function 选择() {
        if (字段 === "日报日期范围") {
            return 日报日期("起日").当前 === 任务.起日 && 日报日期("止日").当前 === 任务.止日 ? 成功({}) : null;
        }
        if (["记账截止", "账龄截止"].includes(字段)) {
            return 读取(实际字段[字段]).当前 === 值 ? 成功({}) : null;
        }
        if (字段 === "历史记账日期") return 显示历史日期() === 值 ? 成功({}) : null;
        if (字段 === "凭证日期预设" || 字段 === "凭证状态") {
            const c = 读取(字段 === "凭证日期预设" ? ["记账日期", "日期"] : ["状态"]).当前;
            return (字段 === "凭证状态" ? 状态回显一致(c) : c === 值) ? 成功({}) : null;
        }
        if (字段 === "维度" && !window.__星瀚选择) {
            const i = 根.querySelector('td[data-code="fieldname"] input');
            if (!i || !选择器动作(i)) return null;
            window.__星瀚选择 = {字段, 值};
            return null;
        }
        const state = window.__星瀚选择;
        if (state?.已提交) {
            const 已选 = 字段 === "维度"
                ? [...根.querySelectorAll('td[data-code="fieldname"]')].some(e => 可见(e) && 文字(e) === 值)
                : 读取(实际字段[字段]).当前 === 值;
            if (已选) {
                delete window.__星瀚选择;
                return 成功({});
            }
            return null;
        }
        const 弹窗 = [...document.querySelectorAll(".kd-cq-bill-modal,.kd-cq-modal,[role=dialog]")].filter(可见).at(-1);
        if (!弹窗 || 弹窗 === 层) return null;
        if (state && !state.已清空 && /已选[（(]\s*[1-9]\d*\s*[）)]/.test(弹窗.innerText)) {
            const 清空 = 单词节点(弹窗, ["清空"]);
            if (清空.length === 1 && 按动作(清空[0])) {
                state.已清空 = true;
                return null;
            }
        }
        const rows = [...弹窗.querySelectorAll("tbody tr")].filter(r => 可见(r) &&
            [...r.querySelectorAll("td")].some(td => 文字(td) === 值));
        if (rows.length > 1) return 失败("选择结果有同名记录，无法确认唯一身份");
        if (!rows.length) {
            const 搜索框 = [...弹窗.querySelectorAll("input")].filter(e => 可见(e) &&
                (e.placeholder === "搜索编码/名称" || e.placeholder === "搜索组织编码/名称"));
            if (state && !state.搜索已发起) {
                for (const 查询框 of 搜索框) {
                    const 起点 = performance.now();
                    if (!window.__星瀚页面接口?.快速查询(查询框, 值)) continue;
                    state.搜索已发起 = true;
                    state.搜索起点 = 起点;
                    return null;
                }
            }
            if (state?.搜索已发起 && 弹窗.innerText.includes("暂无数据") &&
                performance.getEntriesByType("resource").some(r => r.startTime >= state.搜索起点 &&
                    r.responseEnd > 0 && /^(commonSearch|search)$/.test(new URL(r.name).searchParams.get("ac")))) {
                return 失败("此组织的「" + 字段 + "」清单没有可选记录");
            }
            return null;
        }
        const box = rows[0].querySelector('input[type="checkbox"],input[type="radio"]');
        if (!box) return 失败("选择列表没有可回读的选中状态");
        if (!box.checked) {
            if (!window.__星瀚页面接口?.勾选行(rows[0], box)) return 失败("基础资料清单未提供可核对的行选择接口");
            return null;
        }
        const 确定 = 单词节点(弹窗, ["确定"]);
        if (确定.length !== 1 || !按动作(确定[0])) return 失败("未找到唯一的选择确认入口");
        window.__星瀚选择 = {字段, 值, 已提交: true};
        return null;
    }

    const 页码属性 = () => {
        const n = [...document.querySelectorAll(".kd-cq-pagination")].filter(可见);
        if (n.length !== 1) return null;
        for (let f = fiber(n[0]), i = 0; f && i < 10; f = f.return, i++) {
            const p = f.memoizedProps;
            if (Number.isInteger(p?.pageSize) && Number.isInteger(p.total) && typeof p.onChange === "function") return p;
        }
        return null;
    };

    function 整理响应(node, st, kind, depth = 0) {
        if (depth > 15 || !node || typeof node !== "object") return;
        if (Array.isArray(node)) {
            for (const n of node.slice(0, 55)) 整理响应(n, st, kind, depth + 1);
            return;
        }
        if (typeof node.a === "string" && /notification|showmessage/i.test(node.a)) {
            const words = JSON.stringify(node.p || "");
            const message = words.match(/[^"\[\],{}]{0,75}(?:无访问权限|没有权限|请先选择|请输入核算维度|查询失败)[^"\[\],{}]{0,35}/);
            if (message) st.错误 = message[0];
        }
        if (Array.isArray(node.rows) && (node.queryId || 列表) && node.datacount != null) {
            if (!列表 && st.查询 && st.查询 !== node.queryId) {
                st.错误 = "分批取数的查询身份发生改变";
                return;
            }
            if (node.queryId) st.查询 = node.queryId;
            if (node.dataindex) {
                if (st.列 && (st.行.size || st.分段.size) &&
                    (Object.keys(st.列).length !== Object.keys(node.dataindex).length ||
                        Object.keys(st.列).some(k => st.列[k] !== node.dataindex[k]))) {
                    st.错误 = "分页表头映射发生变化";
                    return;
                }
                st.列 = node.dataindex;
            }
            if (列表) {
                const page = kind === "setPageIndex" ? st.请求页 : 1;
                if (!page) return;
                if (page === 1) {
                    st.应有 = Number(node.datacount);
                    st.计数上限 = Number(node.limitdatacount) || 100000;
                    st.需实计 = node.isgetrealcount === true || node.isgetrealcount === 1 || st.应有 === st.计数上限;
                }
                st.分段.set(page, node.rows);
            } else {
                const total = Number(node.datacount);
                if (st.行.size && st.应有 !== total) {
                    st.错误 = "分页总行数发生改变";
                    return;
                }
                st.应有 = total;
                const start = Number(node.startIndex || 0);
                for (const [i, row] of node.rows.entries()) {
                    const k = start + i;
                    if (st.行.has(k) && JSON.stringify(st.行.get(k)) !== JSON.stringify(row)) {
                        st.错误 = "重叠页的数据不一致";
                        return;
                    }
                    st.行.set(k, row);
                }
            }
            return;
        }
        for (const [k, x] of Object.entries(node)) if (k !== "rows") 整理响应(x, st, kind, depth + 1);
    }

    function 开始() {
        const check = 设置要求();
        if (check?.错误) return check;
        if (!check?.完成 || check.待设置.length) return 失败("筛选条件未全部生效，停止本次查询");
        if (类别 === "树形列表") {
            return 成功({专用结果: "已打开模式凭证清单。该固定入口只打开清单页面，未完成指定组织范围的导出"});
        }
        if (类别 === "专用") {
            return 成功({专用结果: "已打开对应页面。使用该页提供的只读清单查看可用记录"});
        }
        const current = window.__星瀚取数;
        if (current?.恢复) current.恢复();
        const st = {行: new Map(), 分段: new Map(), 应有: null};
        window.__星瀚取数 = st;
        const previous = window.fetch;
        const hook = async function (...args) {
            const response = await previous.apply(this, args);
            const u = new URL(args[0]?.url || args[0] || location.href, location.href);
            const kind = u.searchParams.get("ac");
            if (u.origin === location.origin && u.searchParams.get("f") === 标识 &&
                /\/form\/(?:batchInvokeAction|invokeAction)\.do$/.test(u.pathname)) {
                const 影像 = kind === "imagereview" && !任务.下载原件 ? st.附件 : null;
                if (影像 && !response.ok) {
                    影像.错误 = response.status === 403 ? "当前账号未取得该影像的访问权限" : "金蝶未完成影像查询";
                    return response;
                }
                if (!response.ok) st.错误 = "查询接口返回异常状态 " + response.status;
                try {
                    const body = await response.clone().json();
                    if (影像) {
                        const 处理 = 拦截影像弹窗(body, 影像);
                        记录附件(body, 影像);
                        if (处理.已拦截) return new Response(JSON.stringify(处理.数据 ?? {}), {
                            status: response.status, headers: {"content-type": "text/json;charset=utf-8"}
                        });
                    } else if (st.附件) 记录附件(body, st.附件);
                    else if (kind === "getRealCount") st.实计已返回 = true;
                    else if (!列表 || ["loadData", "refresh", "commonSearch", "setPageIndex"].includes(kind)) 整理响应(body, st, kind);
                } catch {
                    if (影像) 影像.结果 = "金蝶影像查询响应无法读取";
                }
            }
            return response;
        };
        st.恢复 = () => { if (window.fetch === hook) window.fetch = previous; };
        window.fetch = hook;
        if (列表) {
            const b = [...根.querySelectorAll(".kd-cq-toolbar-item[data-btn-key]")].filter(e => 可见(e) && e.getAttribute("data-btn-key") === "tblrefresh");
            if (b.length !== 1) return 失败("列表刷新按钮未唯一定位");
            const 刷新组件 = window.__星瀚页面接口.工具栏(b[0]);
            if (!刷新组件 || typeof 刷新组件.onClick !== "function") return 失败("列表刷新按钮业务组件未定位");
            if (刷新组件.locked || 刷新组件.model?.locked) return 失败("列表刷新按钮已锁定");
            const 源码 = String(刷新组件.onClick).replace(/\s+/g, " ");
            const 形态 = /^function\s*\(\s*([\w$]+)\s*\)\s*\{\s*([\w$]+)\.handleClick\(\s*([\w$]+)\s*,\s*([\w$]+)\s*\)\s*;?\s*\}$/.exec(源码);
            if (!形态 || 形态[2] === 形态[1] || 形态[3] === 形态[1] || 形态[4] === 形态[1]) return 失败("列表刷新动作形态未核实");
            刷新组件.onClick();
        } else {
            const methods = new Set();
            for (const n of 单词节点(根, ["查询"])) {
                for (let f = fiber(n), i = 0; f && i < 10; f = f.return, i++) {
                    if (typeof f.memoizedProps?.onSearch === "function") methods.add(f.memoizedProps.onSearch);
                }
            }
            if (methods.size !== 1) return 失败("查询动作未唯一定位");
            methods.values().next().value();
        }
        return 成功({});
    }

    function 进度() {
        if (类别 === "树形列表") {
            const 暂无 = document.body.innerText.includes("暂无数据");
            return 成功({专用结果: (暂无 ? "模式凭证清单显示暂无数据。" : "模式凭证清单已打开。") +
                "该固定入口未完成指定组织范围的导出，清单内容请按页面自身条件核对"});
        }
        if (类别 === "专用") {
            return 成功({专用结果: document.body.innerText.includes("暂无数据") ? "当前清单显示暂无数据" : "清单已打开"});
        }
        const s = window.__星瀚取数;
        if (!s) return null;
        if (s.错误) return 失败(s.错误);
        if (类别 === "分析") {
            if (轻分析页()?.contentDocument?.querySelector(".sa-exhibition-table [ktableuimark]")) return 成功({轻分析: true});
            return null;
        }
        if (列表) {
            const p = 页码属性();
            if (s.需实计 && !s.实计已返回 && p?.total >= s.计数上限) return null;
            const 首段 = s.分段.get(1);
            if (首段?.length === 0 && (!p || p.total === 0) &&
                (s.应有 === 0 || (s.需实计 && s.实计已返回 && !p))) {
                s.应有 = 0;
                return s.列 ? 成功({下一页: null}) : 成功({专用结果: "本次查询确认返回零行"});
            }
            if (!p && 首段?.length > 0 &&
                (首段.length === s.应有 || (s.需实计 && s.实计已返回 && 首段.length < s.计数上限))) {
                s.应有 = 首段.length;
                return 成功({下一页: null});
            }
            if (!p || !s.分段.has(1) || (s.请求页 && !s.分段.has(s.请求页))) return null;
            if (s.分段.get(1).length !== Math.min(p.total, p.pageSize)) return null;
            if (p.total === 0) return 成功({下一页: null});
            for (let page = 1; page <= Math.ceil(p.total / p.pageSize); page++) {
                if (!s.分段.has(page)) return 成功({下一页: page});
            }
            return 成功({下一页: null});
        }
        if (s.应有 === null) return null;
        if (s.行.size === s.应有) return 成功({下一页: null});
        if (!s.行.size || (s.请求页 != null && !s.行.has(s.请求页))) return null;
        let 缺行 = 0;
        while (s.行.has(缺行)) 缺行++;
        return 成功({下一页: 缺行});
    }

    function 轻分析页() {
        return [...document.querySelectorAll("iframe")].find(e => {
            const u = new URL(e.src, location.href);
            return u.origin === location.origin && u.pathname.endsWith("/qing/qingControlEntrance.do");
        });
    }

    function 轻分析释放(win) {
        const 钩 = win?.__星瀚导出监听;
        if (!钩) return;
        // 还原全部临时钩子，任何一步失败都不影响页面原有的导出动作。
        try { win.URL.createObjectURL = 钩.创建; } catch (错误) {}
        try { if (钩.点击) win.HTMLAnchorElement.prototype.click = 钩.点击; } catch (错误) {}
        try { 钩.文档?.removeEventListener("click", 钩.监听, true); } catch (错误) {}
        try { win.clearTimeout(钩.定时); } catch (错误) {}
        try { delete win.__星瀚导出监听; } catch (错误) {}
        try { delete win.__星瀚导出证据; } catch (错误) {}
    }

    function 轻分析监听(frame) {
        const win = frame.contentWindow, doc = frame.contentDocument;
        轻分析释放(win);  // 每次确认前清掉旧钩子和旧证据，避免重复安装。
        const 原创建 = win.URL?.createObjectURL, 原点击 = win.HTMLAnchorElement?.prototype?.click;
        if (typeof 原创建 !== "function") return;
        // 只认本次确认之后在本 frame 生成的 Blob 地址，且该地址必须是本次下载锚点的 href。
        const 生成 = new Set(), 地址 = new Set(), 记录 = {地址, 文件名: ""};
        const 记锚 = 锚 => {
            const 目标 = 锚?.href || 锚?.getAttribute?.("href");
            if (typeof 目标 !== "string" || !生成.has(目标)) return;
            地址.add(目标);
            const 名称 = 锚.getAttribute?.("download");
            if (名称) 记录.文件名 = String(名称);
        };
        const 监听 = e => { try { 记锚(e?.target?.closest?.("a") || e?.target); } catch (错误) {} };
        const 钩 = {创建: 原创建, 点击: typeof 原点击 === "function" ? 原点击 : null, 文档: doc, 监听, 定时: null};
        win.__星瀚导出监听 = 钩;
        try {
            win.URL.createObjectURL = function (对象) {
                const 结果 = 原创建.apply(this, arguments);
                try { if (typeof 结果 === "string" && 结果.startsWith("blob:")) 生成.add(结果); } catch (错误) {}
                return 结果;
            };
            // 动态创建、未挂入 DOM 的锚点只能从原型方法拦到；钩子不改变原方法的参数、返回值和异常。
            if (钩.点击) {
                win.HTMLAnchorElement.prototype.click = function () {
                    try { 记锚(this); } catch (错误) {}
                    return 原点击.apply(this, arguments);
                };
            }
            doc.addEventListener("click", 监听, true);
            win.__星瀚导出证据 = 记录;
            // 父页结束或本次放弃时靠短超时自行还原，不给页面留下常驻钩子。
            钩.定时 = win.setTimeout(() => 轻分析释放(win), 60000);
        } catch (错误) {
            轻分析释放(win);  // 装不上就全部还原，本次导出仍由金蝶原生下载完成。
        }
    }

    function 轻分析证据() {
        const win = 轻分析页()?.contentWindow;
        const 记录 = win?.__星瀚导出证据;
        const 地址 = [...(记录?.地址 || [])];
        if (地址.length !== 1) return null;
        const 结果 = 成功({地址: 地址[0], 文件名: 记录.文件名 || ""});
        轻分析释放(win);
        return 结果;
    }

    function 轻分析导出(步骤) {
        const frame = 轻分析页();
        const doc = frame?.contentDocument;
        if (!doc?.querySelector(".sa-exhibition-table [ktableuimark]")) return null;
        const vis = e => e.getClientRects().length && frame.contentWindow.getComputedStyle(e).visibility === "visible";
        const jq = frame.contentWindow.jQuery || frame.contentWindow.$;
        if (typeof jq !== "function" || typeof jq._data !== "function") return 失败("轻分析没有可调用的导出控件接口");
        if (步骤 === "轻分析菜单") {
            const labels = [...doc.querySelectorAll("div,span,button,a")].filter(e => vis(e) &&
                (e.title === "导出/打印" || (e.children.length === 0 && 文字(e) === "导出/打印")));
            const group = [...new Set(labels.map(e => e.closest(".sa-ctrl-tbbtn")).filter(Boolean))];
            if (group.length !== 1) return 失败("找不到轻分析自身的导出菜单");
            const item = group[0];
            const action = jq._data(item, "events")?.mousedown;
            if (action?.length !== 1) return 失败("轻分析的导出菜单命令未唯一定位");
            action[0].handler.call(item, {target: item});
            return 成功({});
        }
        if (步骤 === "轻分析格式") {
            const items = [...doc.querySelectorAll(".sa-ctrl-menu-item")].filter(e => vis(e) && /^EXCEL[\s.]*$/i.test(文字(e)));
            if (items.length !== 1) return null;
            const model = jq(items[0]).data("model");
            if (typeof model?.fireListener !== "function" || !model.isEnabled()) return 失败("轻分析未提供可调用的 Excel 导出命令");
            model.fireListener();
            const 工具 = items[0].ownerDocument.querySelector('.sa-ctrl-tbbtn[title="导出/打印"]');
            if (工具) jq(工具).data("menu")?.hide?.();
            return 成功({});
        }
        if (!doc.body.innerText.includes("导出为Excel")) return null;
        const items = [...doc.querySelectorAll(".sa-ctrl-button")].filter(e => vis(e) && 文字(e) === "确定");
        if (items.length !== 1) return null;
        const action = jq._data(items[0], "events")?.click;
        if (action?.length !== 1) return 失败("轻分析导出确认命令未唯一定位");
        轻分析监听(frame);
        action[0].handler.call(items[0]);
        return 成功({});
    }

    async function 翻页() {
        const s = window.__星瀚取数;
        s.请求页 = 页;
        if (列表) {
            const p = 页码属性();
            if (!p || 页 < 1 || 页 > Math.ceil(p.total / p.pageSize)) return 失败("列表页超出本次查询范围");
            p.onChange(页, p.pageSize);
        } else {
            const bodies = [...document.querySelectorAll(".kd-table-body")].filter(可见);
            const grid = bodies.find(e => [...e.closest(".kd-table").querySelectorAll("th[data-code]")].some(h => h.dataset.code in (s.列 || {})));
            if (!grid) return 失败("当前结果的分批读取区未找到");
            const 读页 = window.__星瀚页面接口?.报表分页接口(grid);
            if (读页) {
                try {
                    const 返回 = await 读页(页, Math.min(200, s.应有 - 页));
                    整理响应(返回, s, "getVirtualData");
                } catch (e) {
                    // 同区间由金蝶自身请求时，等本次响应，避免重复发送。
                    if (!String(e?.message || "").startsWith("dispose action")) return 失败("星瀚报表分批接口未返回结果");
                }
                return 成功({});
            }
            if (grid.scrollHeight <= grid.clientHeight) return 失败("当前报表没有可用的分批接口或滚动加载区");
            grid.scrollTop = Math.min(grid.scrollHeight - grid.clientHeight, Math.ceil(grid.scrollHeight * 页 / s.应有));
            grid.dispatchEvent(new Event("scroll", {bubbles: true}));
        }
        return 成功({});
    }

    const 列清单 = {
        org_name: "核算组织", booktype_name: "账簿类型", period_name: "期间", bookeddate: "记账日期", vouchertype_name: "凭证类型",
        billno: "凭证号", billstatus: "状态", localcur: "本位币", edescription: "分录摘要", account_number: "科目编码",
        account_fullname: "科目名称", account_name: "科目名称", debitlocal: "借方金额", creditlocal: "贷方金额", assgrp: "核算维度",
        maincfitem_number: "主表项目编码", maincfitem_name: "主表项目", maincfassgrp: "主表项目核算维度", maincfamount: "主表项目金额",
        suppcfitem_number: "补充资料编码", suppcfitem_name: "补充资料项目", suppcfamount: "补充资料金额"
    };

    function 列表状态一致(列, rows) {
        if (标识 !== "gl_voucher" || 全部状态.every(名 => 目标状态.includes(名))) return true;
        return "billstatus" in 列 && rows.every(r => {
            const 值 = r[列.billstatus];
            return 目标状态.some(名 => 值 === 名 || 值 === 状态码[名]);
        });
    }

    const 键可靠 = 键 => 键 !== null && 键 !== undefined && 键 !== "" && !/^(?:NaN|undefined|null)$/.test(String(键));
    const 行键组可靠 = 键组 => Array.isArray(键组) && 键组.length > 0 &&
        键组.map(String).every(键可靠) && new Set(键组.map(String)).size === 键组.length;
    const 选集全等 = (目标键组, 已选) => {
        // 与页面接口.选中行键同一门槛：选中集与目标行键组双向集合全等才算已选齐。
        if (!行键组可靠(目标键组) || !Array.isArray(已选)) return false;
        const 选 = 已选.map(String);
        return 选.length === 目标键组.length && new Set(选).size === 选.length &&
            选.every(k => 目标键组.includes(k));
    };

    function 附件诊断(实际凭证号, 已选行键, 允许) {
        const 无效 = (已选行键 || []).filter(k => /^(?:NaN|undefined|null)$/.test(String(k)) ||
            (允许 && !允许.has(String(k))));
        return {
            目标凭证号: 任务.凭证号 || "",
            实际凭证号: 实际凭证号 || "",
            页码: 页码属性()?.current ?? null,
            预期行键: window.__星瀚取数?.附件?.行键组 ?? null,
            实际行键: 已选行键 ?? null,
            无效键个数: 无效.length,
            页面隐藏: document.hidden === true
        };
    }

    function 附件定位() {
        const s = window.__星瀚取数;
        if (!s?.列 || !任务.附件 || 标识 !== "gl_voucher") {
            return {...失败("缺少已经取齐的凭证列表"), 诊断: 附件诊断(null, null, null)};
        }
        const keys = s.列;
        const hit = [];
        for (const [p, rows] of s.分段) {
            if (!列表状态一致(keys, rows)) {
                return {...失败("列表实际凭证状态与任务筛选不一致"), 诊断: 附件诊断(null, null, null)};
            }
            for (const [i, r] of rows.entries()) {
                // 合计行没有凭证主键，与目标同号时不得当作第二处命中。
                if (!r[keys.gl_voucher_id]) continue;
                const 期间 = String(r[keys.period_name] || "").replace("第", "").replace(/年0+/, "年");
                if (r[keys.org_name] === 任务.组织 && r[keys.booktype_name] === 任务.账簿 && 期间 === 任务.期间 &&
                    r[keys.vouchertype_name] === 任务.凭证类型 && String(r[keys.billno]) === 任务.凭证号) {
                    // 显式日期任务下，附件也要核对目标行的实际记账日期，判断与结果查询一致。
                    if (任务.起日 && 任务.止日) {
                        const 值 = r[keys.bookeddate];
                        const 日期 = String(Array.isArray(值) ? 值[0] : 值 || "").slice(0, 10);
                        if (!/^[0-9]{4}-[0-9]{2}-[0-9]{2}$/.test(日期)) {
                            return {...失败("无法核对目标凭证的记账日期"), 诊断: 附件诊断(null, null, null)};
                        }
                        if (日期 < 任务.起日 || 日期 > 任务.止日) {
                            return {...失败("目标凭证记账日期超出本次约定区间"), 诊断: 附件诊断(null, null, null)};
                        }
                    }
                    hit.push({p, i, id: r[keys.gl_voucher_id], 行键: r[keys.rk]});
                }
            }
        }
        if (!hit.length || !hit[0].id || hit.some(x => x.id !== hit[0].id)) {
            return {...失败("当次结果未唯一定位到指定凭证"),
                诊断: 附件诊断(null, hit.map(x => String(x.id ?? "无主键")), null)};
        }
        const 行键组 = hit.map(x => String(x.行键));
        if (!行键组可靠(行键组)) {
            return {...失败("目标凭证行键缺失或重复，无法安全勾选目标行"),
                诊断: 附件诊断(null, 行键组, null)};
        }
        if (new Set(hit.map(x => x.p)).size > 1) {
            // 目标分录行跨页时单页正文核对不了完整选集：带原因隔离，不默认取齐。
            return {...失败("目标凭证的分录行跨页，无法在单页正文完成选行核对"),
                诊断: 附件诊断(null, 行键组, null)};
        }
        s.附件 = {目标: hit[0], 行键组, 结果: null, 诊断: null};
        const pager = 页码属性();
        if (pager?.current !== hit[0].p) pager?.onChange(hit[0].p, pager.pageSize);
        return 成功({});
    }

    function 附件选中() {
        const s = window.__星瀚取数;
        const hit = s?.附件?.目标;
        const pager = 页码属性();
        if (!hit || (pager ? pager.current !== hit.p : hit.p !== 1)) return null;
        const rows = [...document.querySelectorAll("tr[data-rowindex]")].filter(e => e.querySelector('td[data-code="billno"]'));
        const 可见行 = rows.filter(可见);
        const row = (可见行.length ? 可见行 : rows).find(r => Number(r.dataset.rowindex) === hit.i);
        if (!row) {
            const bodies = [...document.querySelectorAll(".kd-table-body")].filter(e => e.querySelector('td[data-code="billno"]'));
            const body = bodies.filter(可见)[0] || bodies[0];
            if (!body) return null;
            const 接口 = window.__星瀚页面接口;
            const 框 = body.querySelector('input[type="checkbox"]');
            // 目标行未卷入正文：选中行键只把选集纠偏到完整目标行键组，完成与否必须等正文行现身核对身份。
            if (框 && 接口?.选中行键) 接口.选中行键(框, hit.行键, s.附件.行键组);
            body.scrollTop = Math.min(body.scrollHeight - body.clientHeight,
                Math.floor(body.scrollHeight * hit.i / s.分段.get(hit.p).length));
            body.dispatchEvent(new Event("scroll", {bubbles: true}));
            return null;
        }
        // 翻页过渡期旧正文可能仍占目标行号（含完全隐藏页）：先核对正文行键与身份，再等表格模型出现完整目标行键组。
        const 实际凭证号 = 文字(row.querySelector('td[data-code="billno"]'));
        const box = row.querySelector('input[type="checkbox"]');
        if (!box) return {...失败("目标凭证没有可读的选择标记"), 诊断: 附件诊断(实际凭证号, null, null)};
        const 表 = window.__星瀚页面接口?.组件?.(box, q => typeof q.primaryKey === "function" &&
            Array.isArray(q.dataSource) && Array.isArray(q.rowSelection?.value) &&
            typeof q.rowSelection.onChange === "function");
        if (!表) return {...失败("无法读取表格的选中状态，不能确认目标凭证已选"), 诊断: 附件诊断(实际凭证号, null, null)};
        const 允许 = new Set(s.附件.行键组);
        const 目标行 = 表.dataSource.filter(r => 允许.has(String(表.primaryKey(r))));
        const 已选 = 表.rowSelection.value.map(String);
        // 正文行的真实 rowKey 必须等于目标行键：旧正文或重复表格同号不同键时一律等待，不按行序号放行。
        if (目标行.length !== s.附件.行键组.length || String(row.dataset?.rowKey ?? "") !== String(hit.行键) ||
            实际凭证号 !== 任务.凭证号 || 文字(row.querySelector('td[data-code="org_name"]')) !== 任务.组织) {
            // 表模型先更新也要等新正文真正出现；行键组未齐或旧正文仍占行时一律等待，不按行号选行。
            s.附件.诊断 = 附件诊断(实际凭证号, 已选, 允许);
            return null;
        }
        // 选中集必须与完整目标行键组双向集合全等；子集、重复键、其他凭证或无效键都要重选。
        if (!选集全等(s.附件.行键组, 已选)) {
            if (表.rowSelection.isDisabled?.(目标行[0])) {
                return {...失败("列表当前选中包含其他凭证，且无法安全重选到目标凭证"),
                    诊断: 附件诊断(实际凭证号, 已选, 允许)};
            }
            const 键组 = 目标行.map(r => 表.primaryKey(r));
            // 第三参数与页面原生复选框回调同型：本次操作的行键列表，不传整行对象。
            表.rowSelection.onChange(键组, 键组[键组.length - 1], 键组, "check");
            return null;
        }
        return 成功({});
    }

    function 附件入口() {
        const group = [...document.querySelectorAll('[data-btn-key="viewinvoice"]')].filter(e => 可见(e) && 文字(e) === "查看发票");
        const 接口 = window.__星瀚页面接口;
        const 工具 = group.length === 1 && 接口.工具栏(group[0]);
        if (!工具) return 失败("当前凭证的附件命令未唯一定位");
        if (任务.附件 === "发票") 工具.onClick();
        else {
            const 是回单 = 任务.附件 === "回单";
            if (!接口.工具栏子项(工具, 是回单 ? "showelecreceipt" : "imagereview", 是回单 ? "查看回单" : "查看影像")) {
                return 失败("未找到金蝶当前凭证的附件查看命令");
            }
        }
        return 成功({});
    }

    function 拦截影像弹窗(数据, state) {
        let 已拦截 = false, 有入口 = false;
        function 是影像入口(值) {
            if (typeof 值 === "string") {
                try {
                    const u = new URL(值, 路径);
                    return /^https?:$/.test(u.protocol) && !u.username && !u.password && !u.hash &&
                        /^\/imgsys-web\/third\/imgapprove\/?$/.test(u.pathname) && u.searchParams.getAll("userKey").some(k => k.trim());
                } catch { return false; }
            }
            return 值 && typeof 值 === "object" && Object.values(值).some(是影像入口);
        }
        function 过滤(值) {
            if (!值 || typeof 值 !== "object") return 值;
            if (值.a === "openUrl") {
                已拦截 = true;
                有入口 ||= 是影像入口(值.p);
                return undefined;
            }
            if (Array.isArray(值)) return 值.map(过滤).filter(项 => 项 !== undefined);
            return Object.fromEntries(Object.entries(值).map(([键, 项]) => [键, 过滤(项)]));
        }
        const 处理 = 过滤(数据);
        if (有入口) state.结果 = "当前凭证存在关联影像，如需自动下载原件请在任务中开启下载原件";
        else if (已拦截) state.结果 = "金蝶未返回可核实的凭证影像入口";
        return {已拦截, 数据: 处理};
    }

    function 记录附件(n, state, depth = 0) {
        if (!n || typeof n !== "object" || depth > 12) return;
        if (Array.isArray(n)) {
            for (const i of n.slice(0, 35)) 记录附件(i, state, depth + 1);
            return;
        }
        const v = n.p ? JSON.stringify(n.p) : "";
        if (/notification|message/i.test(n.a || "")) {
            if (v.includes("没有关联的电子回单")) state.结果 = "当前凭证的上游单据没有关联电子回单";
            if (/无影像|没有影像/.test(v) && !state.结果) state.结果 = "当前凭证的影像入口提示无影像";
            if (/没有关联的发票|没有关联发票|未关联发票|无关联发票|未获取到有效发票信息|没有获取到有效发票信息|无有效发票信息/.test(v) && !state.结果) state.结果 = "该凭证无关联发票";
            if (/无访问权限|没有(?:访问)?权限|无权限/.test(v)) state.错误 = "当前账号未取得该附件的访问权限";
        }
        if (n.a === "showForm") {
            if (v.includes('"formId":"sim_vatinvoice"')) state.结果 = "已打开当前凭证的发票查询，原件下载需核对当前票面提供的入口";
            if (v.includes('"formId":"rim_view_invoice"')) state.结果 = "已打开当前凭证的报账发票视图，如需自动保存票面请在任务中开启保存票面";
            if (v.includes('"formId":"bos_printpreview"') && v.includes("联查回单")) state.结果 = "已打开联查回单，尚未取得可校验的回单文件";
        }
        for (const [k, x] of Object.entries(n)) if (k !== "rows") 记录附件(x, state, depth + 1);
    }

    function 结果() {
        const st = window.__星瀚取数;
        try {
            if (!st?.列) return 失败("缺少当前查询的表头映射");
            const total = 列表 ? 页码属性()?.total ?? st.应有 : st.应有;
            const raw = 列表 ? [...st.分段.entries()].sort((a,b) => a[0] - b[0]).flatMap(([,p]) => p)
                : Array.from({length: total}, (_, i) => st.行.get(i));
            if (raw.length !== total || raw.some(r => !Array.isArray(r))) return 失败("没有取齐本次查询的实际行");
            if (列表) {
                if (!列表状态一致(st.列, raw)) return 失败("列表实际凭证状态与任务筛选不一致");
                const 核实 = ["org_name", "period_name"].every(k => k in st.列) && (!任务.账簿 || "booktype_name" in st.列);
                if (核实 && 标识 === "gl_cashflowlist" && 任务.期间 && raw.some(r =>
                    r[st.列.period_name]?.replace("第", "").replace(/年0+/, "年") !== 任务.期间)) {
                    return 失败("现流明细每项任务只能核对一个会计期间，本次结果含其他期间；请按会计期间拆分任务，或改用页面原生日期范围导出");
                }
                if (!核实 || raw.some(r => r[st.列.org_name] !== 任务.组织 ||
                    (任务.期间 && r[st.列.period_name]?.replace("第", "").replace(/年0+/, "年") !== 任务.期间) ||
                    (任务.账簿 && r[st.列.booktype_name] !== 任务.账簿))) return 失败("列表回读组织、账簿或期间与任务不一致");
                if (任务.起日 && 任务.止日 && raw.some(r => {
                    const v = r[st.列.bookeddate];
                    const d = String(Array.isArray(v) ? v[0] : v || "").slice(0, 10);
                    return !/^[0-9]{4}-[0-9]{2}-[0-9]{2}$/.test(d) || d < 任务.起日 || d > 任务.止日;
                })) return 失败("列表实际记账日期超出本次约定区间");
                const keys = new Set(raw.map(r => r[st.列.rk]));
                if (keys.size !== total) return 失败("列表分批结果包含重复行");
            }
            const heads = 列表 ? Object.entries(列清单) : [...new Map([...document.querySelectorAll("th[data-code]")]
                .filter(可见).map(e => [e.dataset.code, 文字(e)])).entries()];
            const columns = heads.filter(([k,h]) => k in st.列 && h);
            return {total, columns, rows: raw.map(r => columns.map(([key]) => r[st.列[key]]))};
        } finally {
            st?.恢复?.();
        }
    }

    switch (动作) {
        case "准备": return 设置要求();
        case "打开选择": return 打开选择();
        case "选择": return 选择();
        case "开始": return 开始();
        case "进度": return 进度();
        case "翻页": return 翻页();
        case "结果": return 结果();
        case "附件定位": return 附件定位();
        case "附件选中": return 附件选中();
        case "附件入口": return 附件入口();
        case "附件结果": {
            const state = window.__星瀚取数?.附件;
            if (state?.错误) return 失败(state.错误);
            return state?.结果 ? 成功({专用结果: state.结果}) : null;
        }
        case "附件诊断":
            return 成功({诊断: window.__星瀚取数?.附件?.诊断 ?? null});
        case "轻分析菜单":
        case "轻分析格式":
        case "轻分析确认": return 轻分析导出(动作);
        case "轻分析证据": return 轻分析证据();
        default: return 失败("程序收到未知的页面动作");
    }
}
