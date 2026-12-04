async function (动作, 参数) {
    const 是过渡页 = href => !href || href === "about:blank" ||
        /^chrome-extension:\/\/[^/]+\/idle\.html(?:[?#]|$)/i.test(href) ||
        /^(?:edge|chrome):\/\/newtab\/?$/i.test(href);
    if (是过渡页(location.href)) return null;
    const 可见 = e => Boolean(e?.getClientRects().length && getComputedStyle(e).visibility === "visible");
    const 文字 = e => (e?.innerText || "").trim();
    const 完成 = 数据 => ({完成: true, ...数据});
    const 错误 = 信息 => ({错误: 信息});
    const 当前 = new URL(location.href);
    const 接口 = window.__星瀚页面接口;
    const 票面地址 = v => {
        if (typeof v !== "string" || !/^https?:\/\//i.test(v)) return false;
        const u = new URL(v);
        return !u.username && !u.password && /^\/rpa\/free\/preview\/.+/i.test(u.pathname);
    };
    if (动作 === "下载票面") {
        if (!票面地址(location.href) || 当前.href !== new URL(参数.地址).href) {
            return 错误("后台页面身份不符，后台标签与当前发票票面地址不符");
        }
        try {
            const r = await fetch(当前.href, {credentials: "same-origin", redirect: "error",
                cache: "force-cache", signal: AbortSignal.timeout(22000)});
            const mime = (r.headers.get("content-type") || "").split(";")[0].trim().toLowerCase();
            const 格式 = {"application/pdf": "pdf", "image/jpeg": "jpg", "image/png": "png",
                "image/tiff": "tif", "image/webp": "webp"}[mime];
            if (!r.ok || !格式) return 错误("票面地址未返回 PDF 或可读取的票面图片");
            window.__星瀚票面文件 = await r.blob();
            return 完成({大小: window.__星瀚票面文件.size, 格式});
        } catch {
            return 错误("浏览器未能读取金蝶返回的票面文件");
        }
    }
    if (动作 === "读取票面文件") {
        const blob = window.__星瀚票面文件;
        if (!blob) return 错误("当前票面尚未下载");
        const 块大小 = Number.isInteger(参数.块大小) && 参数.块大小 > 0 ? Math.min(参数.块大小, 512 * 1024) : 256 * 1024;
        const bytes = new Uint8Array(await blob.slice(参数.起点, 参数.起点 + 块大小).arrayBuffer());
        let s = "";
        for (let i = 0; i < bytes.length; i += 8192) s += String.fromCharCode(...bytes.subarray(i, i + 8192));
        return {内容: btoa(s)};
    }
    if (当前.pathname !== "/ierp/index.html" || 当前.searchParams.get("billFormId") !== "gl_voucher") {
        return 错误("后台页面身份不符，发票查询须在当前已选凭证的列表页执行");
    }
    function 查找(值, 判断, 结果 = []) {
        if (!值 || typeof 值 !== "object") return 结果;
        if (判断(值)) 结果.push(值);
        for (const [键, 项] of Object.entries(值)) if (键 !== "rows") 查找(项, 判断, 结果);
        return 结果;
    }
    function 可见窗(标题) {
        return [...document.querySelectorAll(".kd-cq-bill-modal")]
            .filter(e => 可见(e) && 文字(e).split("\n").some(行 => 行.trim() === 标题));
    }
    function 报账下载地址(地址) {
        if (typeof 地址 !== "string") return null;
        try {
            const u = new URL(地址, 当前.href);
            if (u.origin === location.origin && u.pathname === "/ierp/attachment/download.do" &&
                u.searchParams.get("path") && !u.username && !u.password) return u.href;
        } catch {}
        return null;
    }
    function 记录报账响应(报账, 数据) {
        const 字段 = new Map(查找(数据, o => o.a === "u" && Array.isArray(o.p))
            .flatMap(o => o.p).filter(o => typeof o?.k === "string").map(o => [o.k, o]));
        const 数量 = 字段.get("invoice_count")?.text;
        if (/^[0-9]+$/.test(数量) && Number.isSafeInteger(Number(数量))) 报账.应有 = Number(数量);
        const serialNo = 字段.get("v_serial_no")?.v;
        if (typeof serialNo !== "string" || !serialNo || (报账.待切换 &&
            (!报账.待切换.endsWith(serialNo) || serialNo === 报账.当前?.serialNo))) return;
        const 键 = [...字段.keys()].find(k => /^l_key_[1-5]$/.test(k) && 字段.get(k).text === "发票号码");
        const 号码 = 键 && 字段.get("l_value_" + 键.at(-1))?.text;
        const 票号 = typeof 号码 === "string" ? 号码.trim() : "";
        const 文件列表 = 字段.get("invoice_customcontrolap");
        if (票号 && !文件列表) return;
        const list = 文件列表?.v?.list;
        const 文件组 = Array.isArray(list) ? list.map(o => ({downloadUrl: 报账下载地址(o?.downloadUrl), fileName: o?.fileName})) : [];
        报账.当前 = {serialNo, 票号, 文件组};
    }
    function 读取报账清单(报账) {
        const 回报 = 票号 => 完成({票号, 模式: "rim"});
        const {应有, 当前, 已读} = 报账;
        if (应有 === 0) return 回报([]);
        if (应有 === undefined || !当前) return null;
        if (报账.待切换 && !报账.待切换.endsWith(当前.serialNo)) return null;
        if (!当前.票号) return 错误("报账发票缺少发票号码");
        if (!当前.文件组.length || 当前.文件组.some(o => !o.downloadUrl)) return 错误("报账发票缺少有效的同源下载链接");
        if (应有 === 1) {
            已读.set(当前.serialNo, 当前);
            return 回报([当前.票号]);
        }
        const 各窗卡片 = [...document.querySelectorAll(".kd-cq-bill-modal")].filter(可见)
            .map(e => [...e.querySelectorAll('[id^="typeflexpanel1_"]')].filter(可见)).filter(o => o.length);
        if (各窗卡片.length > 1) return 错误("无法唯一确定本次凭证的报账发票弹窗");
        const 卡片 = 各窗卡片[0];
        if (卡片?.length !== 应有) return null;
        const 命中 = 卡片.filter(e => e.id.endsWith(当前.serialNo));
        if (命中.length !== 1) return 错误("报账发票流水号无法唯一对应当前卡片");
        const 当前卡片 = 命中[0].id;
        if ([...已读].some(([id, 项]) => id !== 当前卡片 && 项.票号 === 当前.票号)) {
            return 错误("报账发票卡片存在重复票号，无法核实文件归属");
        }
        已读.set(当前卡片, 当前);
        报账.待切换 = null;
        const 下一张 = 卡片.find(e => !已读.has(e.id));
        if (!下一张) return 回报(卡片.map(e => 已读.get(e.id).票号));
        for (let e = 下一张; e && !e.matches?.(".kd-cq-bill-modal"); e = e.parentElement) {
            const p = 接口.属性节点(e);
            if (typeof p?.onClick !== "function") continue;
            报账.待切换 = 下一张.id;
            p.onClick({type: "click", target: 下一张, currentTarget: e, nativeEvent: {target: 下一张},
                preventDefault() {}, stopPropagation() {}});
            return null;
        }
        return 错误("未定位到下一张报账发票卡片的切换动作");
    }
    function 安装监听(状态) {
        const old = window.fetch;
        window.fetch = async function (...args) {
            const r = await old.apply(this, args);
            const 地址 = args[0]?.url || args[0];
            if (!地址) return r;
            const u = new URL(地址, location.href);
            if (u.origin !== location.origin || !/\/ierp\/form\/(?:batchInvokeAction|invokeAction)\.do$/.test(u.pathname)) return r;
            const f = u.searchParams.get("f"), ac = u.searchParams.get("ac");
            if (!["gl_voucher", "sim_vatinvoice", "sim_invoice_show", "rim_view_invoice"].includes(f)) return r;
            if (f === "rim_view_invoice") {
                状态.报账 ??= {已读: new Map()};
                try {
                    if (!r.ok) 状态.错误 = "金蝶未完成报账发票查询";
                    else 记录报账响应(状态.报账, await r.clone().json());
                } catch {
                    状态.错误 = "金蝶报账发票查询响应无法读取";
                }
                return r;
            }
            try {
                const d = await r.clone().json();
                if (f === "gl_voucher" && ["viewinvoice", "entryRowClick"].includes(ac)) {
                    const 提示 = JSON.stringify(d);
                    if (/没有关联的发票|没有关联发票|未关联发票|无关联发票|未获取到有效发票信息|没有获取到有效发票信息|无有效发票信息/.test(提示)) 状态.无关联 = true;
                    if (/无访问权限|没有权限/.test(提示)) 状态.错误 = "当前账号无权读取此凭证的关联发票";
                }
                if (f === "sim_vatinvoice" && ["loadData", "setPageIndex"].includes(ac)) {
                    const blocks = 查找(d, o => Array.isArray(o.rows) && Number.isInteger(o.dataindex?.invoiceno));
                    if (blocks.length === 1) {
                        const b = blocks[0], 页 = ac === "loadData" ? 1 : 状态.请求页;
                        状态.页.set(页, b.rows.map(r => String(r[b.dataindex.invoiceno] || "").trim()));
                        状态.应有 = Number(b.datacount);
                    }
                }
                if (f === "sim_invoice_show" && ac === "loadData" && 状态.正在打开) {
                    const 项目 = 查找(d, o => 票面地址(o.v));
                    状态.地址 = [...new Set(项目.map(o => o.v))];
                }
            } catch {}
            return r;
        };
    }
    function 读页码(窗) {
        const el = 窗?.querySelector(".kd-cq-pagination");
        return 接口.组件(el, p => Number.isInteger(p.current) && Number.isInteger(p.pageSize) &&
            Number.isInteger(p.total) && typeof p.onChange === "function");
    }
    if (动作 === "读取发票清单" && !window.__星瀚发票清单) {
        const 按钮 = [...document.querySelectorAll('[data-btn-key="viewinvoice"]')].filter(e => 可见(e) && 文字(e) === "查看发票");
        const 命令 = 按钮.length === 1 && 接口.工具栏(按钮[0]);
        if (!命令) return 错误("未定位到金蝶当前凭证的发票查询接口");
        window.__星瀚发票清单 = {页: new Map()};
        安装监听(window.__星瀚发票清单);
        命令.onClick();
        return null;
    }
    const 状态 = window.__星瀚发票清单;
    if (!状态) return 错误("请先读取本次凭证的发票清单");
    if (动作 === "关闭票面") {
        if (状态.报账) {
            delete window.__星瀚票面文件;
            return 完成({});
        }
        const 显示 = 可见窗("查看发票");
        if (!显示.length) {
            状态.正在打开 = null;
            状态.地址 = null;
            状态.横滚步 = null;
            return 完成({});
        }
        const n = 显示.length === 1 && 显示[0].querySelector("i.kdfont-guanbi8");
        const p = n && 接口.属性节点(n);
        if (typeof p?.onClick !== "function") return 错误("无法定位当前票面的关闭动作");
        p.onClick({stopPropagation() {}, preventDefault() {}});
        return null;
    }
    if (状态.错误) return 错误(状态.错误);
    if (状态.报账) {
        if (动作 === "读取发票清单") return 读取报账清单(状态.报账);
        if (动作 === "下载报账票面") {
            delete window.__星瀚票面文件;
            const {应有, 已读} = 状态.报账;
            if (已读.size !== 应有) return 错误("本次凭证的报账发票清单尚未读齐");
            const 发票 = [...已读.values()].find(o => o.票号 === 参数.票号);
            const 序号 = 参数.文件序号 ?? 0;
            const 地址 = Number.isInteger(序号) && 报账下载地址(发票?.文件组[序号]?.downloadUrl);
            if (!地址) return 错误("未找到有效的报账发票原件下载链接");
            try {
                const r = await fetch(地址, {credentials: "same-origin", redirect: "error", signal: AbortSignal.timeout(60000)});
                if (!r.ok) return 错误("金蝶未返回报账发票原件");
                const blob = await r.blob();
                window.__星瀚票面文件 = blob;
                return 完成({大小: blob.size, 数量: 发票.文件组.length});
            } catch {
                return 错误("浏览器未能读取金蝶返回的报账发票原件");
            }
        }
        return 错误("未识别的报账发票动作");
    }
    const 各窗 = 可见窗("发票查询");
    if (各窗.length > 1) return 错误("存在多个发票清单，无法核实与当前凭证的绑定");
    const 窗 = 各窗[0];
    if (动作 === "读取发票清单") {
        if (状态.无关联) return 完成({票号: []});
        if (!状态.页.size) return null;
        const 全部 = [...状态.页.values()].flat();
        if (全部.length < 状态.应有) {
            const pager = 读页码(窗);
            if (!pager || !状态.页.has(状态.请求页 || 1)) return null;
            const 下一页 = 状态.页.size + 1;
            if (下一页 > Math.ceil(pager.total / pager.pageSize)) return 错误("发票清单行数和分页不一致");
            状态.请求页 = 下一页;
            pager.onChange(下一页, pager.pageSize);
            return null;
        }
        if (全部.length !== 状态.应有 || 全部.some(x => !x)) return 错误("关联发票清单存在不完整的票号");
        return 完成({票号: [...new Set(全部)]});
    }
    if (动作 === "打开票面") {
        if (状态.正在打开 === 参数.票号) {
            if (!状态.地址) return null;
            if (状态.地址.length !== 1) return 错误("发票未返回唯一的票面文件地址");
            return 完成({地址: 状态.地址[0]});
        }
        const 页码 = [...状态.页].find(([, 票号]) => 票号.includes(参数.票号))?.[0];
        if (!页码 || !窗) return 错误("当前凭证的发票清单中未找到该票号");
        const pager = 读页码(窗);
        if (pager && pager.current !== 页码) {
            if (状态.请求页 !== 页码) {
                状态.请求页 = 页码;
                pager.onChange(页码, pager.pageSize);
            }
            return null;
        }
        const 命中 = [...窗.querySelectorAll('td[data-code="invoiceno"] .link-cell-content')]
            .filter(e => 可见(e) && 文字(e) === 参数.票号);
        if (命中.length > 1) return 错误("列表显示多个相同票号，需核实票面归属");
        if (!命中.length) {
            const 横向 = 窗.querySelector(".kd-sticky-scroll");
            if (横向?.clientWidth > 0) {
                const 末端 = Math.max(0, 横向.scrollWidth - 横向.clientWidth);
                if (横向.scrollLeft >= 末端 && 状态.横滚步?.票号 === 参数.票号 && 状态.横滚步.位置 === 末端) {
                    return 错误("横向滚动已到末端，未找到本次凭证的发票号码");
                }
                const 步长 = Math.max(200, Math.floor(横向.clientWidth * 0.7));
                横向.scrollLeft = Math.min(末端, 横向.scrollLeft + 步长);
                状态.横滚步 = {票号: 参数.票号, 位置: 横向.scrollLeft};
            }
            return null;
        }
        const p = 接口.属性节点(命中[0]);
        if (typeof p?.onClick !== "function") return 错误("发票号码未提供可用的票面打开接口");
        状态.正在打开 = 参数.票号;
        状态.地址 = null;
        p.onClick({stopPropagation() {}});
        return null;
    }
    return 错误("未识别的发票动作");
}
