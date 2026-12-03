async function (动作, 参数) {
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
    if (location.href === "about:blank") return null;
    if (动作 === "下载票面") {
        if (!票面地址(location.href) || 当前.href !== new URL(参数.地址).href) {
            return 错误("后台标签与当前发票票面地址不符");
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
        const bytes = new Uint8Array(await blob.slice(参数.起点, 参数.起点 + 256 * 1024).arrayBuffer());
        let s = "";
        for (let i = 0; i < bytes.length; i += 8192) s += String.fromCharCode(...bytes.subarray(i, i + 8192));
        return {内容: btoa(s)};
    }
    if (当前.pathname !== "/ierp/index.html" || 当前.searchParams.get("billFormId") !== "gl_voucher") {
        return 错误("发票查询须在当前已选凭证的列表页执行");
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
    function 安装监听(状态) {
        const old = window.fetch;
        window.fetch = async function (...args) {
            const r = await old.apply(this, args);
            const 地址 = typeof args[0] === "string" ? args[0] : args[0]?.url;
            if (!地址) return r;
            const u = new URL(地址, location.href);
            if (u.origin !== location.origin || !/\/ierp\/form\/(?:batchInvokeAction|invokeAction)\.do$/.test(u.pathname)) return r;
            const f = u.searchParams.get("f"), ac = u.searchParams.get("ac");
            if (!["gl_voucher", "sim_vatinvoice", "sim_invoice_show", "rim_view_invoice"].includes(f)) return r;
            if (f === "rim_view_invoice") {
                状态.错误 = "当前凭证打开的是报账发票视图（rim_view_invoice），固定入口暂仅自动保存发票查询清单（sim_vatinvoice）的票面";
                return r;
            }
            try {
                const d = await r.clone().json();
                if (f === "gl_voucher" && ["viewinvoice", "entryRowClick"].includes(ac)) {
                    const 提示 = JSON.stringify(d);
                    if (/没有关联的发票|没有关联发票|未关联发票|无关联发票/.test(提示)) 状态.无关联 = true;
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
