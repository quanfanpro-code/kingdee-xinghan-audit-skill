function (动作, 参数) {
    const 可见 = e => Boolean(e?.getClientRects().length && getComputedStyle(e).visibility === "visible");
    const 文字 = e => (e?.innerText || "").trim();
    const 失败 = 错误 => ({错误});
    const 是过渡页 = href => !href || href === "about:blank" ||
        /^chrome-extension:\/\/[^/]+\/idle\.html(?:[?#]|$)/i.test(href) ||
        /^(?:edge|chrome):\/\/newtab\/?$/i.test(href);
    if (是过渡页(location.href)) return {错误: "后台页面身份不符，检查登录和业务入口"};
    const 单词节点 = (root, labels, selector = "div,span,button,a") =>
        [...root.querySelectorAll(selector)].filter(e => 可见(e) && labels.includes(文字(e))
            && ![...e.children].some(x => 可见(x) && 文字(x) === 文字(e)));
    const 分页属性 = () => {
        const n = [...document.querySelectorAll(".kd-cq-pagination")].filter(可见);
        if (n.length !== 1) return null;
        for (let f = n[0]?.[Object.keys(n[0] || {}).find(k => /^__react(?:Fiber|InternalInstance)/.test(k))],
            i = 0; f && i < 10; f = f.return, i++) {
            const p = f.memoizedProps;
            if (Number.isInteger(p?.pageSize) && Number.isInteger(p.total) && typeof p.onChange === "function") return p;
        }
        return null;
    };
    const 业务确认方法 = e => {
        // 真机证据（20:28 独立定位）：确认组件实例的 buttonClick 在 fiber.stateNode 上，
        // memoizedProps 只有元数据 isConfirm/confirmType/buttonType（props 没有该方法）；
        // 共享“组件”助手只读 memoizedProps，因此此处自带从目标按钮向上的有界遍历：
        // 元数据严格匹配现场 0/1（含其字符串表示，非布尔、非模糊判定），方法核验用
        // 同一 fiber 的 stateNode.buttonClick；按钮零参回调取自身 fiber 的
        // memoizedProps.onClick（实测存在），不假定 __reactProps 辅助器有返回，
        // 不拼装任意其他 fiber 的方法。只接受唯一正确的 Yes 单语句纯转调，
        // 拒绝额外副作用、取消与未知形态。
        const f = e?.[Object.keys(e || {}).find(k =>
            k.startsWith("__reactFiber") || k.startsWith("__reactInternalInstance"))] || null;
        const 回调 = f?.memoizedProps?.onClick;
        if (typeof 回调 !== "function" || 回调.length !== 0) return null;
        const 源码 = Function.prototype.toString.call(回调).replace(/\s+/g, "");
        if (!/^function\(\)\{return[^;{},]{0,80}\.buttonClick\([^;{},]{0,80}MESSAGE_BTN_KEY\.Yes\);?\}$/.test(源码)) {
            return null;
        }
        for (let 当前 = f, 层 = 0; 当前 && 层 < 36; 当前 = 当前.return, 层++) {
            const p = 当前.memoizedProps;
            const 相符 = (v, 值) => v === 值 || v === String(值);
            if (相符(p?.isConfirm, true) && 相符(p?.confirmType, 0) && 相符(p?.buttonType, 1) &&
                typeof 当前.stateNode?.buttonClick === "function") {
                return 回调;
            }
        }
        return null;
    };
    // 查询值指纹（FNV-1a 32 位，UTF-8 字节），与 Python 侧令牌哈希一致；只回传指纹，不外传带参数地址。
    const 哈希 = 值 => {
        let h = 0x811c9dc5;
        for (const b of new TextEncoder().encode(String(值))) {
            h ^= b;
            h = Math.imul(h, 0x01000193) >>> 0;
        }
        return h.toString(16).padStart(8, "0");
    };
    if (动作 === "读总数") {
        // 查询一次：先复用固定“准备”重读当前筛选，再读分页组件实计 total；占位 100000 不作总数。
        const fixed = window.__星瀚固定动作;
        if (typeof fixed !== "function") return {错误: "固定取数动作未安装，无法核对筛选与总数"};
        const 回读 = fixed({动作: "准备", 任务: 参数.任务, 标识: 参数.标识, 类别: 参数.取数类别});
        if (!回读) return null;
        if (回读.错误) return 回读;
        if (!回读.完成 || (回读.待设置 || []).length)
            return {错误: "导出前筛选回读不一致：" +
                (回读.待设置 || []).map(c => c?.字段 ?? "?").join("、")};
        const st = window.__星瀚取数;
        if (st?.错误) return {错误: String(st.错误)};
        if (!st?.列 || !st?.分段?.has(1)) return null;   // 首屏数据或表头映射未就绪
        const p = 分页属性();
        const 首段 = st.分段.get(1);
        const 上限 = Number(st.计数上限) || 100000;
        if (p && p.total >= 上限 && st.需实计 && !st.实计已返回) return null;   // 等金蝶回填实计总数
        if (!p) {
            if (!首段.length && (st.应有 === 0 || (st.需实计 && st.实计已返回)))
                return {错误: "本次查询确认为零行，没有可导出的序时账数据"};
            if (!首段.length || 首段.length !== st.应有) return null;   // 单页结果未稳定
            return {完成: true, total: 首段.length, 每页: null, 总数依据: "无分页组件，按单页实计"};
        }
        if (首段.length !== Math.min(p.total, p.pageSize)) return null;   // total 与首屏实数据未对齐
        if (p.total === 0) return {错误: "本次查询确认为零行，没有可导出的序时账数据"};
        if (p.total >= 上限 && !(st.需实计 && st.实计已返回))
            return {错误: "分页总数 " + p.total + " 达到计数上限 " + 上限 + "，未取得业务实计总数"};
        return {完成: true, total: p.total, 每页: p.pageSize,
            总数依据: p.total >= 上限 ? "分页组件total（实计已返回，达到计数上限）" : "分页组件total"};
    }
    if (动作 === "列表导出") {
        const 组 = [...document.querySelectorAll('[data-btn-key="baritemap"]')].filter(可见);
        if (组.length !== 1) return 失败("导出入口未唯一定位");
        const 工具 = window.__星瀚页面接口?.组件(组[0],
            p => Array.isArray(p.dropDownItems) && typeof p.onDropDownClick === "function");
        if (!工具) return 失败("导出入口未唯一定位");
        const 项组 = 工具.dropDownItems.filter(x => x?.key === "exportbylist" &&
            /按列表导出/.test(String(x.title ?? x.label ?? "")));
        if (项组.length !== 1) {
            return 失败("导出入口未唯一定位（工具栏子项：" +
                工具.dropDownItems.map(x => String(x?.key ?? "?")).join("、") + "）");
        }
        // 调用页面真实的按列表导出业务回调（opk=exportlistbyselectfields）；确认另由“导出确认”在监听就位后触发。
        工具.onDropDownClick(项组[0].key, 项组[0].opk);
        return {完成: true, 导出项: 项组[0].key, opk: String(项组[0].opk ?? "")};
    }
    if (动作 === "导出确认") {
        const 弹窗 = [...document.querySelectorAll(".kd-cq-bill-modal,.kd-cq-modal,[role=dialog]")]
            .filter(可见).at(-1);
        const 诊断 = {弹窗: 0, 确定: 0, 确认弹窗内容: "", 业务确认接口: "待核实",
            调用次数: 0, DOM点击次数: 0};
        if (!弹窗) {
            window.__星瀚序时账确认诊断 = 诊断;
            return null;
        }
        诊断.弹窗 = 1;
        诊断.确认弹窗内容 = 文字(弹窗).slice(0, 30);
        const 确定 = 单词节点(弹窗, ["确定"]);
        if (!确定.length) {
            window.__星瀚序时账确认诊断 = 诊断;
            return null;
        }
        诊断.确定 = 1;
        if (确定.length !== 1) return 失败("未找到唯一的导出确认入口");
        // 现场证据（确认框业务回调精查 2026-12-10）：唯一末级「确定」绑定零参回调
        // function(){return n.buttonClick(h.MESSAGE_BTN_KEY.Yes)}；所属确认组件
        // isConfirm=true、confirmType=0、buttonType=1 且实例有 buttonClick。仅当弹窗为
        // 该导出确认内容且回调/组件与此形态一致时，直接调用该零参薄封装——不传事件、
        // 不触发 DOM 点击，枚举由闭包原厂传入，不猜值不硬编码；未知/取消/其他事件处理
        // 函数一律零调用并给诊断。调用成功不代表已下载，归属仍由监听、响应标识与文件校验闭环。
        const 方法 = 业务确认方法(确定[0]);
        if (!文字(弹窗).includes("确定是否导出")) {
            window.__星瀚序时账确认诊断 = 诊断;
            return {错误: "导出确认暂缓：当前弹窗不是已核实的导出确认内容，保持零调用",
                待核实业务确认接口: true, 诊断};
        }
        if (typeof 方法 !== "function") {
            window.__星瀚序时账确认诊断 = 诊断;
            return {错误: "导出确认暂缓：确认按钮回调与已核实的业务形态不符"
                + "（需为零参转调 buttonClick(MESSAGE_BTN_KEY.Yes) 的确认组件），"
                + "保持零调用，需现场核对该回调身份",
                待核实业务确认接口: true, 诊断};
        }
        if (!window.__星瀚序时账导出监视?.已建立) {
            // 取件监视（现场证据 20:38：真实下载是本次确认后在同一自有页新挂入/更新的
            // IFRAME，src 为同源 /ierp/attachment/download.do；fetch 响应里的任意字符串
            // 不是 URL，不再采集）。安装时先快照旧 iframe 作为基线；只白名单同源已核验
            // 下载路径的新增或 src 真正变化的 iframe，同一地址重复观察去重。监听由
            // “监视收尾”或十分钟自超时退出，不住留。
            const 记录 = {已建立: true, 地址组: [], 已见地址: new Set()};
            // 真实页面会把取件 iframe 包在新增容器里，或先插入空 iframe 再延迟填 src；
            // 因此新增节点要连同其后代 iframe 一起收集，attributes 分支也允许命中该 iframe。
            const 候选 = 节点 => {
                if (!节点 || (节点.nodeType && 节点.nodeType !== 1)) return [];
                const 组 = 节点.tagName === "IFRAME" ? [节点] : [];
                try { 组.push(...(节点.querySelectorAll?.("iframe") || [])); } catch {}
                return 组;
            };
            const 收集 = 节点组 => {
                for (const f of 节点组.flatMap(候选)) {
                    const 地址 = typeof f.src === "string" && f.src ? f.src : (f.getAttribute?.("src") || "");
                    if (!地址) continue;
                    try {
                        const u = new URL(地址, location.href);
                        if (u.origin !== location.origin || u.pathname !== "/ierp/attachment/download.do") continue;
                        if (记录.已见地址.has(u.href)) continue;
                        记录.已见地址.add(u.href);
                        记录.地址组.push(地址);
                    } catch {}
                }
            };
            for (const f of document.querySelectorAll("iframe")) {
                try { 记录.已见地址.add(new URL(f.src, location.href).href); } catch {}
            }
            if (typeof MutationObserver === "function") {
                const 观察器 = new MutationObserver(变更组 => {
                    for (const 变更 of 变更组) {
                        if (变更.type === "attributes") 收集([变更.target]);
                        else 收集([...(变更.addedNodes || [])]);
                    }
                });
                观察器.observe(document.documentElement || document,
                    {childList: true, subtree: true, attributes: true, attributeFilter: ["src"]});
                记录.观察器 = 观察器;
            }
            记录.定时 = setTimeout(() => {
                try { 记录.观察器?.disconnect(); } catch {}
                delete window.__星瀚序时账导出监视;
            }, 600000);
            window.__星瀚序时账导出监视 = 记录;
        }
        方法();
        诊断.调用次数 = 1;
        诊断.业务确认接口 = "已核实";
        window.__星瀚序时账确认诊断 = 诊断;
        return {完成: true, 确认方式: "业务确认接口", 业务确认接口: "已核实", 诊断};
    }
    if (动作 === "导出响应") {
        const w = window.__星瀚序时账导出监视;
        if (!w?.已建立) return {完成: true, 监视已建立: false, 响应已到达: false, 地址组: []};
        const 地址组 = [];
        for (const 值 of w.地址组) try {
            const u = new URL(值);
            if (u.origin === location.origin && u.pathname === "/ierp/attachment/download.do")
                地址组.push({路径: location.origin + u.pathname,
                    键值指纹: [...u.searchParams.entries()].map(([k, v]) => 哈希(k + "=" + v))});
        } catch {}
        return {完成: true, 监视已建立: true, 响应已到达: 地址组.length > 0, 地址组};
    }
    if (动作 === "监视收尾") {
        const w = window.__星瀚序时账导出监视;
        try { w?.观察器?.disconnect(); } catch {}
        try { clearTimeout(w?.定时); } catch {}
        delete window.__星瀚序时账导出监视;
        return {完成: true, 已收尾: true};
    }
    if (动作 === "导出诊断") {
        const 提示组 = [];
        if (window.__星瀚取数?.错误) 提示组.push(String(window.__星瀚取数.错误));
        if (window.__星瀚序时账确认诊断)
            提示组.push("确认步骤：" + JSON.stringify(window.__星瀚序时账确认诊断));
        const 文案 = document.body.innerText.match(
            /[^"\n]{0,40}(?:无访问权限|没有(?:访问)?权限|无权限|导出失败)[^"\n]{0,25}/);
        if (文案) 提示组.push(文案[0].trim());
        return {完成: true, 提示: 提示组.join("；")};
    }
    return 失败("程序收到未知的序时账页面动作");
}
