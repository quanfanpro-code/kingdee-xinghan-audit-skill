async function (动作, 参数) {
    const 是过渡页 = href => !href || href === "about:blank" ||
        /^chrome-extension:\/\/[^/]+\/idle\.html(?:[?#]|$)/i.test(href) ||
        /^(?:edge|chrome):\/\/newtab\/?$/i.test(href);
    if (是过渡页(location.href)) return null;
    const 当前页 = new URL(location.href);
    const 错误 = 信息 => ({错误: 信息});
    const 完成 = 信息 => ({完成: true, ...信息});
    const 取入口码 = u => u.searchParams.getAll("userKey").find(k => k.trim());
    function 影像入口(地址) {
        if (typeof 地址 !== "string" || /[\x00-\x20\x7f\\#]/.test(地址)) return null;
        try {
            const u = new URL(地址, 当前页);
            return /^https?:$/.test(u.protocol) && !u.username && !u.password &&
                /^\/imgsys-web\/third\/imgapprove\/?$/.test(u.pathname) && 取入口码(u) ? u : null;
        } catch {
            return null;
        }
    }
    function 查地址(值) {
        if (typeof 值 === "string") return 影像入口(值)?.href;
        if (值 && typeof 值 === "object") {
            for (const 项 of Object.values(值)) {
                const 地址 = 查地址(项);
                if (地址) return 地址;
            }
        }
        return null;
    }

    if (动作 === "查影像链接") {
        if (当前页.pathname !== "/ierp/index.html" || 当前页.searchParams.get("billFormId") !== "gl_voucher") {
            return 错误("后台页面身份不符，影像查询必须从已选定的凭证列表进入");
        }
        if (window.__星瀚影像链接) return window.__星瀚影像链接.结果;
        const 接口 = window.__星瀚页面接口;
        const 节点 = [...document.querySelectorAll('[data-btn-key="viewinvoice"]')]
            .filter(e => e.getClientRects().length && getComputedStyle(e).visibility === "visible" &&
                e.innerText.trim() === "查看发票");
        const 工具 = 节点.length === 1 && 接口?.工具栏(节点[0]);
        if (!工具) return 错误("当前凭证列表未提供影像查询的工具栏接口");

        const 状态 = window.__星瀚影像链接 = {结果: null};
        const 原请求 = window.fetch;
        const 拦截 = async function (...args) {
            const u = new URL(args[0]?.url || args[0], 当前页);
            const 匹配 = u.origin === 当前页.origin && /^\/ierp\/form\/(?:batchInvokeAction|invokeAction)\.do$/.test(u.pathname) &&
                u.searchParams.get("f") === "gl_voucher" && u.searchParams.get("ac") === "imagereview";
            if (!匹配) return 原请求.apply(this, args);
            try {
                const 响应 = await 原请求.apply(this, args);
                if (!响应.ok) {
                    状态.结果 = 错误(响应.status === 403 ? "当前账号无权查看这张凭证的影像" : "金蝶未完成影像查询");
                    return 响应;
                }
                const 数据 = await 响应.clone().json();
                const 地址组 = new Set();
                let 有弹窗 = false;
                function 去弹窗(值) {
                    if (!值 || typeof 值 !== "object") return 值;
                    if (值.a === "openUrl") {
                        有弹窗 = true;
                        const 地址 = 查地址(值.p);
                        if (地址) 地址组.add(地址);
                        return undefined;
                    }
                    if (Array.isArray(值)) return 值.map(去弹窗).filter(项 => 项 !== undefined);
                    return Object.fromEntries(Object.entries(值).map(([键, 项]) => [键, 去弹窗(项)]));
                }
                const 安全数据 = 去弹窗(数据);
                const 提示 = JSON.stringify(数据);
                if (/无访问权限|没有(?:访问)?权限|无权限/.test(提示)) {
                    状态.结果 = 错误("当前账号无权查看这张凭证的影像");
                } else if (地址组.size === 1) {
                    状态.结果 = 完成({地址: [...地址组][0]});
                } else if (!有弹窗 && /无影像|没有影像/.test(提示)) {
                    状态.结果 = 完成({无影像: true});
                } else {
                    状态.结果 = 错误("金蝶未返回唯一有效的凭证影像地址");
                }
                return 有弹窗 ? new Response(JSON.stringify(安全数据 ?? {}), {
                    status: 响应.status, headers: {"content-type": "text/json;charset=utf-8"}
                }) : 响应;
            } catch (e) {
                状态.结果 = 错误("金蝶影像查询响应无法读取");
                throw e;
            } finally {
                if (window.fetch === 拦截) window.fetch = 原请求;
            }
        };
        window.fetch = 拦截;
        try {
            if (接口.工具栏子项(工具, "imagereview", "查看影像")) return null;
        } catch {
            // 工具栏触发失败时恢复页面原有请求函数。
        }
        window.fetch = 原请求;
        状态.结果 = 错误("当前凭证列表未能执行金蝶影像查询命令");
        return 状态.结果;
    }

    if (!影像入口(当前页.href)) return 错误("后台页面身份不符，请检查登录或影像访问权限");
    const 同一影像页 = 地址 => {
        const u = 影像入口(地址);
        return u?.origin === 当前页.origin && 取入口码(u) === 取入口码(当前页);
    };
    if (动作 === "列影像文件") {
        if (!同一影像页(参数.地址)) return 错误("当前影像页与本次凭证的查看地址不符");
        let 文件, 明确无影像 = false;
        const 根组 = new Set([document.querySelector("#root"), document.querySelector("#app"), document.body?.firstElementChild]);
        for (const 根 of 根组) {
            if (!根) continue;
            const 容器 = 根[Object.keys(根).find(k => k.startsWith("__reactContainer"))] || 根._reactRootContainer;
            const 起始 = 容器?.stateNode?.current || 容器?._internalRoot?.current || 容器?.current || 容器;
            const 待查 = 起始 ? [起始] : [];
            while (待查.length) {
                const f = 待查.pop();
                const 列表 = f.memoizedProps?.platDataList;
                if (Array.isArray(列表)) {
                    文件 = 列表;
                    break;
                }
                if (f.sibling) 待查.push(f.sibling);
                if (f.child) 待查.push(f.child);
            }
            if (文件) break;
        }
        if (!文件 && document.readyState === "complete" && /暂无影像|无影像数据/.test(document.body?.innerText || "")) {
            文件 = [];
            明确无影像 = true;
        }
        if (!文件) return null;
        const 清单 = 文件.map((o, i) => ({
            标识: String(o?.fid ?? o?.fscanFileId ?? i),
            文件ID: String(o?.fscanFileId || o?.fileId || ""),
            原名: String(o?.originalFileName || o?.ffileName || o?.attachmentName || ("影像" + (i + 1))),
            类型: String(o?.extName || ""),
        }));
        if (清单.some(o => !o.文件ID.trim())) return 错误("影像清单有条目缺少文件标识，无法完整下载");
        window.__星瀚影像清单 = {地址: 当前页.href, 文件: 清单};
        window.__星瀚影像原件 = null;
        return 完成({文件: 清单, 明确无影像});
    }

    const 清单 = window.__星瀚影像清单;
    if (!同一影像页(清单?.地址)) return 错误("请先核对本次凭证的影像文件清单");
    if (动作 === "下载影像") {
        window.__星瀚影像原件 = null;
        if (!清单.文件.some(o => o.文件ID === 参数.文件ID)) return 错误("影像文件不在本次凭证清单中");
        const u = new URL("/imgsys-web/api/imgsys/bill/mongoDB/viewFile", 当前页);
        u.searchParams.set("fileId", 参数.文件ID);
        u.searchParams.set("userKey", 取入口码(当前页));
        try {
            const r = await fetch(u.href, {credentials: "same-origin", redirect: "error", signal: AbortSignal.timeout(75000)});
            if (!r.ok) return 错误("影像原件下载失败，请检查影像访问权限");
            const 文件 = await r.blob();
            if (!文件.size) return 错误("影像原件下载结果为空");
            window.__星瀚影像原件 = 文件;
            return 完成({大小: 文件.size});
        } catch {
            return 错误("影像原件下载未完成");
        }
    }
    if (动作 === "读取影像分片") {
        const 文件 = window.__星瀚影像原件;
        if (!文件) return 错误("本次凭证的影像原件尚未下载");
        const {起点, 块大小 = 512 * 1024} = 参数;
        if (!Number.isInteger(起点) || 起点 < 0 || 起点 >= 文件.size || !Number.isInteger(块大小) ||
            块大小 < 1 || 块大小 > 512 * 1024) return 错误("影像分片范围无效");
        const 字节 = new Uint8Array(await 文件.slice(起点, 起点 + 块大小).arrayBuffer());
        let 文本 = "";
        for (let i = 0; i < 字节.length; i += 8192) 文本 += String.fromCharCode(...字节.subarray(i, i + 8192));
        return {内容: btoa(文本)};
    }
    return 错误("未识别的凭证影像动作");
}
