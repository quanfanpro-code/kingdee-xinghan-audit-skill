async function (动作, 参数) {
    const 是过渡页 = href => !href || href === "about:blank" ||
        /^chrome-extension:\/\/[^/]+\/idle\.html(?:[?#]|$)/i.test(href) ||
        /^(?:edge|chrome):\/\/newtab\/?$/i.test(href);
    if (是过渡页(location.href)) return null;
    const 当前页 = new URL(location.href);
    const 可见 = e => Boolean(e?.getClientRects().length && getComputedStyle(e).visibility === "visible");
    const 文字 = e => (e?.innerText || "").trim();
    const 查找 = (选择器, 名称) => [...document.querySelectorAll(选择器)]
        .filter(e => 可见(e) && 文字(e) === 名称);
    function 查找树节点(名称) {
        const 选择器 = ".kd-cq-tree-treenode-text";
        const 命中 = 查找(选择器, 名称);
        if (命中.length || document.visibilityState !== "hidden") return 命中;
        return [...document.querySelectorAll(选择器)].filter(e => {
            const 样式 = getComputedStyle(e);
            return 样式.display !== "none" && 样式.visibility !== "hidden" && 文字(e) === 名称;
        });
    }
    const 错误 = 信息 => ({错误: 信息});
    const 完成 = 信息 => ({完成: true, ...信息});
    const 同源 = (地址, 路径) => {
        const u = new URL(地址, location.href);
        return u.origin === location.origin && u.pathname === 路径 && !u.username && !u.password ? u : null;
    };
    function 核对响应(处理) {
        const 原请求 = window.fetch;
        window.fetch = async function (...args) {
            const r = await 原请求.apply(this, args);
            const 地址 = typeof args[0] === "string" ? args[0] : args[0]?.url;
            if (!地址 || !r.ok) return r;
            const u = 同源(地址, "/ierp/form/batchInvokeAction.do");
            if (!u || !处理(u)) return r;
            try {
                const 数据 = await r.clone().json();
                return 处理(u, 数据, r) || r;
            } catch {
                return r;
            }
        };
    }
    function 递归查找(值, 条件, 结果 = []) {
        if (!值 || typeof 值 !== "object") return 结果;
        if (条件(值)) 结果.push(值);
        for (const 项 of Object.values(值)) 递归查找(项, 条件, 结果);
        return 结果;
    }
    function 文本中归档地址(值) {
        if (typeof 值 === "string" && /^https?:\/\//i.test(值)) {
            const u = 同源(值, "/ierp/");
            if (u?.searchParams.get("formId") === "eafc_voucher_details" && u.searchParams.get("eafcdetailviewId")) {
                return u.href;
            }
        }
        if (值 && typeof 值 === "object") {
            for (const 项 of Object.values(值)) {
                const 地址 = 文本中归档地址(项);
                if (地址) return 地址;
            }
        }
        return null;
    }
    function 拦取归档链接(状态) {
        const 去掉弹窗 = 数据 => {
            if (Array.isArray(数据)) {
                return 数据.flatMap(项 => {
                    const 地址 = 项?.a === "openUrl" && 文本中归档地址(项.p);
                    if (!地址) return [去掉弹窗(项)];
                    状态.地址.add(地址);
                    return [];
                });
            }
            if (!数据 || typeof 数据 !== "object") return 数据;
            return Object.fromEntries(Object.entries(数据).map(([键, 值]) => [键, 去掉弹窗(值)]));
        };
        核对响应((地址, 数据, 响应) => {
            if (地址.searchParams.get("f") !== "gl_voucher" || 地址.searchParams.get("ac") !== "traceimageview") return false;
            if (数据 === undefined) return true;
            const 处理后 = 去掉弹窗(数据);
            if (!状态.地址.size) {
                const 提示 = JSON.stringify(数据);
                if (/未归档|没有归档|无归档|无影像|无数据/.test(提示)) 状态.无归档 = true;
                if (/无访问权限|没有权限|无权限/.test(提示)) 状态.失败 = "当前账号无权读取这张凭证的归档";
                return 响应;
            }
            return new Response(JSON.stringify(处理后), {status: 响应.status, headers: {"content-type": "text/json;charset=utf-8"}});
        });
    }
    function 准备档案(状态) {
        核对响应((地址, 数据) => {
            if (地址.searchParams.get("f") !== "eafc_voucher_details") return false;
            const 操作 = 地址.searchParams.get("ac");
            if (操作 !== "refresh" && 操作 !== "treeNodeClick") return false;
            if (数据 === undefined) return true;
            if (操作 === "refresh") {
                const 树 = 递归查找(数据, o => o.key === "eafc_treeviewap" && Array.isArray(o.args?.[0]));
                if (树.length === 1) 状态.树 = 树[0].args[0];
                return false;
            }
            if (!状态.当前) return false;
            const 文件 = 递归查找(数据, o => typeof o.fileName === "string" && typeof o.downloadUrl === "string");
            状态.文件 = [...new Map(文件.map(o => [o.fileKey || o.downloadUrl, o])).values()];
            return false;
        });
    }
    function 回单条目(状态) {
        const 组 = 递归查找(状态.树, o => /^凭证-回单\s*\([0-9]+\)$/.test(o.text || ""));
        return 组.flatMap(g => (g.children || []).map(o => ({
            编号: o.data?.pkId || o.id, 树节点编号: o.id, 名称: o.text, 分组: g.text
        })));
    }

    const 是列表 = 当前页.pathname === "/ierp/index.html" && 当前页.searchParams.get("billFormId") === "gl_voucher";
    if (动作 === "查归档链接") {
        if (!是列表) return 错误("后台页面身份不符，归档动作必须从已选定的凭证列表进入");
        if (!window.__星瀚归档链接) {
            const 组 = 查找('[data-btn-key="viewinvoice"]', "查看发票");
            const 接口 = window.__星瀚页面接口;
            const 工具 = 组.length === 1 && 接口.工具栏(组[0]);
            if (!工具) return 错误("当前凭证列表未提供归档查询的工具栏接口");
            window.__星瀚归档链接 = {地址: new Set()};
            拦取归档链接(window.__星瀚归档链接);
            if (!接口.工具栏子项(工具, "traceimageview", "查看归档影像")) {
                return 错误("当前凭证列表未提供金蝶归档查询命令");
            }
            return null;
        }
        const 状态 = window.__星瀚归档链接;
        if (状态.失败) return 错误(状态.失败);
        if (状态.无归档) return 完成({无归档: true});
        if (状态.地址.size > 1) return 错误("本次凭证返回多个归档地址，需先确认归属");
        if (状态.地址.size === 1) return 完成({归档地址: [...状态.地址][0]});
        return null;
    }

    if (当前页.pathname !== "/ierp/" || 当前页.searchParams.get("formId") !== "eafc_voucher_details") {
        return 错误("后台页面身份不符，请检查登录或档案访问权限");
    }
    if (动作 === "列回单") {
        if (!window.__星瀚归档原件) {
            const 刷新 = 查找(".kd-cq-toolbar-item", "刷新");
            if (刷新.length !== 1) return null;
            const 工具 = window.__星瀚页面接口.工具栏(刷新[0]);
            if (!工具) return 错误("归档页未提供可调用的刷新命令");
            window.__星瀚归档原件 = {};
            准备档案(window.__星瀚归档原件);
            工具.onClick();
            return null;
        }
        const 树 = window.__星瀚归档原件.树;
        if (!树) return null;
        const 组 = 递归查找(树, o => /^凭证-回单\s*\([0-9]+\)$/.test(o.text || ""));
        const 条目 = 回单条目(window.__星瀚归档原件);
        if (条目.some(o => !o.编号 || !o.名称) || new Set(条目.map(o => o.编号)).size !== 条目.length) {
            return 错误("归档回单条目缺少可区分的身份");
        }
        // 分组声明数量与实际载入的子项必须一致；声明来自同一响应，不符即按未取全处理。
        const 短缺 = 组.find(g => Number(g.text.match(/\(([0-9]+)\)/)[1]) !== (g.children || []).length);
        if (短缺) {
            const 声明 = 短缺.text.match(/\(([0-9]+)\)/)[1];
            return 错误(`回单分组「${短缺.text}」声明 ${声明} 条，实际载入 ${(短缺.children || []).length} 条，回单未取全`);
        }
        return 完成({条目: 条目.map(({编号, 名称, 分组}) => ({编号, 名称, 分组}))});
    }
    const 状态 = window.__星瀚归档原件;
    if (!状态?.树) return 错误("请先读取本次归档凭证的回单条目");
    if (动作 === "查回单文件") {
        const 条目 = 回单条目(状态).find(o => o.编号 === 参数.编号);
        if (!条目) return 错误("未在本次归档响应中找到指定回单");
        if (状态.当前 === 条目.编号) {
            if (!状态.文件) return null;
            return 完成({文件: 状态.文件.map((o, i) => ({序号: i, 原名: o.fileName}))});
        }
        const 节点 = 查找树节点(条目.名称);
        if (节点.length) {
            const 接口 = window.__星瀚页面接口;
            const 候选 = [...new Set(节点.map(n => 接口.组件(n, p => p.nodeid != null && typeof p.onExpand === "function" && typeof p.onClick === "function")).filter(Boolean))];
            const 按树编号 = 条目.树节点编号 ? 候选.filter(p => p.id === 条目.树节点编号) : [];
            const 按业务编号 = 候选.filter(p => p.data?.pkId === 条目.编号 || p.nodeid === 条目.编号);
            const 命中 = 按树编号.length ? 按树编号 : (按业务编号.length ? 按业务编号 : 候选);
            if (命中.length > 1) return 错误("归档中存在无法区分的同名回单");
            const 项 = 命中[0];
            if (!项) return 错误("归档页未提供可调用的回单条目接口");
            状态.当前 = 条目.编号;
            状态.文件 = null;
            状态.原件 = null;
            项.onClick();
        } else if (状态.已展开 !== 条目.分组) {
            const 分组 = 查找树节点(条目.分组);
            const 箭头 = 分组.length === 1 && 分组[0].closest("li")?.querySelector(".kd-cq-tree-treenode-arrow");
            if (!箭头) return null;
            const p = window.__星瀚页面接口.属性节点(箭头);
            if (typeof p?.onClick !== "function") return 错误("归档页未提供可调用的分组展开接口");
            状态.已展开 = 条目.分组;
            p.onClick();
        }
        return null;
    }
    if (动作 === "下载回单") {
        const 文件 = 状态.文件?.[参数.序号];
        if (!文件 || !/\.pdf$/i.test(文件.fileName)) return 错误("当前归档回单未提供 PDF 原文件");
        const u = 同源(文件.downloadUrl, "/ierp/attachment/download.do");
        if (!u?.searchParams.get("path")) return 错误("当前回单未返回同站原件下载地址");
        状态.原件 = null;
        const 间隔 = 参数.重试间隔;
        const 退避 = Array.isArray(间隔) && 间隔.length === 2 && 间隔.every(ms => Number.isFinite(ms) && ms >= 0)
            ? 间隔 : [400, 900];
        let 最后原因;
        for (let 次数 = 0; 次数 < 3; 次数++) {
            if (次数) await new Promise(resolve => setTimeout(resolve, 退避[次数 - 1]));
            let 响应摘要 = "";
            try {
                const r = await fetch(u.href, {credentials: "same-origin", redirect: "error", signal: AbortSignal.timeout(25000)});
                const 类型 = r.headers.get("content-type")?.split(";")[0].trim() || "未提供";
                响应摘要 = "HTTP " + r.status + "，content-type " + 类型;
                if (r.status === 200) {
                    const blob = await r.blob();
                    const 是附件 = /^attachment\b/i.test(r.headers.get("content-disposition") || "");
                    if (blob.size > 0 && (是附件 || await blob.slice(0, 5).text() === "%PDF-")) {
                        状态.原件 = blob;
                        return 完成({大小: blob.size});
                    }
                    最后原因 = blob.size ? "响应不是附件或 PDF" : "响应内容为空";
                } else {
                    最后原因 = "未取得成功响应";
                }
            } catch (e) {
                最后原因 = e?.name === "TimeoutError" ? "请求超时" : "网络或响应读取失败";
            }
            if (响应摘要) 最后原因 += "（" + 响应摘要 + "）";
        }
        return 错误("金蝶回单原件下载未完成：" + 最后原因);
    }
    if (动作 === "读取原件") {
        if (!状态.原件) return 错误("本次归档原件尚未下载");
        const 片段 = 状态.原件.slice(参数.起点, 参数.起点 + 256 * 1024);
        const 字节 = new Uint8Array(await 片段.arrayBuffer());
        let 文本 = "";
        for (let i = 0; i < 字节.length; i += 8192) 文本 += String.fromCharCode(...字节.subarray(i, i + 8192));
        return {内容: btoa(文本)};
    }
    return 错误("未识别的归档动作");
}
