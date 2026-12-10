function () {
    const 属性 = (元素, 前缀) => 元素?.[Object.keys(元素 || {}).find(k => 前缀.test(k))];
    const 属性节点 = 元素 => 属性(元素, /^__react(?:Props|EventHandlers)/);
    function 组件(元素, 判断) {
        for (let f = 属性(元素, /^__react(?:Fiber|InternalInstance)/), i = 0; f && i < 36; f = f.return, i++) {
            const p = f.memoizedProps;
            if (p && 判断(p)) return p;
        }
        return null;
    }

    function 快速查询(元素, 值) {
        for (let f = 属性(元素, /^__react(?:Fiber|InternalInstance)/), i = 0; f && i < 25; f = f.return, i++) {
            const o = f.stateNode;
            if (typeof o?.getFastSearch === "function" && typeof o.onQSKeyDown === "function" && o.props?.model) {
                o.onQSKeyDown(值);
                return true;
            }
        }
        return false;
    }

    function 工具栏(元素) {
        const k = 元素?.getAttribute("data-btn-key");
        if (!k) return null;
        return 组件(元素, p => p.model?.key === k && typeof p.onClick === "function");
    }

    function 工具栏子项(工具, 键, 标题) {
        const 项 = 工具?.dropDownItems?.filter(x => x.key === 键 && x.title === 标题);
        if (项?.length !== 1 || typeof 工具.onDropDownClick !== "function") return false;
        工具.onDropDownClick(项[0].key, 项[0].opk);
        return true;
    }

    let 报表源;
    function 报表分页接口(元素) {
        const m = 组件(元素, p => p.model?.key === "reportlistap" && p.model?.pageId)?.model;
        const 模块 = window["webpackJsonp_bos-platform"];
        if (!m || !Array.isArray(模块) || typeof window.store?.getState !== "function") return null;
        if (!报表源) {
            const 请求 = new Set(), 状态 = new Set();
            for (const [, 定义] of 模块) for (const [编号, f] of Object.entries(定义 || {})) {
                if (typeof f !== "function") continue;
                const s = f.toString();
                if (/\.invokeControlService\s*=\s*function\(/.test(s) && s.includes("dispose action") && /\.loadData\s*=/.test(s)) 请求.add(编号);
                if (/\.getPost\s*=/.test(s) && /\.setControlPostValue\s*=/.test(s)) 状态.add(编号);
            }
            if (请求.size !== 1 || 状态.size !== 1) return null;
            模块.push([[("xinghanReportRead" + Date.now())], {}, require => {
                const {invokeControlService} = require([...请求][0]);
                const {getPost} = require([...状态][0]);
                if (typeof invokeControlService === "function" && typeof getPost === "function") {
                    报表源 = {invokeControlService, getPost};
                }
            }]);
        }
        if (!报表源) return null;
        return (起点, 数量) => 报表源.invokeControlService(m.pageId, m.key, "getVirtualData",
            [起点, 数量], 报表源.getPost(m.pageId)(window.store.getState()));
    }

    function 键可靠(键) {
        return 键 !== null && 键 !== undefined && 键 !== "" && !/^(?:NaN|undefined|null)$/.test(String(键));
    }
    function 规范行键组(键组) {
        if (!Array.isArray(键组) || !键组.length) return null;
        const 组 = 键组.map(String);
        return 组.every(键可靠) && new Set(组).size === 组.length ? 组 : null;
    }
    function 选集全等(目标键组, 已选) {
        // 双向集合全等：真子集、重复键、其他行或无效键都不算已选齐。
        if (!Array.isArray(已选)) return false;
        const 选 = 已选.map(String);
        return 选.length === 目标键组.length && new Set(选).size === 选.length &&
            选.every(k => 目标键组.includes(k));
    }
    function 选中行键(元素, 行键, 允许行键 = null) {
        const p = 组件(元素, q => typeof q.primaryKey === "function" && Array.isArray(q.dataSource) &&
            Array.isArray(q.rowSelection?.value) && typeof q.rowSelection.onChange === "function");
        if (!p || !键可靠(行键)) return null;
        const 目标键组 = 允许行键 ? 规范行键组(允许行键) : [String(行键)];
        if (!目标键组 || !目标键组.includes(String(行键))) return null;
        const 目标行 = p.dataSource.filter(r => 目标键组.includes(String(p.primaryKey(r))));
        if (目标行.length !== 目标键组.length || 目标行.some(r => p.rowSelection.isDisabled?.(r))) return null;
        const 键组 = 目标行.map(r => p.primaryKey(r));
        if (选集全等(目标键组, p.rowSelection.value)) return true;
        // 第三参数与页面原生复选框回调同型：本次操作的行键列表。
        p.rowSelection.onChange(键组, 键组[键组.length - 1], 键组, "check");
        return false;
    }

    function 勾选行(行, 框) {
        return 框.checked || (!框.disabled && 选中行键(框, 行.dataset.rowKey) !== null);
    }

    return {属性节点, 组件, 快速查询, 工具栏, 工具栏子项, 报表分页接口, 选中行键, 勾选行};
}
