# 通过 OpenCLI 驱动本机 Edge，且仅用 eval 注入 JS 交互

接入方式采用 OpenCLI 浏览器桥接 + 本机已安装 Edge（用户指定，唯一技术路线）。全部页面交互一律用 eval 注入 JS 完成，不用 OpenCLI 原生 click/type/fill：2026-12-02 两次实测，后台窗口下原生输入报「Native input requires a visible browser page」，而 eval JS 在后台窗口正常（登录流程实测走通）。浏览器必须全程后台运行（用户同时使用电脑），这是硬约束；原生输入仅在窗口确认可见时作为最后兜底。
