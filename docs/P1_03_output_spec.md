# P1 · 阶段（3）输出规则增量

1. **`tracker.html` 草稿状态输出**：页面加载若命中 `localStorage` 草稿，内联状态条提示 `[DRAFT RESTORED]`；点击 `CLEAR` 时同步清除该日草稿并显示 `[CLEARED]`。
2. **`sync_clipboard.py` 交互中止返回**：用户拒绝覆写时，打印 `[ABORTED] 已取消覆写，原表未修改` 并返回退出码 `0`。
3. **`index.html` 视觉统一**：升级为 Nothing Design 风格，增加直达 `tracker.html`（训记网页）的入口按钮。
