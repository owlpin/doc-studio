# 预置模型配置（分发用）

复制 `defaults.example.json` 为 `defaults.json` 并填写，`npm run dist` / `npm run dist:dir` 会把它打包进应用（`<app>/defaults.json`），
用户打开即可使用，无需配置。开发模式（`npm run dev`）也会读取它。

- 格式与用户设置相同：`activeProvider` 为 `agent/lib/model-presets.ts` 中的提供商 id（如 `relay-openai`、`relay-anthropic`、
  `deepseek`、`anthropic`），`providers.<id>` 可填 `baseURL`、`apiKey`、`model`、`contextWindow`（都可省略）。
- 优先级：环境变量（`DOC_STUDIO_PROVIDER` / `DOC_STUDIO_BASE_URL` / `DOC_STUDIO_API_KEY` / `DOC_STUDIO_MODEL` /
  `DOC_STUDIO_CONTEXT_WINDOW`）< `defaults.json` < 用户在设置中填写的值（逐字段覆盖）。设置中的「恢复预置」会清除用户自己的配置。
- `defaults.json` 已在 `.gitignore` 中，不会被提交。

> ⚠️ 打包进应用的 API Key **不是秘密**：任何拿到安装包的人都能从 `defaults.json` 读出它。请使用中转站分配的、有额度上限、
> 可随时作废的 Key，不要放主账号 Key。
