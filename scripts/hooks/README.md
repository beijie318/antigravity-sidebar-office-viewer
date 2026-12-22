# 安装 Git 钩子 | Install Git Pre-commit Hook

本仓库的 `pre-commit` 钩子用于在 `git commit` 前自动拦截以下问题（The `pre-commit` hook automatically prevents committing）：

- **运行时缓存与私人文档误提交（Runtime caches & private docs）**：拦截 `.runtime/`、`node_modules/`、`sidecars/viewer/vendor/` 以及个人 `.docx` / `.pdf` / `.xlsx` / `.pptx` 文档；
- **隐私与密钥泄露（Secrets & local user paths）**：拦截 API Key / GitHub Token / 密码 / 个人真实邮箱 / 内网 IP / **含本机用户名的硬编码路径**（如 `C:\Users\<用户名>`）；
- **超大文件（Large binaries > 1 MB）**：拦截超过 `1 MB` 的大文件（离线前端 bundle 由 `npm run build` 在本地自动打包，不进 Git 仓库）；
- **语法自检（Syntax validation）**：自动对暂存区的 `.js` / `.mjs`（`node --check`）、`.json` 与 `.py` 执行语法检查；
- **大小写冲突（Case-insensitive filename collisions）**：拦截仅大小写不同的同名文件，避免 Windows / Linux 跨平台冲突。

## 安装 | Install（clone 后执行一次 / run once after clone）

```powershell
powershell -ExecutionPolicy Bypass -File scripts\install-hooks.ps1
```

## 临时跳过检查 | Bypass（不推荐 / not recommended）

```powershell
git commit --no-verify
```
