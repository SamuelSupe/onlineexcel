# 安装包生产集成示例

从 [GitHub Release v0.1.3](https://github.com/SamuelSupe/onlineexcel/releases/tag/v0.1.3) 下载 `onlineexcel-0.1.3.tgz` 到本目录，安装后构建示例。单独执行 `npm install` 会使用 package.json 锁定的 npm 版本 0.1.1。

```sh
npm install --no-save ./onlineexcel-0.1.3.tgz
npm run build
```

通过 HTTP 静态服务打开 `dist/index.html`，点击 Run SDK integration checks。示例先验证原生 JavaScript、Worker、可信业务模块和严格 CSP，进入对应检查时再分别加载 React 和 Vue 及其适配器。静态部署时需保留整个 `dist` 目录，包括按需加载的脚本。

示例使用已安装的 onlineexcel 包。验证尚未发布的本地改动时，先在仓库根目录构建，将 `npm pack` 输出到独立临时目录，再运行 `node scripts/build-sdk-example.mjs <tarball路径>`。这样可以保留已有发布归档。

仓库验证可直接运行 `node scripts/build-sdk-example.mjs`，它在 `.cache/sdk-example` 创建独立安装环境。使用现有 QA 服务打开 `http://127.0.0.1:5174/.cache/sdk-example/dist/index.html`。
