# QC Inspection Record Platform

## 本地运行指南

1. 确保您的电脑已安装 Node.js。
2. 在此文件夹中打开终端 (Terminal)。
3. 运行 `npm install` 安装依赖。
4. 运行 `npm run dev` 启动本地开发服务器。
5. 在浏览器中打开终端显示的本地链接。

## Vercel 免费部署指南（解决 vite: command not found 错误）

出现 `vite: command not found` 错误，**100% 是因为 GitHub 仓库的目录层级不对**，导致 Vercel 找不到 `package.json` 文件，从而跳过了 `npm install` 安装步骤。

请**严格按照以下步骤**操作：

### 第一步：正确上传代码到 GitHub
1. 解压您下载的 `qc-platform-source.zip` 文件。
2. 打开解压后的文件夹，您应该能**直接看到** `package.json`、`index.html`、`src` 文件夹等内容。
3. **关键点：** 请将这些文件**直接**上传到您的 GitHub 仓库的**根目录**。
   - ❌ 错误做法：仓库打开后，里面只有一个名为 `qc-platform-source` 的文件夹，点进去才是代码。
   - ✅ 正确做法：仓库打开后，直接就能看到 `package.json` 和 `src` 文件夹。

### 第二步：在 Vercel 中部署
1. 登录 [Vercel](https://vercel.com/)。
2. 点击右上角的 **"Add New..."** -> **"Project"**。
3. 找到您刚才上传的 GitHub 仓库，点击 **"Import"**。
4. **检查配置（非常重要）：**
   - **Framework Preset**: 必须显示为 `Vite`（如果您的代码在根目录，Vercel 会自动识别）。
   - **Root Directory**: 保持默认的 `./` 即可（如果您的代码不小心放在了子文件夹里，请点击 Edit 选择那个子文件夹）。
   - **Build Command**: 保持默认的 `vite build` 或 `npm run build`。
   - **Output Directory**: 保持默认的 `dist`。
5. 点击 **"Deploy"** 按钮。
6. 等待 1-2 分钟，部署成功后，Vercel 会为您生成一个永久访问的网址！