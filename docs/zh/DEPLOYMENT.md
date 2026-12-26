# 部署 GitHub Pages 文档

## 启用与发布

1. 在仓库的 Settings → Pages 中，将 Source 设为 GitHub Actions。
2. 核对 `docs/.vitepress/config.ts` 中的站点路径。本项目使用 `/drawio-skills/`。
3. 如果 `github-pages` 环境限制了部署来源，请在 Settings → Environments 中确认待发布的标签获得授权。只允许 `main` 分支时，发布标签会被拦截。
4. 创建并正式发布 GitHub Release。工作流 `.github/workflows/deploy-docs.yml` 会在发布时运行。仅推送标签不会触发部署。

## 检查结果

在 Actions 中查看构建和部署任务。构建任务使用只读权限，依次检查排版、版本、Markdown、自动化测试和文档构建。通过后上传 `docs/.vitepress/dist`，由部署任务申请 Pages 与身份令牌写入权限。

部署成功后，打开[中文首页](/zh/)和[安装指南](/zh/guide/installation)，核对首页页脚版本与 GitHub Release 一致。若站点未更新，请先检查工作流日志、标签授权和浏览器缓存。
