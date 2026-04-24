# GitHub Pages 部署说明

本文说明如何把商机分配系统部署到 GitHub Pages，供同事访问测试。

## 一、重要提醒

当前系统是纯前端本地测试版：

- 页面可以通过 GitHub Pages 访问。
- 数据保存在访问者自己浏览器的 IndexedDB 中。
- 不同同事之间不会共享同一份数据。
- 每个测试同事都需要在自己的浏览器里重新导入测试 Excel。

不要把真实销售名单、出勤表、商机数据提交到公开 GitHub 仓库。

项目已通过 `.gitignore` 忽略常见 Excel/CSV 数据文件：

```text
*.xlsx
*.xls
*.csv
*.tsv
```

## 二、部署前检查

在项目目录运行：

```bash
npm run build
```

构建成功后，会生成 `dist/` 目录。

项目的 `vite.config.ts` 已设置：

```ts
base: "./"
```

这样部署到 GitHub Pages 的子路径时，静态资源也能正常加载。

## 三、推荐部署方式：GitHub Pages + GitHub Actions

### 1. 新建 GitHub 仓库

可以新建一个私有仓库或公开仓库。

如果包含业务规则或真实字段，建议使用私有仓库。

### 2. 推送代码

如果本地还没有 Git 仓库，可以执行：

```bash
git init
git add .
git commit -m "Initial GitHub Pages test version"
git branch -M main
git remote add origin https://github.com/<你的用户名>/<仓库名>.git
git push -u origin main
```

如果仓库已经存在，只需要正常提交并推送。

### 3. 添加 GitHub Actions 配置

在仓库里创建：

```text
.github/workflows/deploy.yml
```

内容如下：

```yaml
name: Deploy to GitHub Pages

on:
  push:
    branches: [main]
  workflow_dispatch:

permissions:
  contents: read
  pages: write
  id-token: write

concurrency:
  group: pages
  cancel-in-progress: false

jobs:
  build:
    runs-on: ubuntu-latest
    steps:
      - name: Checkout
        uses: actions/checkout@v4

      - name: Setup Node
        uses: actions/setup-node@v4
        with:
          node-version: 22
          cache: npm

      - name: Install
        run: npm ci

      - name: Build
        run: npm run build

      - name: Upload artifact
        uses: actions/upload-pages-artifact@v3
        with:
          path: dist

  deploy:
    environment:
      name: github-pages
      url: ${{ steps.deployment.outputs.page_url }}
    runs-on: ubuntu-latest
    needs: build
    steps:
      - name: Deploy to GitHub Pages
        id: deployment
        uses: actions/deploy-pages@v4
```

### 4. 开启 Pages

进入 GitHub 仓库：

1. 打开 `Settings`
2. 进入 `Pages`
3. `Build and deployment` 选择 `GitHub Actions`
4. 推送代码后等待 Action 执行完成

部署成功后，GitHub 会给出访问地址，通常类似：

```text
https://<你的用户名>.github.io/<仓库名>/
```

## 四、测试同事如何使用

把 GitHub Pages 地址发给同事。

同事首次打开后，需要：

1. 进入“商机池”
2. 导入测试用分配规则
3. 导入测试用销售分档
4. 如需验证出勤过滤，导入测试用出勤表
5. 进入“派单记录”新建派单
6. 进入“确认记录”确认或改派
7. 进入“报表中心”查看统计并导出 Excel

## 五、常见问题

### 页面打开是空白

通常是静态资源路径错误。当前项目已设置 `base: "./"`，重新构建并部署即可。

### 同事看不到我的数据

正常。数据保存在各自浏览器中。GitHub Pages 只托管页面，不托管业务数据。

### 可以多人同时测试吗？

可以多人同时打开页面测试，但每个人的数据互不影响。

### 可以当正式系统使用吗？

不建议。正式系统需要后端数据库、登录权限、数据备份和权限控制。
