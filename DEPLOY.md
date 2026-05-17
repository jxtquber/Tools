# Web Excel 数据分析系统部署说明

## 一键部署

1. 解压 `web-excel-analysis-system-portable.zip` 到任意目录。
2. 双击 `start.bat`。
3. 浏览器会自动打开系统页面。
4. 关闭启动窗口即可停止服务。

## 特点

- 不需要安装 Node.js。
- 不需要安装 Python。
- Excel 解析库已放在 `vendor/xlsx.full.min.js`，不依赖外部 CDN。
- 所有 Excel 数据都在本机浏览器处理，不上传服务器。

## 文件说明

- `index.html`：页面入口。
- `style.css`：页面样式。
- `app.js`：系统功能逻辑。
- `vendor/xlsx.full.min.js`：Excel 解析库。
- `start.bat`：Windows 一键启动入口。
- `start-server.ps1`：本地静态服务脚本。
- `sample.xlsx`：示例 Excel 文件。

## 常见问题

- 如果双击后提示安全限制，请右键 `start.bat` 选择“以管理员身份运行”，或把目录移动到普通用户目录后重试。
- 如果 8080 端口被占用，启动脚本会自动尝试 8081、8082 等后续端口。
- 如果浏览器没有自动打开，可复制启动窗口里的访问地址手动打开。
