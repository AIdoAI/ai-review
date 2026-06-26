# 本地补材料工作台

这是一个通用的本地补材料上传工作台。代码仓库只保存程序，不保存任何业务表格、联系人信息、上传材料或导出结果。

## 配置源表

在本目录创建 `config.local.json`，内容如下：

```json
{
  "source_workbook": "/absolute/path/to/补材料传呼清单.xlsx",
  "admin_password": "change-this-password",
  "max_upload_mb": 120
}
```

也可以用环境变量指定：

```bash
export AI_WORKBENCH_SOURCE="/absolute/path/to/补材料传呼清单.xlsx"
export AI_WORKBENCH_ADMIN_PASSWORD="change-this-password"
export AI_WORKBENCH_MAX_UPLOAD_MB="120"
```

## 怎么启动

双击 `启动工作台.command`，或在终端运行：

```bash
"/Users/x1/.cache/codex-runtimes/codex-primary-runtime/dependencies/python/bin/python3" app.py
```

启动后打开：

```text
http://127.0.0.1:8765
```

## 已实现

- 自动读取配置的客服传呼工作簿
- 根据工作簿生成需补材料项目
- 每个项目有专属上传链接
- 申报人页面只显示本项目缺失的材料项
- 每个 M 项下面可分别上传文件
- 文件自动归档到 `补材料上传归档/参赛用户编号_项目名称/M项_材料名称/`
- 后台可标记已通知、复核通过、仍需补
- 可导出复核 Excel 到 `导出/`
- 后台登录密码保护
- 上传链接带随机 token，避免只靠编号访问
- 公共入口 `/submit` 支持输入联系人手机号查询待补项目
- 可导出短信发送清单，包含手机号、短信文案和上传链接
- 可生成本地备份压缩包到 `备份/`

## 本地版边界

- `127.0.0.1` 只能在本机访问，适合本地演示、客服代收、流程验证。
- 如果要让外部申报人从手机直接上传，需要后续部署到云服务器，或通过 Cloudflare Tunnel 临时暴露本地服务。
- Cloudflare Tunnel 可提供公网 HTTPS；本应用负责后台密码、上传 token、文件大小限制和备份。
- 公共手机号入口当前未接短信验证码，正式广泛发送前建议加验证码或只发送专属链接。
