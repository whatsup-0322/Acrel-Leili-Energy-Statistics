# 安科瑞-雷利耗电统计

Windows 桌面应用。按项目选择电表和统计日期，计算耗电量、运行时长及小时均耗，生成单表、双表对比或多表汇总报表。

**当前版本 V2.1.1** · Windows 10/11 64 位

可用同一只电表对比更换设备前后的小时均耗。所有统计先在软件内预览，确认后才导出 Excel。

| 你要做什么？ | 从这里开始 |
| --- | --- |
| 直接生成报表 | 领取便携包，完整解压后打开「01_先看这里.txt」。[查看操作步骤](docs/快速上手.md) |
| 看本版改了什么 | [全部版本更新日志](docs/版本更新日志/00_全部版本更新日志.txt) |
| 本版维护交接 | [V2.1.1 模板定稿、验证证据与多模型协作边界](docs/交接文档_V2.1.1_模板定稿与验证边界.md) |
| 修改代码或打包 | [开发维护指南](docs/开发维护.md) |
| 已实现的需求 | [同一电表前后时段对比](docs/待办事项/待办1_同一电表前后时段对比_交接文档.md) · [软件内报表预览与确认导出](docs/待办事项/待办2_软件内报表预览与确认导出_交接文档.md) |

**GitHub 的 Download ZIP 是源码，不是可直接运行的便携包。** 便携包包含业务资料，只发给获授权的同事。

## 文件放在哪里？

| 位置 | 用途 |
| --- | --- |
| [docs/](docs/) | 操作指南、开发说明和版本记录。带客户截图的指南和详细日志仅在本地保留。 |
| [run_app.py](run_app.py) | 从源码启动软件的入口。 |
| [acrel_app/](acrel_app/) | 界面、平台取数、耗电计算和报表生成代码。 |
| [assets/](assets/) | 图标及运行资源。客户目录和固定模板需单独取得。 |
| [tests/](tests/) | 自动检查统计结果、设置保存、启动及版本隔离。 |
| [requirements.txt](requirements.txt) | 开发环境依赖。 |
| [.gitignore](.gitignore) | 排除本机配置、业务数据和构建产物。 |

## 本地开发

先按[资源清单](assets/README.md)补齐资源，再执行以下命令。

使用 Windows x64、Python 3.12 和 Tk。以下命令从仓库根目录运行：

```powershell
py -3.12 -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\.venv\Scripts\python.exe -m unittest discover -s tests
.\.venv\Scripts\python.exe run_app.py
```

## 资源与发布

新克隆需通过授权渠道取得 `assets/seed_catalog.json`、`assets/耗电统计模板_新版.xlsx` 和 `assets/耗电统计模板_同表前后对比.xlsx`，否则无法完成全部测试和打包。两份模板独立使用，不得互相替换或修改。

客户目录、内含业务截图的指南、本机配置、密钥、读数及生成报表不纳入初始提交。发布包包含离线目录与模板，仅分发给获授权人员。
