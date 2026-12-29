# 安科瑞-雷利耗电统计

Windows 桌面应用。按项目选择电表和统计日期，计算耗电量、运行时长及小时均耗，生成单表、双表对比或多表汇总报表。

开发基线：V2.0.1。V1 封存与已发布程序独立保留。见 [版本记录](docs/版本更新日志/00_全部版本更新日志.txt)。

## 本地开发

使用 Windows x64、Python 3.12 和 Tk。以下命令从仓库根目录运行：

```powershell
py -3.12 -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\.venv\Scripts\python.exe -m unittest discover -s tests
.\.venv\Scripts\python.exe run_app.py
```

## 资源与发布

本地已备好资源。新克隆需通过授权渠道取得 `assets/seed_catalog.json` 与 `assets/耗电统计模板_新版.xlsx`，否则无法完成全部测试和打包。模板必须保持原样，程序会校验其完整性。

客户目录、内含业务截图的指南、本机配置、密钥、读数及生成报表不纳入初始提交。发布包包含离线目录与模板，仅分发给获授权人员。
