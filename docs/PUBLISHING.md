# 仓库发布与版本管理

## 仓库标识

建议名称：`apparel-shipping-mark-assistant`

Description：

> AI-assisted document automation for apparel export operations. Validated Excel transformation, SKU barcode mapping, and constraint-aware A4 label generation.

Topics：`python`、`pyside6`、`excel-automation`、`apparel`、`export`、`shipping-labels`、`ai-assisted-development`。

## 发布范围

以本目录为独立仓库根目录，纳入源码、样式源、合成示例、测试与项目文档。客户输入、本地配置、依赖目录、临时输出和构建产物不进入源码版本。

发布前确认模板展示权限与项目许可状态，复核文件清单，执行公开示例和回归测试。GitHub 仓库：`hwc654206104-png/apparel-shipping-mark-assistant`。首次上传采用私有可见性；公开展示前确认模板权限与代码许可状态。

## 首次推送

在 GitHub 创建空仓库，在本目录执行以下命令。将 `<YOUR_ACCOUNT>` 替换为仓库所属账号。

```powershell
git status --short
git add .
git diff --cached --stat
git commit -m "Document apparel shipping mark automation workflow"
git remote add origin https://github.com/<YOUR_ACCOUNT>/apparel-shipping-mark-assistant.git
git push -u origin main
```

暂存范围应仅包含本项目公开文件。上级工作区包含其他资料，不作为本项目的提交目录。

## 持续集成与产物

首次远端运行后，根据 Actions 实际结果更新状态。Windows EXE 使用独立 Release 分发，并附平台范围、验收记录与第三方许可证。公开源码测试和二进制交付验收分别记录。

## 信息组织

项目首页呈现业务命题、产品视图、系统设计与验证证据；设计文档承接实现取舍，演示指南提供复现路径，版本记录追踪业务反馈与方案演进。发布标签与说明应对应实际已交付能力。
