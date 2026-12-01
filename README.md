# 知策办公

本地量化模型驱动的跨文件核验与文档生成工具，当前软件版本为 **OfficeAssistant4 4.0.4**。

本仓库用于项目组协作开发，包含 C# 桌面应用源码、自写 Python 助手、回归测试和开发说明。完整模型与运行组件通过交付包单独提供。

## 当前功能

- 文件检查和表格分析：填写要求，选择检查对象及参考范围，进行跨文件核对。
- 检查必填项：在「文件检查」导入一份 `.docx`，按可编辑的字段清单（默认申请人、审批日期、预算金额）逐项判断「已填写 / 未填写 / 未找到 / 需人工确认」，并给出行内原文与段落号；按 Word 的真实段落识别，段内换行（Shift+Enter）算同一段，段落里写着形如「段3：」的文字也不会被当成新段落。
- 找参考资料：按当前检查要求在学习库里做本地关键词检索，显示资料标题、可定位的行号或段落号和原文；点「作为本次检查依据」才采用，采用结果进入「开始检查」的参考上下文，可撤销、可重开核对。
- 纠正经验：把一次纠正整理成经验（内容、适用词、核对做法），确认后保存；同类要求再次出现时在检查要求下方提醒，点「采用」才把做法写进要求，已保存经验可查看和停用。经验文件损坏时程序会说明并保留原件；「备份损坏文件并重建」会先重新读一次当前文件，已经恢复正常就只刷新列表、不动文件。
- 按部门汇总：在「表格分析」导入单表 `.xlsx`，选部门列与实付金额列，得到各部门付款笔数、金额合计和需要人工检查的原表行。
- 付款核对与情况说明：按采购编号核对批准金额、付款日期，并按所选发现生成可编辑的情况说明版本。
- Python 任务：生成代码、校验、导出，并接续错误反馈修订。
- 文档撰写和连续润色：选择学习资料，继续扩充或修改，导出多种办公格式。
- 演示文稿：按指定页数或模型规划生成内容，通过原生 PPTX 排版并处理长文续页。
- 学习库、历史记录和设置：管理本地资料、任务与输出位置。
- 工作台首页：汇总历史任务、已完成数、学习资料和推理引擎状态，提供各功能快捷入口。
- 效率改进：Ctrl+S 保存、Ctrl+N 新建、Ctrl+E 导出；运行时常驻进度提示；深色导航与统一卡片式界面。

这是单机 Windows 软件。模型输出需要人工复核；学习库提供本轮上下文，不会自动训练模型。检查必填项、找参考资料、纠正经验和按部门汇总都在本地完成，不需要推理引擎或模型文件。客户数据微调、向量检索和企业集中权限不属于当前已实现能力。

## 目录

```text
src/                  应用源码，src/runtime 为三个自写 Python 助手
tests/                十五组 C# 测试程序，使用构造样例
tools/                本地构建辅助与统一测试入口
examples/             可用于演示的合成数据及检查要求
docs/                 架构、构建、协作及来源说明
.github/              问题单和合并请求模板
build.ps1             编译业务核心与 WPF 桌面程序
CONTRIBUTING.md       成员协作约定
.gitignore            排除模型、组件、构建产物与用户数据
```

## 编译

需要 Windows x64、PowerShell，以及 Windows 的 .NET Framework x64 C# 编译器及 WPF 程序集。脚本使用系统已有开发组件，不自动安装工具。

在本仓库根目录运行：

```powershell
.\build.ps1
```

输出在 `stage/OfficeAssistant4_交付包/`，包含 `OfficeAssistant4.exe`、`OfficeAssistant.Core.dll` 和自写任务脚本。源码编译不需要下载模型，也不需要先解压完整交付包。

当前保持原有脚本构建方式，没有引入新的 .NET 平台或 NuGet 依赖。详细目录与运行组件要求见 [开发指南](docs/开发指南.md)。

## 运行

完整运行需要另行准备完整交付包中的 `runtime/inference`、`runtime/models`、`runtime/office` 和 `runtime/python`。把这些目录复制到构建输出的 `runtime/` 下，再运行 `OfficeAssistant4.exe`。`runtime/tasks` 使用本次构建生成的脚本。

若 `runtime/inference` 中包含 `llama-server.exe`，应用会优先启动常驻模型服务：模型只加载一次，后续多轮检查、撰写和润色复用同一进程；缺少该组件或启动失败时自动回退到 `llama-cli.exe` 的按需启动模式。切换模型文件后服务会按新配置重启，退出应用时自动关闭服务进程。

请使用新建的开发副本，应用数据和输出保存在该副本或用户明确指定的位置。不要把正式用户的 `data` 或历史记录复制进仓库。

## 测试

先编译，再执行不需要真实模型或办公组件的跨文件回归：

```powershell
.\tools\test.ps1 -Suite Cross
```

不需要模型和办公组件的套件还有 `Payment`、`Department`、`Required`、`Reference`、`Correction`，以及需要桌面会话的 `UI`、`DepartmentUi`、`RequiredUi`、`ReferenceUi`、`CorrectionUi`。`Integration` 是合入后的串联验收：同一页上五个入口共存，走一遍「学习库找原文 → 采用片段 → 记录纠正 → 下次提醒 → 采用建议」，并核对已采用片段始终留在检查上下文里。

测试使用模拟模型，检查原文、匹配方向、参考选区和原坐标能否正确传递，不代表模型业务判断准确率。其他测试需要的组件及运行方式见 [开发指南](docs/开发指南.md#测试入口)。

## 推送到 GitHub

先在 GitHub 创建一个空仓库，再在**本目录**执行以下命令；将远程地址替换为你自己的仓库地址：

```powershell
git init -b main
git add .
git status --short
git commit -m "Initial source import for OfficeAssistant4 4.0.4"
git remote add origin https://github.com/YOUR_ACCOUNT/YOUR_REPOSITORY.git
git push -u origin main
```

提交范围只需本目录中的源码和开发文档。模型、大体积运行组件、交付压缩包及应用数据已在忽略规则中排除，`src/runtime/*.py` 会保留。GitHub 普通 Git 仓库禁止超过 100 MiB 的单个文件，详见 [GitHub 大文件说明](https://docs.github.com/en/repositories/working-with-files/managing-large-files/about-large-files-on-github)。

## 来源与授权

应用源码从第四版维护包整理，其后按开发单增加了付款核对、情况说明、按部门汇总、检查必填项、学习库参考检索和纠正经验等业务代码。核对信息见 [源码来源](docs/source-origin.json)，整理与各单验证见 [验证记录](docs/验证记录.md)。

当前未附加开源许可证，项目组可在确定授权方式后补充。模型、llama.cpp、LibreOffice、Python 等第三方组件按各自许可使用与分发；此仓库不包含这些组件的二进制文件。团队协作和第三方依赖说明见 [协作约定](CONTRIBUTING.md)。
