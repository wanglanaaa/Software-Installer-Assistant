# v1.2.6 合集执行器开发

## 源码核对与实施方案（2026-12-13）

- 基线：干净的 `main`，统一版本 1.2.5；仅根目录有 AGENTS.md。Models / Core / Utils / Packaging / Runner / UI 分层，Tests 为现有定向检查入口。
- 启动：已只读尾部、ZIP 目录及清单，不扫描全部安装资源；列表后台加载后分批创建。当前自包含 .NET 9 模板仍有首次运行时提取成本。本轮复用重复图标、批量加入列表，减少启动与筛选时的解码和控件调用，不切换运行时或增加缓存系统。
- 解包：已按款提取、复制时验证 SHA-256、不二次压缩、跳过已安装项。缺口是完成项一直留到整轮结束。本轮在当前进程会话退出且结果明确后、下一款准备前释放该款目录；失败或取消在启动前留下的半成品也及时释放。删除失败留待整轮收尾再试。
- 安装：已有后台顺序队列、取消令牌、Job 与 Win7 父子进程跟踪。本轮保持机制，修复 MSI 恰在取消边界退出时误判为可释放资源的问题；结果不确定、1641 重启或 MSI 取消继续保留当前资源并停队列。
- 不修改制作工具主界面，不新增配置、磁盘管理、诊断、云端、更新或复杂缓存功能；不运行发布脚本、不打包、不提交、不打标签、不发布。

## 验证计划与限制

只编译现有 .NET 9 与 Framework 4.8 目标，运行资源读取、执行器加载/资源生命周期和受控取消的必要定向检查；使用安全替身，不执行第三方安装。提供合成清单的可运行界面预览。

当前默认模板仍为自包含 .NET 9，Win7 不在其官方支持范围；保留现有兼容分支和 Framework 4.8 开发目标，不声称解决运行时兼容性。父子采样可能漏掉短暂中间进程；MSI 服务回滚可能超出进程树管理。真实旧电脑冷启动、管理员授权和第三方安装器仍需人工验证。已有合集需将来重建模板并重新生成才能获得修改。

## 实施与验证结果（2026-12-16）

- 版本：统一版本改为 `1.2.6`，未发布；现有发布目录和执行器模板未更新。
- 实现：列表按 PNG 内容复用内存中的图标槽，默认图标同样复用；使用 `AddRange` 填充当前分类。资源释放回调在进程会话结束后、下一款准备前执行，制作工具沿用原调用方式。删除失败记录到原有会话日志并交给原有整轮清理重试，没有增加诊断系统。
- .NET 9 调试构建（含制作工具、执行器和检查程序）以及 Framework 4.8 执行器调试构建均成功：0 警告、0 错误。
- 定向检查：资源生命周期 **8** 项、执行器加载与队列 **18** 项、受控进程 **11** 项、资源读取校验 **9** 项，共 **46** 项通过。未运行全局审查、完整回归或第三方安装器。
- 生命周期检查覆盖：完成即释放、跳过不提取、解包失败半成品、准备中取消、资源被锁后继续队列、1641 保留、受控终止后释放、不确定结果保留。MSI 取消边界已按源码修正，尚未通过真实 MSI 回滚实测。
- 120 行演示清单使用 2 个图标槽；批量勾选、方案和分类切换保留原选择及滚动行为，关闭安装窗口继续走取消流程。已查看默认和最小尺寸截图。这里只证明减少重复解码/控件调用，没有测真实自包含 EXE 的冷启动提升，运行时首次提取成本仍存在。

改动文件：`Directory.Build.props`、`SoftwareInstaller.Runner/InstallForm.cs`、`SoftwareInstaller.Packaging/InstallationEngine.cs`、`SoftwareInstaller.Tests/Program.cs`、`SoftwareInstaller.Tests/RunnerPerformance.cs`、新增 `SoftwareInstaller.Tests/RunnerResourceLifecycle.cs`，以及 README、本记录、开发进度文档。

在仓库根目录复现必要构建和检查：

```powershell
dotnet build SoftwareInstaller.Tests/SoftwareInstaller.Tests.csproj --no-restore -c Debug --nologo --disable-build-servers -m:1 -nodeReuse:false
dotnet build SoftwareInstaller.Runner/SoftwareInstaller.Runner.csproj --no-restore -c Debug -f net48 --nologo --disable-build-servers -m:1 -nodeReuse:false
& './SoftwareInstaller.Tests/bin/Debug/net9.0-windows/SoftwareInstaller.Tests.exe' --runner-lifecycle-only
& './SoftwareInstaller.Tests/bin/Debug/net9.0-windows/SoftwareInstaller.Tests.exe' --runner-performance-only
& './SoftwareInstaller.Tests/bin/Debug/net9.0-windows/SoftwareInstaller.Tests.exe' --process-control-only
& './SoftwareInstaller.Tests/bin/Debug/net9.0-windows/SoftwareInstaller.Tests.exe' --bundle-reading-only
```

本地可运行预览：`.build/preview-v1.2.6.ps1`，仅显示合成清单，不含真实安装器；生成的默认/最小尺寸截图位于 `.build/integration-e8fc48b6cd9c4a51ad9fbc48d0bd28d1/`。预览和检查产物均在被忽略的 `.build/`，没有生成发布包或导出的软件集合 EXE。

## 后续专项验证（2026-12-16）

后续获得仅用于验证的隔离模板重建与测试合集 EXE 生成授权，已完成实际 EXE 的 8 项专项检查，均通过。产物、启动实测、观察干扰记录、真实冷启动及 Win7/MSI 验证限制见 [最终合集 EXE 专项验证报告](runner-v1.2.6-exe-validation.md)。该授权不包含正式发布；正式模板与发行目录未更新，本阶段未修改产品代码。

## 正式发布阶段（2026-12-16）

用户随后明确授权 V1.2.6 正式发布，开发及专项验证阶段的限制和原始证据按原样保留。沿用 `scripts/publish-portable.ps1` 重建正式 .NET 9 执行器及制作工具 Release 便携包，不改制作工具主界面、不切换运行时、不增加功能。发布组件补充通过 5 项打包/实际导出 EXE 检查和 8 项资源生命周期检查；正式 ZIP 的 272 个文件逐项 SHA-256 比对、版本和模板副本核验通过。正式产物摘要及实际支持范围见 [发布说明](releases/v1.2.6.md)；隔离测试合集、材料及日志不纳入便携包。
