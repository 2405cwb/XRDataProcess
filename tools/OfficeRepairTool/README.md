# 报表环境检测修复工具

## 售后使用

二维软件内入口：**公共功能菜单 → 工具 → 报表环境检测**。主项目引用本项目，正常编译会将 `OfficeRepairTool.exe` 复制到主软件输出目录；发布软件时应一并保留该文件。内嵌入口使用同一个窗口和规则，不需要售后另外运行程序。

1. 让客户保存文件并关闭内业软件、Excel 和 WPS。
2. 在客户自己的 Windows 账户中打开 `OfficeRepairTool-x64.exe`，点击“开始检测并修复”。本次内业软件使用 64 位版本。明确为 32 位的内业程序才使用 x86 版本，不按 Office 位数选择。
3. 工具自动检查 Excel 安装、授权、调用路径；发现已确认的 WPS 用户级覆盖时自动备份并修复，再启动 Excel 验证表格读写。
4. 出现“请打开内业软件测试出表”后，实际导出一份报表。其他情况按结果提示处理，必要时点击“导出结果”。

无需安装工具，不需执行 CMD 命令，不要求管理员权限。不要以另一个管理员账户运行，否则检查的是另一位用户。需要 .NET Framework 4.8（与主程序一致）。

未安装 Office：提示安装或修复。授权记录异常或处于宽限期：提示在 Excel“文件 → 账户”核实，仍继续验证 Excel 实际启动和读写，不直接认定不能出表。无法可靠读取授权：显示“无法自动确认”，不会当成未激活。安装多个 Office：单列检测结果，暂不自动卸载或切换版本。

工具验证的是 Excel 自动化和单元格读写，不等于业务报表已通过验收，最后仍需客户实际出表。

## 开发与扩展

- `Models.cs`：诊断数据及规则。新增故障实现 `IDiagnosticRule`，加入 `RuleEngine` 的优先级列表；规则只能判断，不能直接修改机器。
- `Platform.cs`：注册读取、安装发现、子进程与备份恢复。通过 `IRepairPlatform` 隔离真实操作，测试使用内存实现。
- `LicenseInspector.cs`：根据当前安装产品和 LicensingNext 模式选择 Office 自带 vNextDiag（新版授权，包括部分永久零售版）或 OSPP（传统授权）。只匹配当前安装的 Excel 套件，不用残留 O365/Visio/Project 状态替代。新版查询失败时不回退读取旧授权。脚本的最大日期解析失败时，在字段完整且状态为 Provisioned 的前提下用 UTC 日期重算，否则显示无法确认。查询进程使用 RemoteSigned，不更改持久执行策略或绕过组织组策略。只保留汇总结果，不在日志记录账户、租户、密钥等原始输出。
- `RepairService.cs`：统一修复事务。新增 `ActionKind` 后在此实现对应执行器，必须保留备份、状态重读、验证、回退及并发检查。
- `ExcelProbe.cs`：同一 EXE 的 STA 子进程，验证真实进程路径、建工作簿和读写单元格；超时只停止诊断子进程，不强杀 Office。
- `MainForm.cs`：显示业务结果，提供单一检测修复入口和结果导出。不要把技术开发说明堆到界面。
- `SelfTests.cs`：无真实注册写入的分支/事务/授权解析测试。新增规则必须添加成功、无关环境不处理及失败不破坏原设置的测试。

当前自动修改范围仅为所选位数视图下当前用户的 Excel 类：

`HKCU\Software\Classes\CLSID\{00024500-0000-0000-C000-000000000046}`

必须同时满足：识别到单一真实 Microsoft Excel、用户级路径明确为 WPS et.exe、系统级指向该 Excel、实际合并路径仍是 WPS、Office/WPS 未运行。授权记录只作独立提示，不拦截真实 Excel 读写验证或已确认的 WPS 覆盖修复。完整类注册备份成功且前后指纹未变化后才删除。系统级注册、类型库、Office 安装、激活与文档默认打开方式均不修改。

恢复注意：自动验证失败会尝试恢复原设置；若其他软件已创建新的用户注册，不覆盖并发修改。保留 `.reg` 供技术人员恢复，不应由售后随意双击导入。

备份及日志位于 `%LOCALAPPDATA%\XRDataProcess\OfficeRepair\Backups` 和 `Logs`。不要清理需要保留的故障备份。

多版本扩展示例：保留 `MultipleOfficeRule` 检测入口，后续增加经过验证的版本选择条件和专用动作，而不是默认选择最高版本或删除旧版。识别到两个安装位置只表示有歧义，不代表已证明冲突。

## 构建与验收

```powershell
.\build.ps1
.\dist\OfficeRepairTool-x64.exe --self-test "$PWD\selftest-x64.txt"
.\dist\OfficeRepairTool-x86.exe --self-test "$PWD\selftest-x86.txt"
.\dist\OfficeRepairTool-x64.exe --diagnose "$PWD\diagnose.json"
```

`--diagnose` 只读，不检查授权、不启动 Excel、不修改注册。自动化调用 WinExe 时应等待进程退出后读取报告。

仓库内可使用 `tests/OfficeRepair.Validation.ps1` 按标准项目配置构建两个位数的工具，检查 `bin\x64\Release` 和 `bin\x86\Release` 的项目引用输出并运行全部分支测试，不使用临时 OutputPath 覆盖。若已编译二维主程序，该脚本还验证公共功能菜单只有一个检测入口及工具引用已加入；不会打开主工程或修改注册。

交付前应在 Windows 测试机补验真实环境：正常单 Office、WPS 覆盖、无 Office、两版本 Office、未激活、订阅授权、Excel 弹窗及超时。内存测试不能替代不同 Office 版本的真实授权与 COM 验证。

参考：微软对订阅与传统 Office 授权查询方式的区分：https://learn.microsoft.com/en-us/microsoft-365-apps/licensing-activation/vnextdiag
