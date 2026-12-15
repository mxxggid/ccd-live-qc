<div align="center">
  <img src="assets/bbp-logo.png" width="112" alt="BBP">
  <h1>CCD · 智能直播质检系统</h1>
  <p><strong>从飞书排播到逐场复盘，让每一条扣分都有迹可查。</strong></p>
  <p>Windows x64　·　Python 3.9–3.11　·　京东直播　·　飞书多维表格</p>
  <a href="#工作流程">工作流程</a>　/　<a href="#首次部署">首次部署</a>　/　<a href="#上线验收">上线验收</a>
</div>

## 工作流程

运营同事在飞书登记场次和负责人，调度器按时间、机器归属和并发上限分发任务。质检进程持续分析音视频，发现异常时通知负责人，结束后将评分、扣分摘要和本机证据路径写回排播表。

```mermaid
flowchart LR
    A[飞书排播] --> B[全检 / 抽检调度]
    B --> C[FFmpeg 切片]
    C --> D[语音识别与话术分析]
    C --> E[画面与人脸检测]
    D & E --> F[规则评分]
    F --> G[飞书群预警]
    F --> H[Excel 报告与证据片段]
    H --> I[结果回写]
    I --> A
```

| 运营关注点 | 系统检查 | 复核建议 |
| --- | --- | --- |
| 主播是否持续出镜 | 人脸缺失、未正对镜头、画面模糊 | 对照片段排除商品特写和镜头切换 |
| 讲解是否连续 | 静默时长、语速、销售话术间隔 | 结合商品演示和互动环节判断 |
| 场次有没有漏检 | 排队状态、抽检起止时间、未覆盖原因 | 先核对所属机器，再检查并发占用 |
| 直播源是否稳定 | 断流重连、无有效画面、异常退出 | 对照运行日志和实际下播时间 |

默认每 10 秒处理一个切片。静默、人脸缺失和缺少销售话术的时长阈值分别为 30 秒、60 秒和 300 秒。调整规则前请查看 [QC_CONFIG](auto_monitor.py)，用同一段素材比较调整前后的结果。自动评分供人工复核使用。

## 首次部署

建议使用 Windows 10/11 x64、16 GB 以上内存和 15 GB 可用空间。多路运行建议 32 GB 内存。安装 Python 3.9–3.11 x64 并加入 PATH，原交付环境推荐 3.9.13。

**1 · 准备运行资源**

从授权交付包复制以下两个文件到仓库根目录。自检会检查两者。下表为 2026-06-24 交付版的 SHA-256。

| 文件 | 用途 | SHA-256 |
| --- | --- | --- |
| `base.pt` | Whisper 本地权重 | `ED3A0B6B1C0EDF879AD9B11B1AF5A0E6AB5DB9205F891F668F8B0E6C6326E34E` |
| `ffmpeg.exe` | 拉流与音视频处理 | `7A271CB790A91B92F9DDD8499BC53148F287544A18939124F8DABD4799470F7F` |

**2 · 连接飞书**

在项目根目录打开 PowerShell，首次执行以下命令。

```powershell
Copy-Item .\feishu_config.example.json .\feishu_config.json -Confirm
notepad .\feishu_config.json
```

填写应用 ID、应用密钥、表格 Token 和数据表 ID，授予应用目标表的读写权限。按模板的 field_names 对齐列名，预警负责人使用人员字段。调度扩展列见 [DISPATCH_DEFAULTS](schedule_monitor.py)，包括所属机器、质检方式、抽检时长和优先级。

多机运行时为每台电脑设置独立的 machine_id，并核对排播表的所属机器。模板每 30 秒轮询一次，最多并发 4 路。首次试跑建议将 max_concurrent 设为 1，关闭 alert.enabled 或使用测试群。

**3 · 选择语音识别方式**

| 模式 | 使用条件 |
| --- | --- |
| 本地 Whisper | 从根目录加载 base.pt |
| SenseVoiceSmall | 首次联网下载模型，后续使用缓存 |
| 阿里云 | 设置用户环境变量 DASHSCOPE_API_KEY |
| 智能兜底 | 优先调用阿里云，失败后回退本地模型 |

云端识别会向服务商发送音频。仅在获得授权的场次启用。飞书配置、日志、报告、直播样片和证据应留在受控环境中。

**4 · 安装并启动**

```powershell
.\install_env.bat
.\check_system.bat
.\start_bbp.bat
```

在日志窗口确认监听服务已启动，必要时点击「启动服务」。打开[本机看板](http://127.0.0.1:8765)查看运行情况。模板默认允许自动启动服务，请在启动前确认测试表与正式排播已隔离。

## 上线验收

- [ ] 使用一场授权直播试跑 3–5 分钟，确认状态从待质检变为质检中。
- [ ] 检查看板、切片计数和预警接收人，确认其他机器没有重复接单。
- [ ] 结束后核对飞书得分、Excel 报告和证据时间点。回写的本地路径需在对应机器上访问。
- [ ] 按 1、2、4 路逐级压测，记录处理延迟、内存占用和未覆盖场次。

## 维护入口

| 模块 | 职责 |
| --- | --- |
| [log_viewer.py](log_viewer.py) · [dashboard_server.py](dashboard_server.py) | 桌面控制台、运行日志与本地看板 |
| [schedule_monitor.py](schedule_monitor.py) · [feishu_client.py](feishu_client.py) | 排播轮询、任务调度、异常恢复与飞书接口 |
| [auto_monitor.py](auto_monitor.py) | 直播源解析、音视频检测、扣分与报告 |
| [preflight_check.py](preflight_check.py) · [check_feishu_dashboard_data.py](check_feishu_dashboard_data.py) | 本机环境检查与飞书数据诊断 |

## 开源许可

项目源码采用 [MIT License](LICENSE)。第三方依赖、模型权重及品牌标识按各自的授权条款使用。
