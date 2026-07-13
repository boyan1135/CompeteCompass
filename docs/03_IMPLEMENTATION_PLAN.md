状态：Pending Confirmation

# 京东竞品监控Agent开发任务拆解

## 一、拆解目标

依据已确认的需求和技术设计，将系统拆成可以独立开发、测试和验收的任务批次。

本计划遵循：

- 先建立确定性数据底座，再接入AI分析
- 先验证运动护膝14天数据，再扩展其他类目
- 每个批次必须有独立验收结果
- 未通过当前批次验收，不进入依赖该结果的下一批次
- 不修改现有业务技能目录
- 新系统与现有技能保持隔离，可通过适配层复用

## 二、项目目录规划

在项目根目录新增独立子项目：

```text
D:\京东竞品agent\competitor-monitor\
├── backend\
│   ├── app\
│   │   ├── api\                 HTTP接口
│   │   ├── core\                配置、权限、日志、异常
│   │   ├── db\                  数据库会话与基础模型
│   │   ├── models\              数据库实体
│   │   ├── schemas\             API及任务数据结构
│   │   ├── repositories\        数据访问
│   │   ├── services\            业务服务
│   │   ├── ingestion\           文件接收、识别与批次
│   │   ├── cleaning\            清洗、标准化和质量检测
│   │   ├── spu\                 SKU属性、SPU候选和人工规则
│   │   ├── analytics\           趋势、生命周期和竞争分析
│   │   ├── opportunities\       机会识别与验证
│   │   ├── reports\             Excel和文字报告
│   │   ├── alerts\              预警和通知连接器
│   │   ├── ai\                  模型供应商适配
│   │   ├── tasks\               异步任务和定时任务
│   │   └── cli\                 命令行入口
│   ├── migrations\              数据库迁移
│   └── tests\                   后端测试
├── frontend\
│   ├── src\
│   │   ├── api\                 API客户端
│   │   ├── components\          通用组件
│   │   ├── features\            按业务功能组织
│   │   ├── pages\               页面
│   │   ├── charts\              图表配置
│   │   └── types\               前端数据类型
│   └── tests\                   前端及端到端测试
├── adapters\
│   ├── cli\                     本地脚本适配
│   ├── mcp\                     可选MCP适配
│   └── webhook\                 通用Webhook适配
├── config\
│   ├── categories\              类目配置
│   ├── cleaning\                清洗规则
│   ├── spu\                     SPU规则和阈值
│   ├── analytics\               指标和生命周期规则
│   └── alerts\                  预警规则
├── deploy\                      Docker及环境部署
├── scripts\                     运维、导入和维护脚本
├── storage\
│   ├── inbox\                   待处理文件
│   ├── raw\                     原始文件只读存档
│   ├── quarantine\              异常文件
│   ├── reports\                 报告
│   └── exports\                 用户导出
├── tests\
│   ├── fixtures\                脱敏测试样例
│   └── acceptance\              验收测试
├── compose.yaml
├── .env.example
└── README.md
```

现有业务技能目录保持原状。需要复用时，通过API或适配器调用，不直接迁入新系统核心代码。

## 三、技术组件落实

### 3.1 后端

- Python
- FastAPI
- SQLAlchemy
- Alembic
- PostgreSQL
- Pydantic数据校验
- pandas用于数据处理
- openpyxl用于读取和生成应用运行期Excel
- Celery任务队列
- Redis作为任务消息和短期状态服务

依赖版本在项目初始化时选择受支持的稳定版本并锁定，不在文档中硬编码易过期版本号。

### 3.2 前端

- TypeScript
- React
- 浏览器端图表库
- 统一API客户端
- 端到端测试工具

图表库在前端初始化任务中进行小范围验证后确定，必须支持中文、数据缩放、筛选联动、导出和大数据量展示。

### 3.3 部署

Docker Compose初期包含：

- api
- worker
- scheduler
- web
- postgres
- redis

原始文件和报告使用持久化目录。正式环境不得将业务数据写入容器临时文件系统。

## 四、数据库任务拆解

### 4.1 身份、类目和配置

- users
- roles
- user_roles
- categories
- data_sources
- rule_sets
- rule_versions

### 4.2 文件与导入

- import_batches
- source_files
- import_errors
- processing_events

### 4.3 原始及清洗榜单

- daily_rankings
- ranking_intervals
- data_quality_flags
- cleaning_results

### 4.4 品牌、SKU和SPU

- brands
- brand_aliases
- skus
- sku_snapshots
- spus
- spu_memberships
- spu_candidates
- manual_overrides
- spu_review_events

### 4.5 标签与词根

- tag_definitions
- product_tags
- keyword_roots
- keyword_occurrences
- title_parse_results

### 4.6 分析结果

- metric_snapshots
- lifecycle_snapshots
- track_snapshots
- brand_snapshots
- price_band_snapshots
- keyword_snapshots
- opportunities
- opportunity_evaluations

### 4.7 异常、预警和报告

- anomalies
- alerts
- alert_deliveries
- reports
- report_files
- audit_logs

数据库设计任务必须输出字段说明、主键、外键、唯一约束、索引、时间字段、软删除策略和数据保留策略。

## 五、API任务拆解

### 5.1 系统与任务

- `GET /health`
- `GET /version`
- `POST /jobs/import`
- `GET /jobs/{job_id}`
- `POST /jobs/{job_id}/retry`

### 5.2 文件与批次

- `POST /files/upload`
- `POST /files/register`
- `GET /batches`
- `GET /batches/{batch_id}`
- `GET /batches/{batch_id}/errors`

### 5.3 类目和配置

- `GET /categories`
- `POST /categories`
- `GET /categories/{category_id}/rules`
- `POST /categories/{category_id}/rules`

### 5.4 品牌、SKU和SPU

- `GET /brands`
- `GET /skus`
- `GET /skus/{sku_id}`
- `GET /spus`
- `GET /spus/{spu_id}`
- `GET /spu-candidates`
- `POST /spu-candidates/{id}/confirm`
- `POST /spu-candidates/{id}/reject`
- `POST /spus/merge`
- `POST /spus/{id}/split`
- `POST /spu-actions/{id}/undo`

### 5.5 分析

- `GET /analytics/overview`
- `GET /analytics/rank-trends`
- `GET /analytics/brands`
- `GET /analytics/tracks`
- `GET /analytics/price-bands`
- `GET /analytics/keywords`
- `GET /analytics/lifecycle`
- `GET /analytics/opportunities`

### 5.6 异常、预警和报告

- `GET /anomalies`
- `GET /alerts`
- `POST /alerts/{id}/acknowledge`
- `POST /reports/generate`
- `GET /reports`
- `GET /reports/{id}/download`

接口任务必须同时输出请求结构、响应结构、错误码、权限要求、分页方式、筛选条件、幂等规则和审计要求。

## 六、页面任务拆解

### 6.1 系统首页

- 数据更新时间
- 数据完整性
- 当前类目
- 重点预警
- 待审核SPU数量
- 最新报告

### 6.2 类目总览

- Top榜稳定度
- 品牌席位
- SPU与SKU数量
- 赛道分布
- 价格带
- 新晋和退出

### 6.3 品牌竞争

- 品牌排名
- Top席位变化
- SPU和SKU效率
- 主要赛道
- 主力价格带
- 新品表现

### 6.4 SPU与SKU

- SPU列表
- SPU详情
- SKU明细
- 多SKU占位
- 排名趋势
- 生命周期

### 6.5 SPU人工审核

- 候选列表
- 证据和冲突对比
- 合并、拆分、拒绝和创建SPU
- 批量确认
- 历史记录
- 撤销

### 6.6 赛道、词路和价格带

- 赛道矩阵
- 词根趋势
- 词根组合
- 价格带趋势
- 代表品牌和商品

### 6.7 机会池

- 机会列表
- 分项依据
- 竞争和趋势强度
- 风险
- 可信度
- 后续验证状态

### 6.8 异常、预警和任务

- 异常数据列表
- 预警列表
- 文件批次
- 任务状态
- 失败原因和重试

## 七、开发批次

## 批次0：工程基础

任务：

- 创建独立子项目目录
- 初始化后端、前端和部署结构
- 建立配置和环境变量规范
- 建立日志、错误处理和基础审计
- 建立Docker Compose开发环境
- 建立数据库迁移机制
- 建立自动化测试入口
- 创建健康检查接口

验收：

- 服务可通过统一命令启动
- API、数据库、Redis和Web健康检查正常
- 配置中不包含真实密钥
- 数据目录可持久化
- 测试框架可以运行

## 批次1：数据导入、清洗和质量底座

任务：

- Excel字段识别
- 文件哈希和重复检测
- 类目及日期识别
- 原始文件只读归档
- 批次和处理状态
- 区间解析
- 商品编号文本保护
- 质量规则和异常标签
- 文件夹、上传和CLI导入
- 导入幂等和失败重试

运动护膝14天数据作为首个验证集。

验收：

- 14个文件全部成功导入
- 共识别2,800条榜单记录
- 每日200条、排名1至200完整
- 商品编号无精度损失
- 重复导入不会产生重复记录
- 原始文件未被修改
- 已知异常能够被标记
- 每条记录可追溯到文件和原始行

## 批次2：品牌、SKU和SPU管理

任务：

- 品牌标准化和别名库
- SKU快照和标题历史
- SKU属性提取
- SPU实体和成员关系
- 规则归并
- 相似度候选
- 置信度、证据和冲突
- 人工合并、拆分、拒绝、创建和撤销
- 操作审计
- SPU审核API和基础页面

验收：

- 同名同品牌的多SKU可形成候选但不被无条件合并
- 不同品牌不会因标题相似自动合并
- 人工规则优先并可在后续导入中复用
- SKU层历史不因SPU归并丢失
- 每次人工操作可追溯并可撤销

## 批次3：确定性分析引擎

任务：

- 在榜、Top榜、均值、中位数和波动
- 相邻日期保留和换血
- 上升、下降、新晋、退出和回升
- 生命周期
- 品牌竞争
- SPU多SKU占位
- 赛道统计
- 价格带统计
- 词根统计
- 数据可信度参与规则
- 指标版本管理

验收：

- 关键指标与人工复核结果一致
- 同一输入和规则版本重复计算结果一致
- 严重异常不参与不适用的金额分析
- SKU和SPU两个层级均可查询
- 指标可追溯到原始记录和规则版本

## 批次4：Excel和文字报告

任务：

- 每日Excel
- 周度Excel
- 月度Excel
- 每日文字报告
- 报告元数据和版本
- 报告下载接口
- 失败重试

验收：

- Excel包含已确认的工作表结构
- 商品编号保持文本
- 筛选、冻结、格式和可视化可正常使用
- 报告区分事实、推断和建议
- 数据异常和可信度清晰展示
- 报告可追溯到截止日期和规则版本

## 批次5：网页可视化和SPU审核完善

任务：

- 系统首页
- 类目、品牌、SPU和SKU下钻
- 趋势、赛道、价格带和词路图表
- 机会池
- 异常和预警
- 完整SPU审核体验
- 筛选、分页和导出
- 基础角色权限

验收：

- 核心数据可视化完整
- 页面支持日期、类目、品牌、SPU和SKU筛选
- 可从图表下钻至原始依据
- 人工SPU操作安全、可审计、可撤销
- 无明显遮挡、溢出或无法阅读内容

## 批次6：AI辅助分析和机会引擎

任务：

- 模型供应商适配接口
- 标题语义解析
- 标签建议
- SPU候选解释
- 词路归纳
- 机会识别和解释
- 文字报告增强
- 模型、提示和结果版本记录
- AI失败降级

验收：

- 更换模型不改变确定性指标
- AI失败时确定性分析仍可完成
- AI结论展示依据和可信度
- AI不能覆盖人工SPU规则
- 机会分数包含可解释分项

## 批次7：自动任务、预警和跨Agent适配

任务：

- 定时扫描文件夹
- 日报、周报和月报调度
- 预警规则
- 通知连接器
- CLI完善
- 通用Webhook
- MCP适配
- Agent调用示例和文档

验收：

- 新文件可被自动发现和处理
- 重复任务保持幂等
- 预警有等级、原因和证据
- 未配置外部通知时系统内仍保留预警
- 不同Agent通过同一接口获得一致结果

## 批次8：多类目、性能与正式部署

任务：

- 新类目配置流程
- 类目规则隔离
- 权限完善
- 性能测试
- 备份和恢复
- 日志与监控
- 安全检查
- 正式服务器部署
- 运维文档

验收：

- 新类目无需修改核心业务代码即可配置
- 新类目不会改变运动护膝历史结果
- 备份可恢复
- 权限隔离有效
- 目标数据规模下性能满足团队使用
- 正式环境重启后数据不丢失

## 八、测试体系

### 8.1 单元测试

- 区间解析
- 标题标准化
- 品牌归一
- SKU属性提取
- SPU规则优先级
- 指标计算
- 生命周期
- 异常规则
- 机会分项

### 8.2 集成测试

- 文件到数据库完整导入
- 重复文件
- 同日不同版本
- 失败重试
- 人工SPU规则继承
- 指标重算
- 报告生成
- 预警触发

### 8.3 API测试

- 权限
- 数据校验
- 分页和筛选
- 幂等
- 错误码
- 审计日志

### 8.4 前端及端到端测试

- 登录和权限
- 筛选与下钻
- SPU合并和拆分
- 撤销
- 报告导出
- 异常和预警
- 页面布局

### 8.5 验收测试

使用14天运动护膝数据建立固定验收基线，至少核对：

- 文件数和记录数
- 商品和品牌数
- 稳定Top商品
- 相邻Top 20换血
- 品牌Top 20席位
- 价格带分布
- 已知异常记录
- 同名多SKU候选

验收基线需要保存预期结果和计算口径，规则变更后必须明确是否更新基线。

## 九、数据迁移与初始数据

- 原始14天Excel继续保持只读
- 开发阶段通过系统导入流程接入，不手工改写
- 初次导入完成后生成批次清单和质量报告
- 测试用样例应脱敏并控制体积
- 正式原始文件不得提交到公共代码仓库

## 十、文档交付

开发过程中至少维护：

- API文档
- 数据库字段说明
- 指标口径说明
- SPU规则说明
- 类目配置说明
- 部署文档
- 备份与恢复文档
- Agent接入文档
- 用户操作手册
- 测试和验收报告

## 十一、批次执行规则

每个开发批次开始前：

1. 明确本批次目标
2. 明确允许修改的目录
3. 明确不涉及内容
4. 明确输入和输出
5. 明确验收检查点

每个批次完成后：

1. 更新 `docs/04_CHANGE_LOG.md`
2. 更新 `docs/05_PROGRESS.md`
3. 更新 `docs/06_ACCEPTANCE.md`
4. 如有重大决定，更新 `docs/07_DECISION_LOG.md`
5. 用户确认后进入下一批次

## 十二、风险和依赖

- PostgreSQL、Redis和容器环境需要部署资源
- 现有数据的区间字段会限制精确金额分析
- SPU识别质量依赖人工反馈积累
- 不同类目需要独立词根和标签配置
- AI供应商和通知渠道尚未确定
- 用户和权限体系需要在正式部署前明确
- 原始文件和数据库需要明确服务器备份位置
- 前端图表库需要在真实数据规模下验证

## 十三、建议首期交付边界

建议首个可用版本完成批次0至批次5，具备：

- 14天数据可靠导入
- 数据清洗和异常识别
- 品牌、SKU和SPU人工管理
- 确定性竞品分析
- Excel和文字报告
- 基础网页可视化
- SPU人工审核

AI机会分析、自动预警、跨Agent适配和多类目正式化在后续批次完善，但核心模块在首期即按可扩展边界设计，不采用需要推倒重来的临时结构。
