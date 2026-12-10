# PDF to Excel

网页版 PDF 表格智能转换工具。支持文字型、扫描型和图片型 PDF，提取表格到 Excel，并尽量还原原页面的标题、边框、合并单元格、行列尺寸和表外文字。内置本地中文 OCR，同时兼容「天天采配」商品清单的专用识别与排版。

线上服务：[https://www.qyder.com/ttqd/](https://www.qyder.com/ttqd/)

> 需要 Windows 桌面客户端？可使用独立项目：[tiantian-caipei-pdf2excel](https://github.com/Justin-QY/tiantian-caipei-pdf2excel)

![platform](https://img.shields.io/badge/platform-Docker%20%2F%20Linux-blue)
![python](https://img.shields.io/badge/python-3.12-3776AB)
![server](https://img.shields.io/badge/server-waitress-2C7FB8)

---

## 核心功能

- 浏览器上传 / 拖放 / 添加整个文件夹，勾选要转换的文件
- 三种解析模式：自动识别 / 通用表格 / 天天采配专用
- 通用表格按来源页还原标题、表外说明、单元格、合并关系、行列尺寸、边框和填写下划线；也支持按文字位置推断无框线表格
- 扫描件和图片表格使用本地 OCR：先检测框线和闭合单元格，再识别文字；覆盖合并单元格、表外标题和可见线条
- 同一页多个表格、多个 PDF 页面均保留原页面关系，不额外插入统一识别标题，不删除空单元格和原始文本
- 天天采配专用：中农/含费价（11 列）与品牌价（9 列）分别归位；跨页断行复原
- 两种输出：单工作表（各来源页连续排版并分页）/ 多工作表（每个来源页独立工作表）
- 自定义文件名；多个结果自动打包成 zip
- 转换前确认框：列出勾选数量、输出方式、文件名，绿色「开始」/ 灰色「取消」
- 实时进度条 + 完整处理日志（解析、警告、失败明细）
- 右上角服务三态：**就绪**（绿，服务正常）/ **进行**（黄，处理中）/ **异常**（红，无法处理）
- 上传的 PDF 转换完即删除；结果文件保留 30 分钟，可重复下载
- 访问口令 + 按 IP 限流，适合挂到公网
- 支持子路径部署，例如 `https://your-domain.com/ttqd/`，可与已有主站共存

## 选择识别模式

| 模式 | 适用情况 | 行为 |
|---|---|---|
| 自动识别（默认） | 不确定 PDF 类型 | 检查字段及矩形网格；匹配天天采配时使用专用模板，否则按通用表格提取 |
| 通用表格 | 报价单、统计表、订单明细、扫描件等其他表格 | 按原 PDF 页面细节还原，不套用天天采配模板，也不限制列数 |
| 天天采配专用 | 已知是原项目支持的清单 | 保留原有价格数值类型、字段映射、跨页续行修复和模板样式 |

「表格识别」仅影响通用解析：**自动**会识别框线和表外的文字对齐表格；**有框线**优先使用框线；**无框线**按文字位置推断列。扫描页和较大的图片区域会自动进入 OCR 路径，不受文字对齐策略限制。无文字层的扫描页会先对整页做一次 OCR，再由 OpenCV 检测出的单元格承接文字。

通用模式按原 PDF 页面坐标组织内容，不再把表格改写成统一的蓝色标题、隔行底色或统一列宽。单工作表会把各来源页纵向连续放置并插入分页符；多工作表会为每个来源页创建工作表。标题、编号、日期、表外说明、合并单元格、行列比例和可见线条会一并还原。PDF 表格原始行全部保留，因此日志行数包含表头；专用模式的行数继续只统计商品数据。

### 支持范围和核对事项

- **文字型 PDF**：优先读取 PDF 原文字，不启用 OCR 模型；框线和文字坐标用于还原页面。
- **扫描件 / 拍照件**：清晰、边框完整的表格会使用内置 RapidOCR 中文模型。先保留检测到的单元格结构，再识别文字；OCR 结果会在日志中提示核对文字、数字和小数点。
- **扫描质量**：严重倾斜、透视变形、断线、重阴影、低分辨率、边框未闭合或文字与格线粘连时，可能漏格或误读。日志会给出页码和低置信度数量。
- **无框线表格**：列推断有不确定性，必须核对。列间距太小、对齐不一致、复杂分栏或倾斜文字可能无法识别或需要人工整理。
- **合并单元格 / 多行文字**：框线能确定的矩形合并区域会保留，通用模式还会按来源位置恢复页面文字和行列尺寸。字体可识别时会沿用字体族和字号，无法嵌入或映射的字体由 Excel 回退显示。
- **缺少外边框**：有框线识别可能只得到部分行列。检测到网格外延伸的线条或对齐文字时会提示可能遗漏；可切换「通用表格 → 无框线」重试并对照原文。
- **数据类型**：通用模式将提取内容按文本保存，包括数字、日期、金额、前导零及 `=` 开头的内容，避免擅自改变编号、精度或执行公式。需要求和时，请在 Excel 中将相应列转换为数值。天天采配专用模式的价格列仍为数值。
- **表格以外的内容**：文字型 PDF 直接读取标题、编号、日期和说明；扫描页会把表格外的 OCR 文字（如标题、编号、协议文字）按位置写入工作表。图表、印章和非框线版式仍可能遗漏。

原始天天采配文档若没有重复表头或结构有变化，自动模式可能保守选择通用模式；确认文件类型后可手动选择专用模式。

## 快速开始（Docker）

```bash
cp .env.example .env
# 编辑 .env，务必设置自己的 ACCESS_CODE
sudo docker compose up -d --build
```

容器只监听 `127.0.0.1:8765`，公网访问请用 nginx 反向代理，配置参考 `nginx.conf.example`。

不使用 Docker 时可执行 `sudo bash deploy.sh`：安装到 `/opt/pdf2xlsx`、建 venv、生成随机口令并注册 `pdf2xlsx.service`。

## 环境变量

| 变量 | 默认值 | 说明 |
|---|---|---|
| `ACCESS_CODE` | 必填 | 访问口令；分享链接用 `#code=<口令>` |
| `PORT` | `8765` | 后端监听端口 |
| `HOST` | `0.0.0.0` | 容器内监听地址 |
| `THREADS` | `4` | waitress 工作线程数 |
| `MAX_UPLOAD_MB` | `50` | 单个请求上传上限 |
| `CHANNEL_TIMEOUT` | `300` | 任务事件通道超时（秒） |

口令只保存在服务器的 `.env`（权限 600），仓库里仅有 `.env.example` 占位符，不含任何真实口令。

## 反向代理与限流

- `nginx.conf.example`：子路径用 `location ^~ /ttqd/` → `proxy_pass http://127.0.0.1:8765/;`。上传接口缺少 `X-Access-Code` 请求头时，nginx 在 rewrite 阶段直接返回 403，不会接收请求体，避免浪费带宽和后端资源。
- `nginx-limits.conf.example`：按 IP 限流（上传 10r/m、burst 4；并发上传 4 / 其他 10），必须放在 nginx 的 **http 上下文**（宝塔面板对应 `/www/server/panel/vhost/nginx/*.conf`）。
- 前端从 `location.pathname` 自动推导接口前缀，子路径和根路径部署都无需改代码。
- 完整部署步骤、调参、429 排错与回滚见 `部署说明.txt`。

## 目录结构

```
app.py                     Flask 路由、任务队列、口令校验、结果清理
converter_core.py          模式选择、天天采配专用解析、Excel 导出
generic_tables.py          通用框线 / 文字对齐表格提取、扫描页调度、逐页警告
scan_tables.py             扫描页线条检测、闭合单元格恢复、OCR 文字归位
ocr_engine.py              RapidOCR 惰性初始化、线程复用、置信度记录
static/index.html          单页前端（磨玻璃 UI、确认框、三态、日志）
requirements.txt           Flask / pdfplumber / openpyxl / OpenCV / RapidOCR / ONNX Runtime
requirements-dev.txt       开发验证依赖（额外安装 reportlab）
tests/                     自动生成真实 PDF 的转换及 Web 接口测试
Dockerfile, docker-compose.yml
deploy.sh                  裸机 systemd 部署
init-env.sh                生成 .env 与随机口令
nginx.conf.example         反向代理片段
nginx-limits.conf.example  IP 限流 zone
部署说明.txt               运维手册
```

## 技术栈

- 后端：Flask + Waitress（生产 WSGI），Python 3.12
- 解析：pdfplumber + OpenCV；OCR：RapidOCR（本地 ONNX 模型）；输出：openpyxl
- 前端：原生 HTML/CSS/JS，`backdrop-filter` 磨玻璃
- 部署：Docker Compose 或 systemd + nginx 反向代理

## 本地运行及验证

OCR 模型随 Python 包安装并完全在服务器本地运行，不上传图片到第三方 OCR 服务。模型只在遇到扫描页或图片表格时惰性加载；首次识别会多几秒，之后在进程内复用。Dockerfile 会增加 OpenCV 所需的少量系统库。完整代码更新后重新构建容器即可，访问口令和 nginx 配置可以沿用：

```bash
docker compose up -d --build
```

开发环境可直接启动（`ACCESS_CODE`、`HOST`、`PORT` 按需配置）：

```bash
python -m venv .venv
# 激活虚拟环境后
python -m pip install -r requirements.txt
python app.py
```

验证包含 35 项测试，使用程序生成的真实 PDF，覆盖页面文字与几何还原、填写下划线、通用提取、文字/前导零保留、原模板兼容、图片表格 OCR、OCR 惰性加载、混合文字/扫描页面、缺边框警告和上传下载流程：

```bash
python -m pip install -r requirements-dev.txt
python -m unittest discover -s tests -v
```

Python 接口保留原有参数，新增两个可选参数：

```python
from converter_core import convert

result = convert(
    "input.pdf", "results",
    layout_mode="separate",      # single / separate
    parser_mode="auto",          # auto / tiantian / generic
    table_strategy="auto",       # auto / lines / text
)
print(result["output"], result["warnings"])
```

Web 的 `POST /api/jobs` 仍使用 multipart 上传 `files`，新增可选表单字段 `parser` 和 `strategy`，取值与上述接口对应；省略时均为 `auto`。原有 `layout`、`name`、口令头和事件/下载接口保持不变。未知的识别模式或策略返回 HTTP 400。
