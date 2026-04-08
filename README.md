# 微信订单号提取工具

从微信 PC 客户端本地加密数据库中提取订单号，并导出为 Excel 文件。

> **仅支持 Windows + 微信 PC 4.x**，需以管理员权限运行。

---

## 功能特性

- 自动检测微信数据目录（支持多账号）
- 从微信进程内存中安全提取数据库密钥，无需手动输入密码
- 正则规则可配置，内置圆通、微信支付、淘宝、京东、拼多多等常用预设
- 支持按时间范围筛选（精确到分钟）
- 自动去重，导出带时间戳的 Excel 文件

---

## 运行环境

| 项目 | 要求 |
|---|---|
| 操作系统 | Windows 10 / 11（64 位） |
| Python | 3.11 或更高版本 |
| 微信 | PC 版 4.x，且已登录 |
| 权限 | **管理员权限**（读取微信进程内存） |

---

## 快速开始

**1. 克隆仓库**

```bash
git clone https://github.com/your-username/wechat-order-export.git
cd wechat-order-export
```

**2. 安装依赖**

```bash
pip install -r requirements.txt
```

**3. 以管理员权限运行**

```bash
python main.py
```

或右键 → 以管理员身份运行。

---

## 使用说明

1. 启动程序后自动检测微信数据目录，如检测到多个账号，点击「浏览」手动选择目标账号的 `db_storage` 文件夹
2. 选择输出 Excel 文件路径
3. 选择订单号规则（默认为圆通：`YT\d{13}`），或输入自定义正则表达式
4. 可选：点击时间范围按钮设置筛选区间
5. 点击「▶ 开始提取并导出」，完成后自动在资源管理器中定位输出文件

---

## 打包为 EXE

```bash
pip install pyinstaller

pyinstaller --onefile --windowed --add-data "core;core" --hidden-import tkcalendar --hidden-import babel.numbers --hidden-import babel.dates --name 微信订单号提取工具 main.py
```

生成文件位于 `dist/微信订单号提取工具.exe`，分发时无需 Python 环境。

---

## 项目结构

```
wechat_order_export/
├── main.py           # GUI 入口
├── diagnose.py       # 数据库结构诊断工具
├── requirements.txt
└── core/
    ├── wechat.py     # 路径检测 / 内存扫描 / 数据库解密
    └── processor.py  # 消息提取 / 订单匹配 / Excel 导出
```

---

## 工作原理

1. 通过读取微信自身的 INI 配置文件定位 `db_storage` 目录
2. 使用 Win32 API 扫描 `Weixin.exe` 进程内存，提取 SQLCipher 加密密钥
3. 以 AES-256-CBC 逐页解密本地 SQLite 数据库（SQLCipher 4 格式）
4. 遍历消息表，使用正则表达式提取订单号并导出 Excel

解密实现参考：[ylytdeng/wechat-decrypt](https://github.com/ylytdeng/wechat-decrypt)

---

## 免责声明

本工具仅用于提取**用户自身**微信账号中的订单信息，请勿用于任何未经授权的数据访问。使用者需自行承担相应法律责任。

---

## License

[MIT](LICENSE)
