# TankFiring 5星坦克属性计算器

一个用于《TankFiring》游戏的坦克属性计算工具，支持等级、勋章、五星坦克加成和已升级状态的实时计算。

## 在线使用

- GitHub Pages：[https://hixanny.github.io/tankfiring-calculator/](https://hixanny.github.io/tankfiring-calculator/)

## 功能特性

- 📊 支持15种坦克的属性查询
- 🎯 等级 1-13 选择
- 🎖️ 勋章等级 0-250
- ⭐ 五星坦克加成 0-65%
- 🚀 已升级状态：组件单独升级（13级禁用）
- 📱 移动端优先设计

## 使用方法

### 网页版
访问上方在线链接，或直接用浏览器打开本地 HTML 文件即可使用：
```text
TankFiring_坦克属性查询.html
```

## 项目结构

```text
tankfiring-calculator/
├── LICENSE                         # MIT 开源协议
├── README.md                       # 项目说明
├── index.html                      # GitHub Pages 入口跳转页
└── TankFiring_坦克属性查询.html    # 网页标准版
```

## 核心算法

**已升级**（1-12级可用）：
1. 选择属性基础值，可选组件升级
2. 加上勋章累加值（可选）
3. 加上五星坦克加成（可选）
4. 结果四舍五入取整

**13级**：已升级功能禁用

## 开源协议

[MIT License](./LICENSE)

## 作者

hixanny

## 更新日志

### 2026-12-22
- 补充 `LICENSE`（MIT 协议）
- 新增 `index.html` 作为 GitHub Pages 入口跳转页
- 修复 README 代码块格式，补充在线访问链接与更新日志

### 2026-11-20
- 移除 Python 版本（`TankFiring_坦克属性查询.py`），仅保留网页版

### 2026-10-10
- 新增已升级状态功能
- 优化移动端体验

---

> 本工具仅供学习交流使用。
