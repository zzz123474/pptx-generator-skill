# pptx-generator-skill

**PptxGenJS Skill for CodeBuddy** — 专业的 PowerPoint 生成技能包，包含图片处理、颜色验证和工具库支持。

## 特性

- **智能图片插入** — 自动等比缩放 + 缺失文件回退
- **颜色自动校验** — 自动移除 `#` 前缀，防止 PPTX 文件损坏
- **统一页码系统** — 圆形/胶囊样式页码角标
- **网格布局计算器** — 一致性间距排版
- **阴影工厂函数** — 防止对象复用 bug

## 文件结构

```
pptx-generator/
├── SKILL.md                          # 技能主文档（完整规范）
├── README.md                         # 本文件
├── references/
│   ├── slide-types.md                # 5 种幻灯片类型
│   ├── design-system.md              # 设计系统（颜色、字体、样式）
│   ├── editing.md                    # 编辑工作流
│   ├── pitfalls.md                   # 常见陷阱与 QA 流程
│   ├── pptxgenjs.md                  # PptxGenJS API 参考
│   ├── image-handling.md             # 【新增】图片处理指南
│   └── pptx-utils.js                 # 【新增】工具库源码
└── .gitignore
```

## 快速开始

### 安装依赖

```bash
npm install pptxgenjs
```

### 使用工具库

将 `references/pptx-utils.js` 复制到项目中：

```bash
cp references/pptx-utils.js slides/utils/pptx-utils.js
```

在代码中引用：

```javascript
const { smartImage, pageBadge, colorPalette, layoutGrid, validateColors, makeShadow } = require('./utils/pptx-utils');
```

### 核心功能示例

#### 智能图片插入

```javascript
smartImage(slide, './imgs/photo.png', x, y, w, h);
// 自动处理：等比缩放 + 缺失回退为占位符
```

#### 颜色校验

```javascript
const theme = colorPalette({
  primary: "#22223b",    // # 前缀会被自动移除
  accent: "#9a8c98",
  bg: "#f2e9e4"
});
```

#### 页码角标

```javascript
pageBadge(slide, pageNum, theme);           // 圆形样式
pageBadge(slide, pageNum, theme, { style: 'pill' });  // 胶囊样式
```

## 更新日志

### v1.1 (2026-04-06)

- 新增 `image-handling.md` 图片处理指南
- 新增 `pptx-utils.js` 工具库（6 个实用函数）
- 更新 `SKILL.md` 加入图片检查清单
- 更新 `pitfalls.md` 加入图片相关陷阱说明

## 许可证

MIT License
