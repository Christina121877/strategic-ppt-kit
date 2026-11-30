# strategic-ppt-kit

战略叙事型 PPT 生成工具包：22 页空白模版 + 可复用代码库 + 页面骨架手册。

## 快速开始

**直接改模版**
1. 打开 `templates/strategic-ppt-template.pptx`
2. 保持 `photos/ph01.jpg`–`ph12.jpg` 文件名不变，替换成自己的照片
3. 全篇搜索 `【` 替换占位内容

**代码生成**
```python
import sys; sys.path.insert(0, "assets")
from deck_kit_generic import DeckKit, Theme
k = DeckKit("out.pptx", asset_dir="photos")
k.page_cover(k.slide(), "ph01.jpg", "KICKER", "主标题", "副标题", "LEFT", "RIGHT")
k.save()
```

## 目录

| 路径 | 内容 |
|---|---|
| `SKILL.md` | 使用说明、五条硬规则、财务四件套、已知坑表 |
| `assets/deck_kit_generic.py` | 可复用设计系统（主题 + 组件 + 页面骨架） |
| `assets/build_template.py` | 模版生成器 |
| `assets/make_placeholders.py` | 占位图生成器（备用） |
| `references/page-patterns.md` | 12 类通用骨架 + 5 类财务骨架 + 排版坐标表 |
| `templates/strategic-ppt-template.pptx` | 22 页空白模版 |
| `photos/ph01.jpg`–`ph12.jpg` | 12 张占位图（真实摄影素材） |

## 图片来源

`photos/` 内 12 张占位图来自 Unsplash（经 picsum.photos），免费可商用授权。
含客户照片的版本不在此包内——对外分发版只带中性占位图。

## 已脱敏

无客户名称、无品牌名、无真实人物、无内部数据。
