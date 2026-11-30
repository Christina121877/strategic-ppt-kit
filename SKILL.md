---
name: strategic-ppt-kit
description: 生成「战略叙事型」商业演示文稿（PPTX）的完整工具包——含可复用代码库、22 页空白模版、页面骨架手册。用真实照片作舞台、上升线作骨架、图标数字作证据，产出 40-60 页、数据翔实、财务清晰的高管汇报。当用户要求做战略汇报、商业计划书 PPT、经营汇报、市场分析 deck、投融资路演、招商方案，或需要含 SWOT/五力/STP/财务测算的正式演示时使用。触发词：战略汇报PPT、商业计划书PPT、50页PPT、经营汇报deck、路演PPT、按这个风格做PPT、要模板PPT、数据翔实的PPT、含财务测算的PPT。
---

# 战略叙事型 PPT 工具包

## 三样东西

| 文件 | 用途 |
|---|---|
| `templates/strategic-ppt-template.pptx` | **22 页空白模版**，打开就能替换【】里的内容 |
| `assets/deck_kit_generic.py` | **可复用代码库**，写 Python 批量生成 |
| `references/page-patterns.md` | **12 类页面骨架 + 财务页 5 种骨架 + 排版坐标表** |

## 两条路，按需选

**路线 A：直接改模版（最快）**
1. 打开 `templates/strategic-ppt-template.pptx`
2. 替换照片：把 `photos/ph01.jpg` … `ph12.jpg` 换成你自己的（**文件名保持不变**，模版按页轮换引用；16:9，≥1600px 宽）
3. 全篇搜索 `【` 逐个替换占位内容
4. 按需增删页面（模版已含全部骨架各一页）

**路线 B：用代码生成（页面多时更快）**
```python
import sys; sys.path.insert(0, "assets")
from deck_kit_generic import DeckKit, Theme, ThemeWarm

k = DeckKit("汇报.pptx", asset_dir="photos")
s = k.slide()
k.page_cover(s, "hero.jpg", "KICKER", "主标题", "副标题", "左页脚", "右页脚")
k.save()
```
重新生成模版：`python3 assets/build_template.py`

## 这套设计系统是什么

**图为主、文字为辅的叙事型排版**：一张有纵深的真实照片当舞台，一条上升的线当叙事骨架，一排图标+数字当证据。观众视线沿时间或增长的斜线往上走，文字只解释图已经讲清的事。

区别于普通商务 PPT（标题+要点列表），这套是**视觉隐喻 + 极简文字 + 数据锚点**。

## 配图密度规则（50 页级别的硬指标）

| 指标 | 标准 |
|---|---|
| 照片页占比 | **≥ 50%**（50 页版实测 26/50 = 52%） |
| 不同照片数 | **≥ 20 张**（源图库 28 张时够用） |
| 单张出现次数 | **≤ 2 次**（超过 2 次观众会觉得「素材不够」） |
| 同章节内重复 | 隔页不重复 |
| 封面/结尾/章节页 | 用最有气势的 3 张 |

**自查脚本**（改完跑一遍）：
```python
import hashlib, os
from collections import Counter
from pptx import Presentation
named = {hashlib.md5(open(f"photos/{f}", "rb").read()).hexdigest(): f
         for f in os.listdir("photos") if f.endswith(".jpg")}
p = Presentation("out.pptx"); cnt = Counter(); pages = 0
for s in p.slides:
    for sh in s.shapes:
        if sh.shape_type == 13:
            cnt[named.get(hashlib.md5(sh.image.blob).hexdigest(), "?")] += 1
            pages += 1
print("有图页:", pages, "| 不同图:", len(cnt), "| 最多重复:", max(cnt.values()))
assert max(cnt.values()) <= 2, "有图重复超过 2 次"
```

## 五条硬规则

1. **先备图，再排版**。不要先做版面再找图。全套照片统一色调。
2. **照片占比 ≥55%**。只占 30% 会立刻露出「PPT 感」。文字压在图上，不是图上文下各半。
3. **文字是配角**。标题 ≤2 行每行 ≤8 字；导语 ≤4 行；数据说明 ≤6 字；留白 ≥30%。
4. **图标全线性单色**（1.5px 描边）。不要彩色/面性/3D，会和摄影风格打架。
5. **数据必须有来源**。每个数字标来源或写「行业公开数据」；测算值必须标注为测算。

## 字体（最容易踩的坑）

- **中文用 `Hiragino Sans GB`**（macOS 自带，LibreOffice 也能正确渲染）
- **绝对不要用 `PingFang SC`**：在没装该字体的渲染器里会被替换成楷体/书法体，正文直接不可读。这个坑已经踩过一次。
- Windows 交付可改 `Microsoft YaHei`；西文用 `Helvetica Neue`

## 配色

默认「深蓝海风」（战略/科技/ESG）：

| 角色 | 色值 |
|---|---|
| 主色 | `#0B3A4A` → `#062734` |
| 强调 | `#3FBFB0` |
| 亮点 | `#E8B923` 金黄（里程碑、命门数字） |
| 文字 | `#FFFFFF` / `#BFE3E6` |
| 浅底 | `#F5F8FC`；深字 `#12233A` / `#5A6B7F` |

暖调变体 `ThemeWarm`（消费/餐饮）：深棕 `#1E1A16` + 金黄。**全套不混色**。

## 40-60 页的通用结构

| 页段 | 内容 | 骨架 |
|---|---|---|
| P01-04 | 封面 / 执行摘要 / 目录 / 关键数字 | 封面 + 分栏 + 网格 |
| P05-16 | 市场：规模、细分、定价、痛点、政策、PEST、SWOT、五力、格局 | hero + 浅色页 |
| P17-20 | STP / 差异化 / 价值曲线 | 四卡 + 2×2 |
| P21-31 | 产品矩阵 / 各产品详情 / 方法论 / 运营日历 | 三层矩阵 + 详情页 |
| P32-36 | 资源：资产、接口、导师池、场地 | 四列卡 |
| P37-45 | 商业模式 + 财务 | 表 + stat + 条图 |
| P46-50 | 合作结构 / 风险 / 里程碑 / 结尾 | 双栏 + 关卡卡 |

## 财务页四件套（缺一件就会被质疑）

1. **单位经济学**：单笔收入、变动成本逐项拆、毛利、毛利率
2. **静态三情景**：保守/基准/乐观，同一成本结构、不同规模假设
3. **动态多年**：每列由「量×价×人」推导，**不要用增长率外推**
4. **敏感性与现金**：关键变量对毛利的影响 + 月度现金流最低点

再加一条：**诚实声明**——明确写哪些是假设、哪些必须换成真实报价。

## 反模式

- 渐变文字、玻璃拟态、多重投影、3D 立体字、彩虹渐变、emoji
- 每页一个模板（骨架要轮换：照片页/浅色页/表格页交替）
- 数据无来源、只报乐观数、把测算值当已实现结果
- 正文小于 8pt（投影和打印都会糊）
- 攻击性表述指代具名竞品

## 交付检查清单

- [ ] 全文无 PingFang SC（用 `grep -c "PingFang"` 查 XML）
- [ ] 每页有导航条与页码
- [ ] 每个数字有来源或标注测算
- [ ] 首年亏损/最坏情形被明确写出
- [ ] 照片统一色调，无拉伸变形
- [ ] 用 LibreOffice 转 PDF 抽查渲染

渲染抽查（macOS）：

```bash
rm -rf /tmp/lo_p && /Applications/LibreOffice.app/Contents/MacOS/soffice \
  -env:UserInstallation=file:///tmp/lo_p --headless --norestore \
  --convert-to pdf --outdir /tmp out.pptx
```

逐页看四件事：文字是否溢出卡片、标题是否与章节号重叠、表格最后一行是否被底栏盖住、深色页文字对比度是否够。

## 已知坑（都是实测踩出来的）

| 症状 | 原因 | 解法 |
|---|---|---|
| 中文变成书法体/楷体 | 用了 PingFang SC，渲染器无此字体 | 换 Hiragino Sans GB |
| 深色页白字看不见 | 文字下方是亮照片，没加深色遮罩 | 加 `mask()`，a1≥45 |
| 表格某几行看不见 | 斑马纹只给奇数行，偶数行白字落在亮背景上 | 表格加深色底板 `mask(a1=97,a2=97)` |
| 标题压住章节号 | 标题 y < 1.80 | hero 页标题从 1.80" 起；章节号用 32pt、词用 7.5pt |
| 图片被拉伸 | 用了 `add_picture` 指定宽高 | 用 `pic_fill()` 等比裁切 |
| 页码与内容不符 | 手工写页码，插页后错位 | 用 `k.page_no(s)` 自动编号 |
