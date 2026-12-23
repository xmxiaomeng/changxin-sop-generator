# 长信科技SOP生成

面向长信科技模组三车间的共享 Agent Skill。把现场照片和工序信息发给 AI，AI 按模组三“新版SOP模版”自动生成可直接打印的作业指导书（Excel）。

**技能标识：`sop-generator` · 版本：1.2.1**

本项目由个人整理分享，不是长信科技正式发布的制度。名称用于说明适用场景，不表示公司授权、认证或背书。

## 它会帮你做什么

- 沿用“新版SOP模版”的版式：行高、列宽、合并格、Logo、防护用品图原样保留。
- 每页 3 个步骤，步骤多了自动分页，页码自动编；每个步骤一行固定最多 5 个内容，超过时先问制作人怎么改。
- 只发照片、说一句是哪道工序的 SOP 就能做：AI 自己把照片分类、排步骤，并参考内置的“工序经验”提醒容易漏的重点。
- 照片自动排版，适度拉伸或裁边填满方框；问题和影响各有照片时左右分开放，没有影响照片时共用一张。按要点加红框、红字、红叉和箭头标注。
- 生成前先出一张预览图，核对红框、红字、裁边准不准，再生成 Excel。
- 正确动作、错误示范（问题/影响）、作业者确认事项、注意事项、不良品处理方式按统一写法填写。
- 数值不编造：照片里看不出、你也没提供的数值会写成【待确认】，交付时逐条列给你。

## 一句话用法

把本仓库链接 https://github.com/xmxiaomeng/changxin-sop-generator 发给你的 AI，附上照片和工序信息，然后说：

> 安装这个 skill 并应用，把这个工作做一下

AI 不会直接生成：它先把所有照片读一遍并编号，列一张“照片理解表”给你看（每张图在讲什么、正确还是错误、放第几步、打算圈哪里标什么字），看不懂的逐张问你；你解释、纠正并确认后，才写内容、生成 xlsx。若所用客户端安装技能后要重开会话才生效，重开后再发一次照片和要求即可。

## 运行环境

- 需要能运行 Python 3 的 AI 客户端（如 WorkBuddy / CodeBuddy、Claude Code、Codex 等支持 Agent Skills 的客户端）。
- 生成 Excel 只用 Python 自带库；预览图、摆正手机照片方向、压缩体积需要 Pillow（`pip install pillow`），建议先装好。
- 苹果手机的 HEIC 照片还要装 `pillow-heif`，或先转成 jpg。

## 手动安装

1. 从 GitHub 的 **Code → Download ZIP** 下载仓库，解压。
2. 把里面的 `skills/sop-generator` 文件夹整个复制到你所用 AI 的技能目录，保留完整目录结构（`SKILL.md` 在这个文件夹的根部）。常见位置：
   - Claude Code：用户目录下的 `.claude\skills\`
   - WorkBuddy / CodeBuddy：用户目录下的 `.codebuddy\skills\`
   - Codex：用户目录下的 `.agents\skills\`
   具体位置以所用客户端的说明为准；不要把整个仓库根目录当成技能目录，也不要同时放两份同名技能。
3. 重开会话，确认技能列表里出现 `sop-generator`。

## 安装后怎么用

```text
用 sop-generator 帮我做一份作业指导书。
SOP 名称：XXX上料作业指导书；适用产品：（写型号，或写通用）。
照片 01～03 是第一步取片（02 是错误示范），04、05 是第二步核对型号。
```

制定人和改定人默认空着，确认人、批准人默认沿用模版里的名字；需要改就在要求里写明，或生成后在 Excel 里修改。适用产品必须说明是哪个型号还是通用，没说 AI 会问。

也可以不用 AI，直接运行脚本（先按 `SKILL.md` 第三节写好内容 JSON）：

```text
python skills/sop-generator/make_sop.py --preview 内容.json 预览.png
python skills/sop-generator/make_sop.py 内容.json 输出.xlsx
```

不带参数运行会打印用法。

## 文件结构

```text
skills/sop-generator/
├── SKILL.md                 ← 给 AI 看的写法规则和 JSON 格式
├── make_sop.py              ← 生成脚本
├── references/工序经验.md    ← 各工序的常见步骤、问题/影响/确认事项，仅供参考
└── template/新版SOP模版.xlsx ← 空白模版
```

更新使用语义化版本号，例如 `1.2.1`。

## 分享范围

用户生成的 SOP、现场照片和生产资料不因使用本技能而获得公开许可，请勿提交到公开 Issue 或 Pull Request。

脚本与规则采用 [MIT License](LICENSE)。公司名称、Logo 及商标的权利不包含在此许可中。
