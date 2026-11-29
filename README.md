# BJTU Proposal 14 · 北交大硕士开题报告技能

上传学生自己的 pre，即可把开题材料整理成一份可编辑的 14 页 PowerPoint。这个个人维护的模板直接派生自项目作者的《北京交通大学硕士学位论文开题报告（模板框架）》，保留了原稿页面尺寸、两套幻灯片母版、原版布局和五部分汇报顺序。

![14 页模板封面](assets/preview.png)

## 安装与使用

```sh
mkdir -p ~/.codex/skills
git clone https://github.com/786262170/artifact-template-bjtu-proposal-14.git ~/.codex/skills/artifact-template-bjtu-proposal-14
```

打开新的 Codex 会话，上传已有 PPT、PDF、Word 或文字提纲，并输入：

> 请用 $artifact-template-bjtu-proposal-14 整理我的开题汇报。保留原有的技术路线、方法和研究计划页；将前期结果与待验证的设想写清楚。

更新时在克隆目录运行 `git pull --ff-only`。也可以下载源码 ZIP，解压后把目录改名为 `artifact-template-bjtu-proposal-14`，放入个人技能目录。需要其他学校可用的简化框架时，见 [Proposal Pre 14 通用版](https://github.com/786262170/artifact-template-proposal-pre-14)。

## 模板与工具

- [14 页底稿](assets/reference.pptx) 可直接在 PowerPoint 中编辑。第 8 页含步骤与方法细节，第 10 和 11 页分别呈现实验设计与已有证据，第 13 页支持与日期对应的甘特图。
- [填充工具](scripts/fill.py) 负责按字段写入文本、图片、讲稿及阶段进度条。在虚拟环境安装 `python -m pip install "python-pptx>=1,<2"` 后即可使用。字段与命令见 [SKILL.md](SKILL.md)。
- [维护脚本](scripts/prepare_template.py) 用于从指定原稿重建随包底稿。命令为 `python scripts/prepare_template.py 原稿.pptx 新底稿.pptx`。对应原稿的 SHA-256 是 `0fef0989560339a44b6b60e39cf046802f9e2aef7353c1a7e84a70a933fcce17`。日常使用直接打开随包底稿即可。

## 来源与许可

原稿带有“豆包 AI 生成”标识。公开版在封面、目录和尾页沿用原稿的北交大校徽与中英文校名组合标识，并保留原位置和尺寸。尾页保留文字来源说明，第 12 页的箭头可编辑。示例讲稿、固定实验结论和示例日期已清理。

本项目由个人维护。技能说明、脚本和作者提供的模板内容采用 [MIT 许可](LICENSE)。模板内的学校组合标识不在 MIT 授权范围内。学校名称、徽标及其他第三方权利由各自权利人保留，学生资料与第三方研究图表依其各自授权使用。
