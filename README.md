# BJTU Proposal 14 · 北交大硕士开题报告技能

上传已有的汇报材料（PPT、PDF、Word 或文字提纲），Codex 会按北交大 14 页硕士开题框架整理成可编辑的 PowerPoint。

![14 页模板封面](assets/preview.png)

## 安装与使用

```sh
mkdir -p ~/.codex/skills
git clone https://github.com/786262170/artifact-template-bjtu-proposal-14.git ~/.codex/skills/artifact-template-bjtu-proposal-14
```

打开新的 Codex 会话，附上材料，可以这样提要求：

> 请用 $artifact-template-bjtu-proposal-14 整理我的开题汇报。保留技术路线、研究方法和计划页，区分已有结果与待验证的设想。

更新时在克隆目录运行 `git pull --ff-only`。也可以下载源码 ZIP，解压后把目录改名为 `artifact-template-bjtu-proposal-14`，放入个人技能目录。需要其他学校可用的简化框架时，见 [Proposal Pre 14 通用版](https://github.com/786262170/artifact-template-proposal-pre-14)。

## 模板与工具

- [14 页底稿](assets/reference.pptx) 可直接在 PowerPoint 中编辑。第 8 页含步骤与方法细节，第 10 和 11 页分别呈现实验设计与已有证据，第 13 页支持与日期对应的甘特图。
- [填充工具](scripts/fill.py) 负责按字段写入文本、图片、讲稿及阶段进度条。在虚拟环境安装 `python -m pip install "python-pptx>=1,<2"` 后即可使用。字段与命令见 [SKILL.md](SKILL.md)。
- 维护者可用[重建脚本](scripts/prepare_template.py)从指定版本的原稿生成底稿。

## 来源与许可

本模板根据维护者的《北京交通大学硕士学位论文开题报告（模板框架）》整理，由个人维护。原始框架使用豆包 AI 辅助制作。

技能说明、脚本和模板中的原创内容采用 [MIT 许可证](LICENSE)。北京交通大学校徽与中英文校名组合标识的权利由其权利人保留，项目的 MIT 许可不涵盖该标识。
