# 把热爱变成行动 · 漫画竞选

12 页独立正文的完整动态 PPT 模板；动画准备页另计。示例文案为虚构，网络照片中的人物不对应示例履历。优先使用网络现成素材，不调用绘图模型。

## 直接使用
打开本目录 PPTX，用支持 Morph 的 Microsoft PowerPoint 放映。`预览.mp4` 为实际 PowerPoint 导出。`版式总览.jpg` 和 `动效分镜.jpg` 用于快速判断是否符合任务。

## 让任意 Agent 修改
只读本文件、`content.json` 和 `效果规格.md`。替换 JSON 文案、配色与 assets 中素材，然后运行：

```sh
python -m pip install -r requirements.txt
python build.py content.json result.pptx
```

已有依赖时跳过安装。无需任何模型 API。Python 3.10+。字体为 Microsoft YaHei；其他系统安装等效中文字体时排版需重检。脚本支持系统 Noto Sans CJK，也支持在脚本旁 `fonts/` 放入 NotoSansSC-Regular.ttf 与 NotoSansSC-Bold.ttf。字体改变不保证像素一致。

只修改 `title`、`english`、`accent`、`images`、`hero`、`slides` 与 `seconds`；图片路径相对 JSON。每页包含 `title`、`body`、`layout`。layout 可选 cover、closing、editorial、statement、cards、timeline。正文过长先拆页，不强缩字号。旧稿逐字保留任务需先提取正文与备注映射到输入，再对照校验；本生成器不自动解析任意旧 PPT 布局。

开场内嵌视频的文字修改必须重跑生成器。原生正文可直接编辑。不要用静态编辑视图判断动效；先看预览，再用目标播放器放映。缓存会检查输入数据；替换同名图片后删除 `media/` 中相应 opening.mp4 以强制更新。

## 验收
检查斜切构图、红黑白对比、人物破框与完整竞选叙事。采用网络人物素材与原创版式，不声称逐帧复制原作中的游戏视频素材。

`*.checks.json` 为结构与文字检查，`render-verified.json` 为 PowerPoint 渲染记录，`overflow.json` 为文字溢出检查，`motion-review.json` 为关键帧播放检查。没有后两项验证时不声称动态已验证。仅保证已测播放器，不能承诺所有模型或播放器输出一致。

## 素材与重现
参见 `素材来源.md`。所有文件保存在本目录，保持结构即可跨目录迁移。`build.py` 是确定性生成器；运行它比重新让模型编写动画更节省重复推理。实际 Token 节省比例取决于 Agent，不给出未经测量的百分比。
