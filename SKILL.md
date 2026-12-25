---
name: feishu-meeting-summary
description: 把飞书会议整理成书面总结时使用 —— 用户丢来 docx 智能纪要链接、妙记(minutes)链接、或两者混合，要求"写会议总结/细致一点/不要太水"；也适用于多个链接可能属于同一场会、需要合并，或必须读逐字稿而不能只信 AI 纪要的情形。含 lark-cli 授权、docx 与 minutes 取料、逐字稿通读、语音识别错字校正、总结骨架、落成飞书文档与自查。
whenToUse: 用户给出飞书会议链接并要求会议总结、会议纪要、周会复盘、录音整理，或要求把既有 AI 纪要改写得更细致时。
---

# 飞书会议总结

把一场会从链接变成一份能直接开会用的书面总结。核心不是复述 AI 纪要，而是**用逐字稿重建这场会真正的判断链**。

## 铁律（违反任一即失败）

1. **必须拿逐字稿。** AI 智能纪要是压缩产物，会系统性丢掉：客户风险、竞争推理过程、领导对个人的批评、自我反思、分歧与未决项。实测三场会里，纪要么掉的关键信息包括「客户处于危险状态」「不要跟头部抢九宫格」的完整推理、「我们挺有毛病的，到现在才发现」，以及整段关于执行不到位的质询。**只读纪要写出来的总结一定是水的。**
2. **多链接先判是否为同一场会。** docx 纪要的「录音时间」与妙记的时长/起始时间一致，就是同一场会的两个产物（不同入口、不同 AI 纪要模板）。合并写一份，不要出两份。合并后内容互补，信息量显著高于任一单份。
3. **不编造。** 逐字稿里没有的不写。所有数据点（消耗金额、预算、比例、日期、人名）必须能在原文找到出处。宁缺勿造。
4. **区分「已决议」与「分歧未定」。** 会上没达成一致的方向，明确写成分歧并注明靠什么裁决（通常是下周数据），不要伪装成结论。
5. **每条待办必须有负责人。** 没有指向到人的事项，标「待认领」，不要默认挂给主持人。

## 第一步：授权（lark-cli）

用户身份令牌约一周过期。出现 `need_user_authorization` / `refresh_token expired` 就是过期了。

```powershell
# 1. 发起 device flow，一次把域给全，避免反复授权
lark-cli auth login --domain "docs,drive,minutes,vc" --no-wait --json

# 2. 生成二维码，URL 与二维码一起给用户，本轮结束
lark-cli auth qrcode "<verification_url>" --output "C:\Users\<user>\Documents\feishu_auth_qr.png" --size 320

# 3. 用户确认后，用上一步的 device_code 换 token
lark-cli auth login --device-code "<device_code>" --json
```

**PowerShell 坑**：`--domain docs,drive` 会被解析成两个参数并报 `unknown domain "docs drive"`。必须加引号 `--domain "docs,drive,minutes,vc"`。

**能力边界**：bot 身份能读文档，但建出来的文档落在应用空间，用户打不开。要在用户云空间建文档，必须走用户授权。

## 第二步：取材料

| 链接类型 | 命令 |
|---|---|
| `feishu.cn/docx/<token>` | `lark-cli docs +fetch --doc "<token或URL>" --doc-format markdown --as user -q '.data.document.content'` |
| `feishu.cn/minutes/<token>` | `lark-cli minutes +detail --minute-tokens "<token>" --summary --todo --chapter --transcript --as user --output-dir "<dir>"` |

妙记一步到位的产物：`summary`（与纪要正文同源）、`chapters`（带起止毫秒的章节摘要，是最好的内容地图）、`todos`、`transcript_file`（逐字稿落盘路径）。

**找逐字稿的捷径**：docx 纪要末尾的「相关链接」里常带一条「文字记录」docx，那是同场逐字稿的文档版。妙记的 `--transcript` 也能直接落盘。两条都试，取更完整的一份。

## 第三步：读逐字稿

先量规模再决定读法：

```powershell
$t = [System.IO.File]::ReadAllText($path)
Write-Output "LEN=$($t.Length) LINES=$(($t -split "`n").Count)"
($t | Select-String -Pattern 'user-name="([^"]+)"' -AllMatches).Matches | ForEach-Object { $_.Groups[1].Value } | Group-Object | Sort-Object Count -Descending
```

- 三万字符以下：一次读完。
- 五万到十万：分两到三批，按 `offset`/`limit` 推进，不要抽样跳读。
- 发言人计数用来确认谁是主导者、谁被追问最多，这直接决定总结的重心。

**发言人归属必须核对。** 妙记版常出现「说话人 1 用 u1 的设备」这类标注，配合 `<cite user-name="...">` 才能对准真名；同一份稿里编号可能漂移（说话人 2/3/4 混用同一 uid）。核对方法是看上下文动作：谁在投屏、谁被要求「你先讲」、谁的周报在被评审。

## 第四步：判断这场会的性质

骨架取决于会议性质，不是套模板。三种典型：

| 性质 | 特征 | 总结重心 |
|---|---|---|
| **部署会** | 组长先讲复盘再下指令，出现大量「下周」「本周」 | 决策清单 + 责任分派 + 为什么这么定 |
| **方法论转向会** | 全场反复追问「为什么起量」「依据从哪来」，成员答不上来 | 追问链本身 + 产生的认知突破 |
| **验收纠偏会** | 拿上周作业逐条对账，出现「上周说的没做」「你说服不了我」 | 缺口清单 + 合格示范的对照 + 改进要求 |

同一系列周会常有递进关系（做新东西 → 转向用户 → 验收执行）。识别出来后在开头点明，读者才知道这场在系列里的位置。

## 第五步：骨架

```markdown
| 项目 | 内容 |  ← 会议信息表：主题/时间/参会/性质/记录依据
| 一、会议核心命题 | ← 这场会最本质的一句话是什么，附定调原话
| 二～N、分业务线 | ← 每条线内部按「近况数据 → 问题 → 判断 → 部署」展开
| 方法论/共识 | ← 会上提炼出的可复用规律，跨业务
| 工作流程与机制 | ← 制度性安排、协作规则
| 待办事项 | ← 表格：#/事项/负责人/时间/交付标准
| 遗留问题与风险 | ← 没解决的、被推迟的、未来会爆的
| 校正说明脚注 | ← 改了哪些 ASR 错字，哪些读音待确认
```

写作要点：

- **引言用原话，不用转述。** 组长的定调句、关键判断句直接引，加粗。转述会稀释掉全部力量。
- **推演过程比结论值钱。** 一场会里最有价值的是「为什么」，不是「做什么」。把「追问 → 答不出 → 再追问 → 得出」的链条写出来。
- **正反对照。** 有人做得好、有人被批，把两边的具体差异摆出来（数据、动作、原话），比单方面批评或表扬有用得多。
- **数据必须带业务基线。** 「消耗 1000 多」在不同预算的业务里含义完全不同，写的时候把日预算一起给。
- **未决项单独成节。** 分歧不是瑕疵，是下周的看点。
- **风险章要写「为什么这是风险」**，不是复述事实。

## 第六步：ASR 错字校正

这类业务会议有稳定的错字模式，先全局替换再动笔：

| 转写结果 | 实际 |
|---|---|
| 各站 / 个站 / 歌赛 / 各债 | 个债 |
| 船票 | 传票 |
| 亏屏 / 灰屏 / 推屏 / 亏品 | 窥屏 |
| 星图 / 新图 | 新形式 |
| 老九 / 老舅 | 劳纠 |
| 打柜字 | 打巨字 |
| 数图 / 树图 | 竖图 |
| 前贴 / 前提 | 前贴（区分「前贴」与「上贴」） |
| 三次元 | 三次元（保留，指真实生活场景） |

**人名尤其危险。** 智能纪要正文里的姓名标注（形如 `张三(阿三)` 的花名格式）才是权威来源。读音相近的花名一律按纪要写法，不要按听觉判断。用户纠正过的人名要补进脚注，避免下次重犯。

**保留原音的情况**：客户名、导演/演员名、工具名等无法确认的专有名词，标注「（音）」并在脚注说明待确认，不要猜一个像样的字填进去。

## 第七步：落成飞书文档

用户要的是能直接改的飞书文档，不是本地 md。

```powershell
# 1. 本地成稿后，去掉首行 H1（标题改由 --title 传入，否则重复）
$t = [System.IO.File]::ReadAllText($src) -replace '^# [^\r\n]*\r?\n+', ''
[System.IO.File]::WriteAllText($dst, $t, [System.Text.UTF8Encoding]::new($false))

# 2. 创建到用户「我的空间」
lark-cli docs +create --title "<标题>" --content '@./_feishu_import.md' --doc-format markdown --as user --parent-position my_library --json
```

- `--content '@file'` 只接受**当前工作目录下的相对路径**，绝对路径报 `unsafe file path`。
- GFM 表格、引用、加粗、列表、`---` 分隔线均原生支持，不会丢格式。
- 字面量 `<` `[` `]` 需转义；`**加粗**` 与 `*斜体*` 是想要的语法，不要一起转义。
- 修订用 `+update --command overwrite`（自己刚创建的文档、无他人改动时才安全）；局部改动用 `str_replace` 或 `block_replace`。
- 用完后删掉临时导入文件。

### 7.1 必须核验实际可访问链接（这个坑踩过两次）

`--parent-position my_library` 创建出来的文档，**在这个用户的环境里会挂到 wiki 节点下**。`docs +create` 返回的是 `/docx/<obj_token>`，**这个链接打不开，会提示「文档不存在」**。必须换成 wiki 节点链接再交付。

```powershell
# PowerShell 里 JSON 含引号会被剥掉，写文件再用 @file 传参
$p = "$env:TEMP\wiki_params.json"
[System.IO.File]::WriteAllText($p, '{"token":"<create 返回的 document_id>","obj_type":"docx"}', [System.Text.UTF8Encoding]::new($false))
lark-cli api GET "/open-apis/wiki/v2/spaces/get_node" --params "@$p" --as user
```

- 返回里有 `node_token` → 真实链接是 `https://<tenant>.feishu.cn/wiki/<node_token>`
- 返回报错或没有节点 → 才用 `/docx/<document_id>`
- 核验后用 wiki token 再 fetch 一次，确认内容和结构都读得到，再把链接发给用户

`drive +search` 也能看到真实 URL（`entity_type: WIKI` + `wiki/` 链接），但**刚创建的文档索引有延迟**，实测搜不到，不能作为唯一依据；get_node 是实时的。

## 第八步：自查（交付前必做）

```powershell
$full = lark-cli docs +fetch --doc "<doc_id>" --doc-format markdown --as user -q '.data.document.content'
# 表格是否完整：数竖线
([regex]::Matches($full,'\|')).Count
# 保存结构对不对
lark-cli docs +fetch --doc "<doc_id>" --scope outline --doc-format markdown --as user
```

逐项确认：

- 交付给用户的链接是**实际可打开的那一条**（wiki 节点已核验，不是 create 返回的 docx 路径）。
- 大纲章数与本地稿一致，没有丢章。
- 表格竖线数对得上（每张表的列数累加），说明表格没被降级成纯文本。
- 校正过的错字全局搜索确认为 0（脚注里的对照除外）。
- 待办每行都有负责人和时间。
- 数据点抽查两三处，回逐字稿比对原文。
- 临时文件、二维码图片已清理。

## 反馈闭环

用户会纠正错字和专有名词。**收到纠正后要做三件事**：改本地稿、同步改飞书文档（`overwrite`）、把新词条补进上面的校正表。这是这份 skill 持续变准的唯一方式。

## 交付话术

回复给用户的正文要给出实质内容，不能只说「已生成」。至少包含：链接、这场会的核心命题一句话、两三处只有读了逐字稿才能发现的点、待办规模和风险提示。让用户不点开文档也知道值不值。
