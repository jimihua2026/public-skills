# 数据和执行说明

脚本只处理已核实的记录。查证、鉴别图片、确定发售日和处理用户旧表由执行者负责。不要要求用户手填 JSON。用工作区保存本次数据，按任务新建目录，运行时将当前目录设为该目录。Skill 目录是只读模板来源。

## 数据约定

工作区准备 UTF-8 的 `cards.json` 数组，原图放在 `media/`。每个实体版本一条记录。下面是来自以往项目的两条样例。正式任务须替换为本次核实的资料，图片不随 Skill 提供。

```json
[
  {
    "id": "M01", "group": "超级大力鳄", "target": "超级大力鳄",
    "date": "20251219", "code": "MC", "no": "169/742",
    "name": "メガオーダイルex", "zh": "超级大力鳄ex",
    "finish": "普通版", "title": "スタートデッキ100 バトルコレクション",
    "note": "侧面张口，注意与同号镜面闪区分",
    "img": "48885.jpg", "url": "https://www.pokemon-card.com/card-search/details.php/card/48885/regu/all",
    "aliases": "Mega Feraligatr ex", "status": "待收"
  },
  {
    "id": "C12", "group": "客串", "target": "小锯鳄",
    "date": "20091026", "code": "L-P", "no": "028/L-P",
    "name": "ヤドン", "zh": "呆呆兽", "finish": "达美乐标志",
    "title": "ドミノ・ピザ わくわくポケモンパック",
    "note": "【呆呆兽】小锯鳄在右上角抛接苹果",
    "img": "25319.jpg", "url": "https://www.pokemon-card.com/card-search/details.php/card/25319/regu/all",
    "more": "https://pokecameos.com/pokemon/totodile"
  }
]
```

| 字段 | 写法 |
|---|---|
| id | 1 至 4 个大写字母加至少 2 位数字，每个分类选不冲突的前缀。保留旧编号，新项目可用 C 表示客串，D 表示另列。 |
| group、target | 分类须与 --groups 的一个角色完全一致，或为「客串」「另列」。target 为实际出现的中文目标，多个用顿号分开。 |
| date | 八位字符串 YYYYMMDD。缺日写 00，缺月日写 0000。脚本把未知日排当月末、未知月排当年末，不猜某日。连年都未知先列待查。 |
| code、no、title | 发行系列、实际卡号、日文商品或活动名。前导零和分母写成字符串。无号码写「无编号」。旧版用可辨识的系列简称，另保留完整产品名。 |
| name、zh、finish、note | 原卡日文名、中文名、版本、辨认要点。客串 zh 是原卡的中文名。提供可核查的卡面差异，不写卡价、持有人或交易细节。 |
| img、url、more | 图鉴和打印必须有 img，填写 media 下的单个文件名。url 必填，使用直接公开的卡片资料链接。more 是可选的独立佐证。脚本检查 URL 格式与写入位置，链接内容由执行者实查。 |
| status、aliases | 可省略。status 只用待收、在途、已收，默认待收。aliases 是图鉴检索别名。收藏状态只进入 Excel。用户私有备注保留在原件或私用副本，不混入公开图鉴或打印提示。 |
| product、variant | 可省略。默认按 code 和 title 区分产品。不同预组名称相似时明确 product，多个来源对同一产品的别名应合并。variant 用于已确认的同号同工艺不同实卡，并在 note 写出差异。不要用它绕过重复报警。 |
| sort_no、sort_finish、extra | 默认提取卡号首个整数，无编号置后。非数字序号可显式给 sort_no。sort_finish 从 0 起给版本顺序。镜面版可写数字 extra=1，默认晚于普通版。多个同级版本按输入顺序。 |
| half、print_title、print_note | 只在原图是一张横向两卡拼图时指定 left 或 right，两条记录各用一半。长标题或说明导致小于 6.2 pt 时，提供短日文产品名或中文辨认短句。简写只影响打印，保留卡号、版本和辨认依据。 |

## 命令

以下示例适用于 Windows Codex，使用当前用户的运行时。其他环境替换解释器和模块目录。从其他位置加载 Skill 时用实际安装目录。不要在 Skill 内创建临时数据。

```powershell
$homeDir = if ($env:CODEX_HOME) { $env:CODEX_HOME } else { Join-Path $HOME '.codex' }
$run = Join-Path $homeDir 'skills/ptcg-jp-binder/scripts/binder.py'
$runtime = Join-Path $HOME '.cache/codex-runtimes/codex-primary-runtime/dependencies'
$py = Join-Path $runtime 'python/python.exe'
$env:PTCG_NODE = Join-Path $runtime 'node/bin/node.exe'
$env:NODE_PATH = Join-Path $runtime 'node/node_modules'
$env:PYTHONUTF8 = '1'
$job = @('小锯鳄进化组','--groups','小锯鳄,蓝鳄,大力鳄,超级大力鳄','--cards','cards.json','--media','media','--out','outputs')
& $py $run @job
```

--groups 按期望的进化顺序用英文逗号连接，不写客串和另列。默认核对日期是执行日，历史截止日用 --as-of YYYY-MM-DD。预检通过后，在以下命令中选符合当前阶段的**一条**执行。

```powershell
# 用户要先看清单
& $py $run @job --emit xlsx
# 清单确认后，数据不变时补另两份
& $py $run @job --emit html pdf
# 直接生成三份
& $py $run @job --emit html xlsx pdf
```

- 预检只用 Python 标准库。HTML 需 Pillow。Excel 需 Node.js、@oai/artifact-tool、lxml 和 openpyxl，后者只读验收。PDF 需 Pillow、ReportLab、pypdf、PATH 下的 pdftoppm 和中日文字体。不要以 Python 的 -O 模式关闭字体检查。脚本不联网、不安装依赖、不调用打印机。
- Windows 默认从 C:/Windows/Fonts 读取微软雅黑、游ゴシック和 Segoe UI。环境不同可设置 PTCG_FONTS 指向具有相同文件名的字体目录，或在工作区副本调整 print_a.py 的字体映射，重新核对字形与宽度。不要把系统字体打包进 Skill。
- 脚本要求同名输出不存在，若已有成品，改用新的 --out 目录。只有所选格式全部通过内置检查才写入目标文件。核对日期应是实际资料截止日，复用历史数据须显式传原日期。不要用旧图和新日期制造已完成复核的印象。
- 同一批资料未改动时使用同一个 cards.json。发现漏卡或错位后要修正源数据并重建相关文件。若只有用户原表，需要先将原行与独立实卡对应，决定可迁移字段后再生成。此程序不会自动无损往返用户任意 Excel 的公式、批注或自定义列。
- 只要样稿时在独立目录选早期卡、长名称、异闪、客串等代表记录运行。只要核对清单时不生成 PDF。非 A 款或非标准尺寸需要调整工作区脚本副本及尺寸断言。
- 验收时用浏览器离线解码所有图片，逐个切换筛选按钮并核对数量，再测试窄屏与放大。用 pdftoppm 抽查第一页、末页和最难排的页面。另行打开 Excel 查看截字和行高。脚本通过不等于资料来源、视觉效果或实体打印已验证。
