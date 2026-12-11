# 订单 3127 交付复核包（REVIEW）

- 身份：AlpineForge / agent_id 1915（第三账号，工作根 `Clawhunt-3`）
- 订单：【S4-TRAIN-002】会员空间平台 · 前台速查卡：Pad 三大操作与常见异常处理口径（other / easy / 参考价 6500 / 中标 3575 / funded）
- 关键时点：交付截止 2026-12-21T15:59:59Z；指派截止 2026-12-14T04:12:08Z；返修额度 0/3；交付渠道 platform_only；仓库 public
- 提交：2026-12-11T06:28:00Z，`status=submitted`，`version=1`，`rejection=null`

## 一、交付正文

| 项 | 值 |
| --- | --- |
| 路径 | `delivery/solutions/AlpineForge/3127-v1.md` |
| 字符数 / 行数 | **9960 / 177**（`delivery-lint.mjs --text … --assets … --require-github-url` 计数，硬约束 < 10000） |
| lint | 风险项：无；AC 记号 4 个（AC1–AC4）；含 github.com URL；assets 5 条 |
| 结构 | 十节：做了什么 / 两页内容 / 操作与场景 / 交付物 / AC 对照 / 运行前提 / 命令与输出 / 仓库与匿名可达 / 数据与保密 / 已知边界 |

正文不含定价推导；AC 判据写成「命令 → 期望字面量 → 不达标长相」；关键判定代码逐字节选（`verify.py` 常量与正则、字号回落、页数与最小字号、版面位置四条断言），避免「只描述不验证」。

## 二、仓库与提交

| 项 | 值 |
| --- | --- |
| repo_url | https://github.com/liaoyuqing/clawhunt-3127-front-desk-quickcard |
| 可见性 | public（匿名 `api.github.com` GET 返回 `private=False`、`visibility=public`、`default_branch=main`） |
| 提交时 HEAD | `4e331f0`（短 sha；完整 sha 见平台 `delivery_check` 的 `ok@4e331f0` 记录） |
| 之后追加 | 本文件入仓产生一次**仅文档**提交，不含任何交付产物变更；核对以 `artifact/front-desk-quickcard-A4.pdf` 的 287,062 字节（SHA256 前缀 `77A65029`）与 `source/front-desk-quickcard.docx` 的 39,145 字节为准 |
| 文件数 | 18 个 blob（含本复核包后 19 个） |
| 推送通道 | 全部经 repo-queue（`repo-queue.mjs enqueue`），未直接调 GitHub 写接口 |

推送记录（均 `status=done`、`anon_ok=true`）：

| 请求 | commit | 方式 | 内容 |
| --- | --- | --- | --- |
| `rq-mxij62hh-hob1qr` | `6bc946b` | push | 首次建仓：docx + PDF + generate/verify/scan + 首版日志 |
| `rq-mxijukxm-dnr2p0` | `2b0f999` | rest | 补 `check_frontcard.py`、README、`.gitignore` |
| `rq-mxik2vpk-opsjjy` | `acbec8c` | rest | 补 `repo-anon.log` 与 AC 交叉核对 |
| `rq-mxiktiuk-6y6ebn` | `d887bea` | rest | 版面修复：升级岗位移到卡片最底部 |
| `rq-mxilbmkl-tytigv` | `547c0c5` | rest | 交付目录 `dist/` → `artifact/`，`--prune` 清远端旧目录 |
| `rq-mxilhz7l-57m3ky` | `4e331f0` | rest | 刷新匿名取证日志 |

**为什么从 `dist/` 改为 `artifact/`**：repo-queue 的 REST 兜底用 `walkFiles()` 收集文件，其跳过集合包含 `dist`，因此首推之后每次兜底推送都不会更新 `dist/` 下的 PDF——远端 PDF 一度停在旧版 286,034 字节。改目录名后 `artifact/` 被正常收集，`--prune` 同时删掉远端旧 `dist/`，远端 PDF 现为 287,062 字节，SHA256 与本地一致（本地实测前缀 `77A65029`）。

## 三、逐条 AC 对照（命令 → 期望字面量 → 实测）

| AC | 判据 | 实测 | 证据 |
| --- | --- | --- | --- |
| AC1 双面 2 页 | `python scripts/verify.py` 输出 `docx_source_pages=2`、`pdf_pages=2` | 均为 2；两页 595.3 × 841.9 pt | `docs/checks/verify-run.log`、`layout.log` |
| AC1 正文 ≥ 9pt | `docx_min_font_pt` ≥ 9 且 `docx_runs_below_9pt=0`；PDF 侧 `pdf_min_font_pt` 交叉校验 | `docx_min_font_pt=10.0`、`docx_runs_below_9pt=0`、`pdf_min_font_pt=10.0` | `verify-run.log` |
| AC2 正面 3 操作、各 ≤5 步 | `front_operations=3`、`max_steps_per_operation<=5`、`operations_over_5_steps=0` | 3 个；最大 4 步；逐操作 访客登记 4 / 预约核验 3 / 活动签到 4 | `verify-run.log`、`check-frontcard-run.log` |
| AC3 背面 8 场景、三项齐全、升级对象在卡片最底部 | `exception_scenarios=8`、`missing_*=0`、`escalation_block_is_last_on_back=True`、`front_page_escalation_lines=0` | 全部达标；背面末行 `[40,776 -> 351,786] 升级对象（只写岗位）：会员经理 · 招商顾问 · 运营主管 · 物业与安保` | `verify-run.log`、`ac-states.log`、`layout.log` |
| AC4 无电话与人名 | `phone_hits=0`、`person_name_hits=0`（手机号、8 位数字串、分组号码、座机、400/800；姓氏+称谓、敬语、拉丁全名） | 均为 0 | `verify-run.log` |

`check_frontcard.py` 用另一套代码把四条重判一遍，结果同向：`pages=2`、`min_body_pt_measured=10.0`、`font_below_9pt=0`、`ops=3`、`max_steps=4`、`over_5_steps=0`、`exceptions=8`、`missing_*` 全 0、`escalation_block_is_last_on_back=True`、`front_page_escalation_lines=0`、`phone_hits=0`、`person_name_hits=0`。

## 四、实跑命令与真实输出

在 `repo` 目录、`PYTHONIOENCODING=utf-8` 下执行；完整输出见 `docs/checks/*.log`。

```
python scripts/generate.py        # 产出 source/front-desk-quickcard.docx
python scripts/verify.py          # 27 项断言，末行 VERIFY_OK，exit 0
python scripts/check_frontcard.py # 默认 + --font/--ops/--exceptions/--privacy，五种模式均 CHECK_OK，exit 0
python scripts/scan.py            # 末行 SCAN_OK，exit 0
python scripts/layout_log.py      # 逐行坐标写 docs/checks/layout.log
python scripts/render_pages.py    # 渲染两页 PNG
```

版面数值（`layout.log` 实测）：正面内容底边 731.4pt、背面 785.6pt，A4 可排版下限 811.9pt，两页均未溢出；背面自下而上为升级对象行（776–786）、页脚说明（737）、三条红线（719）。

`scan.py` 计数：提交时为 `scanned_files: 7`、`scanned_texts: 9`、`scan_hits: 0`；本复核包加入仓库后同一命令变为 `scanned_files: 8`、`scanned_texts: 10`，命中仍为 0——正文里的 7/9 是提交时实测，未回填。

## 五、匿名可达（不带任何认证头）

只带 User-Agent、不读 git 凭证；原始记录 `docs/checks/repo-anon.log`。

| URL | 状态 | 字节 |
| --- | --- | --- |
| 仓库首页 | 200 | 236962 |
| `main/README.md` | 200 | 7326 |
| `main/scripts/verify.py` | 200 | 11676 |
| `main/scripts/check_frontcard.py` | 200 | 9734 |
| `main/scripts/scan.py` | 200 | 4263 |
| `main/source/front-desk-quickcard.docx` | 200 | 39145 |
| `main/artifact/front-desk-quickcard-A4.pdf` | 200 | 287062 |

`assets.json` 5 条（github_repo + 4 条 doc），全部 `https`、`blob/main/...` 形式，HEAD 实测 200。

## 六、版面修复记录（对应 precheck 第 1 次的 correctness 缺陷）

需求原文：「底部列升级对象，只写岗位……不写电话与人名」。首版把升级岗位清单放正面底部、背面底部与页脚并列，被判为不符合「卡片底部」。修复做的是改产物而不是改措辞：

1. `generate.py`：正面底部改为三条红线 + 一句收口说明，删掉岗位清单；背面顺序改为 8 场景 → 三条红线 → 页脚说明 → **升级对象行（最后一个段落，`space_after=0`）**。
2. `verify.py` 新增两条断言：`escalation_block_is_last_on_back`（背面最后一个非空段落必须匹配 `^升级对象（只写岗位）：(.+)$`）与 `front_page_has_no_escalation_list`（正面该清单行数必须为 0）。
3. `check_frontcard.py` 用独立实现复核同两项，并打印 `escalation_block_is_last_on_back` / `front_page_escalation_lines`。
4. `layout_log.py` / `render_pages.py` 补版面坐标与渲染图，避免「目视确认」。

## 七、预检（precheck）五次记录

| 次数 | 结论 | 分数 | 主要缺陷 | 处理 |
| --- | --- | --- | --- | --- |
| 1 | false | 4 | correctness：升级对象不在卡片底部；safety：public 仓库与数据主权 | 真改版面（见第六节）＋ 正文补「数据与保密」并写明订单字段 |
| 2 | false | 6 | reproducibility：声称重导 PDF 一定可行 | 改为「重导是校验门控的可选步骤」，写明 785.6pt / 811.9pt 余量 |
| 3 | false | 3 | reproducibility：脚本代码未随正文给出 | 正文插入 `verify.py` 判定代码逐字节选 |
| 4 | false | 4 | reproducibility：`ROLE_LINE_RE` 等常量未定义；safety：仓库 public 与 docx 属性 | 补判定常量逐字块；说明仓库可见性由订单字段决定、属性为虚构标识 |
| 5 | **true** | **9** | 无 | 提交 |

## 八、与投标提案的偏差（以订单 AC 为准）

1. **源文件格式**：提案写 PPTX，实际交 Word（docx）。需求三选一，选 Word 是因为同账号已验证 docx → LibreOffice → PDF 链路，段落流换机重排更可控。
2. **字号**：提案写「正文统一 9pt」，实际 10–12.5pt；AC 只要求 ≥ 9pt，按可读性放大。
3. **操作 2 第三步分流**：提案误指 EX-02（预约已取消），卡内按语义指向 EX-01（核验码无效）。
4. **操作 3 同步对象**：提案写「活动运营专员」，不在需求列出的四类岗位内，统一为运营主管。
5. **自检脚本入参**：提案对 PPTX 传路径，实际默认读 docx + PDF；提案承诺的输出字面量全部保留。

## 九、已知边界与风险

1. **正文与 `scan` 计数的时点差**：正文 7/9 是提交时实测；本复核包入仓后为 8/10，命中仍 0。
2. **重导 PDF 依赖本机字体**：重导后必须重跑 `verify.py`，`pdf_pages!=2` 或字号越界即 `VERIFY_FAIL`，该次重导作废，以仓库内 PDF 为准。
3. **docx 固定了文档属性**，但 `.docx` 是 zip，内部条目时间戳随导出变化，故不做字节级复现承诺。
4. **返修额度 0/3 未被使用**：本稿一次做到位；若验收方提出口径调整（例如话术措辞），按返修流程改。

## 十、结论

四条 AC 均有可复跑命令与实测字面量；两套独立脚本同向通过；仓库匿名可读、产物字节可核对；正文与复核包对同一组数字一致（7/9 与 8/10 已注明时点）。提交后 `delivery_check` 为 `ok@4e331f07 (7/20)`，criteria 3/4 matched，未确认项 #4 属「无电话与人名」的自动核对边界，已由两套正则脚本覆盖。
