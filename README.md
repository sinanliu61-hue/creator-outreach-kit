# Creator Outreach Kit（达人建联工具箱）

一个零依赖的 Python 小工具，帮做达人商务的人把散乱的达人名单
（抖音 / 小红书 KOL、KOC）清洗成能直接用的建联清单：

- **表头中英文都认**：`达人昵称 / name`、`粉丝数 / followers`、`平均播放 / avg_views`……
- **数字格式都认**：`1.7万`、`3.5w`、`12,000`、`4.5%`
- **自动去重**：同一平台同一账号只留信息最全的那条
- **透明评分（0–100）**：粉丝量 40 分 + 平均播放 40 分 + 互动率 20 分，
  对数刻度，小达人播放好也能排前面——适合纯佣测品选人
- **生成建联清单和话术**：Markdown 表格 + 每位达人一条可改的建联话术
- **Excel 导入导出**：直接读 .xlsx 名单，也能导出 .xlsx 清单
  （排名、评分、话术都在表里，表头冻结带筛选），仍然零依赖
- **多表合并、不丢列**：工作簿里按产品线分的多张名单表会合并
  去重，优先级、来源、销量区间、备注等原有列原样保留到导出表

A zero-dependency Python CLI that cleans, de-duplicates and scores
creator (KOL/KOC) lists from CSV and generates an outreach sheet
with first-contact message drafts. Headers may be Chinese or English.

## 快速开始

不需要安装任何依赖，Python 3.10+ 即可：

```bash
git clone https://github.com/sinanliu61-hue/creator-outreach-kit.git
cd creator-outreach-kit

# 用示例名单试一下
python -m creator_outreach_kit examples/sample_creators.csv \
  --brand 示例品牌 --product 示例产品
```

输出一份按评分排序的 Markdown 清单，并为每位达人生成一条建联话术草稿。

## 用自己的名单

名单可以是 CSV，也可以直接是 Excel（.xlsx）。至少要有达人昵称列，
其他列有则填、没有留空即可：

```csv
达人昵称,平台,账号,粉丝数,平均播放,互动率,类目,联系方式
示例达人A,抖音,sample_a,1.7万,8万,4.5%,美食,
```

常用参数：

```bash
# Excel 名单进、Excel 清单出
python -m creator_outreach_kit 我的达人名单.xlsx \
  --brand 品牌名 --product 产品名 \
  --top 30 \
  -o 建联清单.xlsx

# 也可以导出 Markdown
python -m creator_outreach_kit 我的达人名单.csv \
  --brand 品牌名 --product 产品名 \
  -o 建联清单.md
```

## 评分怎么算

| 维度 | 满分 | 算法 |
| --- | ---: | --- |
| 粉丝量 | 40 | `log10(粉丝+1) / 7`，封顶 40 |
| 平均播放 | 40 | `log10(播放+1) / 7`，封顶 40 |
| 互动率 | 20 | 互动率 10% 拿满分，线性 |

评分只是排个先后，方便先联系谁；最终选谁还要看内容调性、
历史带货和报价，这个工具不替你做决定。

## 运行测试

```bash
python -m unittest discover -s tests
```

## 路线图

- [x] Excel 导入导出（.xlsx）
- [ ] 按类目 / 平台筛选和分组
- [ ] 寄样与履约状态跟踪（已寄样 / 已发布 / 已出单）
- [ ] 佣金与 GMV 回填，算每位达人的实际产出

## 贡献

欢迎 issue 和 PR，见 [CONTRIBUTING.md](CONTRIBUTING.md)。

## 许可证

[MIT](LICENSE)
