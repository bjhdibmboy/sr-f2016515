# 每日持仓技术分析报告

每个交易日美东收盘后（北京时间早上 5:30 左右），GitHub Actions 自动运行 `report.ps1`，
生成报告并发布到 GitHub Pages。手机浏览器打开 Pages 网址即可查看。

- 改持仓：编辑 `holdings.csv`（仓库公开，只填代码，不要填股数和成本）
- 手动刷新：Actions → daily-report → Run workflow
- 周线变盘 + 新闻催化：在「个股」页和「图表 → 周线变盘」里看，规则写在图下方的「怎么看这张图」
- 宏观：「宏观」页的指标（FRED）、加息概率（利率期货）、黄金价位每天自动更新；大行预测、议息和数据发布日期在 `outlook.json` 里人工维护，更新后记得改 `asOf`。日历目前到 2027 年底
- 仅供个人参考，不构成投资建议。

手机查看地址：https://bjhdibmboy.github.io/sr-f2016515/
