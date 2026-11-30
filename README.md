# DACHSER 运输订单批量处理

从现有 Excel 逐行填写 DACHSER 的 Road 运输订单。Windows 上使用 Microsoft Edge，由操作者手动登录。正式模式执行 **Check and save**。

## 安装和运行

安装 Python 3 和 Microsoft Edge，在本目录打开 PowerShell。

```powershell
python -m pip install -r requirements.txt
python .\dachser_orders.py "C:\path\to\orders.xlsx" --validate
```

双击 `启动DACHSER批量处理.cmd`，在弹出的窗口里选择要处理的 `.xlsx` 文件。文件可以放在任意文件夹，文件名也可以自定。也可以把文件拖到启动器上，或在命令行直接传入路径。旧版 `.xls` 请先另存为 `.xlsx`。

```powershell
python .\dachser_orders.py "C:\path\to\orders.xlsx"
```

运单号和处理状态会写回所选工作簿。运行前关闭正在编辑该文件的 Excel 或 WPS 窗口。进入 Edge 后手动登录，打开 **New transport order**，再确认提示。使用 `--sheet` 可指定工作表，默认使用活动工作表。

## 工作簿

原始字段按表头匹配，大小写不敏感。每行一票，每票一条货物明细。

| 区域 | Excel 表头 |
| --- | --- |
| 收货地址 | name、country、street + NO.、Postcode、city |
| 货物与金额 | quantity、packaging、length、width、height、weight、Nature of goods、goods value |
| 取货与交付 | collection date、product、delivery option、Contact name、Phone number |
| 条款与参考号 | incoterms、order references |

邮编、电话号码和参考号建议在源系统或 Excel 中保留为文本，以便保留前导零。货值使用 EUR，`order references` 每票唯一。正式运行会在最后一列添加「处理状态」。

## 核对和续跑

- 网页确认保存后，Excel 写入「已成功」。重启会跳过这些行。
- 保存结果需要人工核对时，按参考号在 DACHSER 核实。确认保存输入 `YES`。点取消跳过本票，保留待核对状态。
- 重启遇到待核对订单时，确认网站没有保存且需要重试才输入 `RETRY`。本地进度库需与脚本放在一起，以便恢复尚未写入 Excel 的保存记录。
- 如需预览，使用 `--row 2 --step-review`。预览只填表供核对。

源码包不包含业务工作簿、网页采集结果、登录信息或运行进度数据库。
