# 海大选课列表一键导出

海南大学教务系统（`jxgl.hainanu.edu.cn`）“学生选课”页面的油猴脚本。页面上点一下，就能抓取全部选课标签页的可选课程，自动翻页，并导出成 Excel（`.xlsx`）或 CSV。

> 导出的是**可选教学班列表**，不是个人课表。脚本只调用查询接口，不会提交选课、退课，也不会修改任何选课数据。

## 功能

- 一键依次抓取 5 个标签页：必修选课、选修选课、公选课选课、专业内跨年级选课、跨专业选课
- 自动翻页：按接口返回的 `iTotalRecords` 循环拉取，直到取完全部记录
- 生成 `.xlsx`：每个有数据的标签页一个工作表，另附“全部可选课程”“课程汇总”“说明”
- 生成 CSV：导出完成后可在面板上再点“下载 CSV”
- 课程汇总：按“选课类别 + 课程编号 + 课程名称 + 课程性质 + 课程类别 + 学分 + 总学时”聚合，统计教学班数、教师人数、容量、已选人数、剩余容量、已满教学班数
- 支持“只导出当前标签”
- 无外部依赖：`xlsx` 在浏览器本地生成，不加载任何 CDN

## 安装

1. 浏览器先安装 [Tampermonkey](https://www.tampermonkey.net/)。
2. 点击 **[安装脚本](https://raw.githubusercontent.com/XR-0x63/Lesson_Table_Export/main/hainanu-course-export.user.js)**，Tampermonkey 会打开安装页，点“安装”即可。
   - 如果打开后显示的是源码而不是安装页：在 Tampermonkey 管理面板里新建脚本，把 `hainanu-course-export.user.js` 的全部内容粘贴进去，保存。
3. 打开教务系统并登录，进入“学生选课”页面（地址形如 `.../jsxsd/xsxk/newXsxkzx?...`），刷新一次页面。

## 使用

页面右下角会出现“选课列表一键导出”悬浮面板：

![选课列表一键导出悬浮面板](docs/panel.png)

*界面预览：本地示例页面 + 真实数据运行脚本，面板位于页面右下角*

| 按钮 | 作用 |
| --- | --- |
| 一键导出全部标签（Excel） | 依次抓取 5 个标签页，自动翻页并下载 `选课列表_YYYYMMDD_HHmmss.xlsx` |
| 只导出当前标签 | 只抓取当前所在的标签页 |
| 下载 CSV | 导出成功后可点，下载同名 `.csv`（UTF-8 带 BOM，Excel 直接打开不乱码） |

工作簿包含：

- **全部可选课程**：全部教学班
- **各标签页分表**：有数据的标签页各一张；本轮没有数据/未开放的标签页在“说明”表里标注
- **课程汇总**：按课程聚合的统计表，带合计行
- **说明**：导出时间、数据概况、各标签页条数、数据口径、清洗说明、注意事项

主要字段（29 列）：选课类别、课程编号、课程名称、课程性质、课程类别、学分、总学时、开课单位、分组名、合班名称、上课教师、上课时间、上课地点、上课校区、课程容量（`xxrs`）、排课人数（`pkrs`）、已选人数（`xkrs`）、剩余容量（`syrs`）、是否已满、授课方式、考核方式、时间冲突、性别要求、选课备注、是否网络课程、上课安排明细、课程简介、教学班 ID（`jx0404id`）、教学班模板 ID（`jx02id`）。

## 抓取原理

选课页面外层有 `#selectBottom` iframe，5 个标签通过其中的 `jpbxxk('bxxksfkf' | 'xxxksfkf' | 'ggksfkf' | 'knjxksfkf' | 'kzyxksfkf')` 切换；每个标签的课程表格在内层 `#selectTable` iframe 里。脚本复用当前登录会话，在这个内层 iframe 中请求同款 DataTables 接口：

```text
POST /jsxsd/xsxkkc/xsxkBxxk?1=1&kcxx=&skls=&skfs=&kcxz=
POST /jsxsd/xsxkkc/xsxkGgxxkxk?...&kcxx=%...&sfct=false&sfxx=false...
```

请求体为 DataTables 参数：`sEcho`、`iDisplayStart`、`iDisplayLength`（脚本用 2000）、`iColumns=20`、`sSearch=`、`bRegex=false`、`iSortingCols=0`；响应取 `aaData` 和 `iTotalRecords`。

| 标签页 | `jpbxxk` 参数 | 查询接口 | 预选阶段实测 |
| --- | --- | --- | --- |
| 必修选课 | `bxxksfkf` | `/jsxsd/xsxkkc/xsxkBxxk` | 766 条 |
| 选修选课 | `xxxksfkf` | `/jsxsd/xsxkkc/xsxkXxxk` | 0 条 |
| 公选课选课 | `ggksfkf` | `/jsxsd/xsxkkc/xsxkGgxxkxk` | 184 条 |
| 专业内跨年级选课 | `knjxksfkf` | `/jsxsd/xsxkkc/xsxkKnjxk` | 0 条 |
| 跨专业选课 | `kzyxksfkf` | `/jsxsd/xsxkkc/xsxkFawxk` | 0 条 |

接口里 `kcxx` 用裸 `%` 作通配符；公选接口需要同时传 `sfct=false&sfxx=false` 才会返回全部课程。本轮预选共得到 950 条教学班记录，去重后 158 门课程，其中 66 个教学班已满。

## 数据口径

- 课程容量 = `xxrs`；排课人数 = `pkrs`；已选人数 = `xkrs`；剩余容量 = `syrs`
- “是否已满”按 `syrs <= 0` 判定
- 个别课程 `xxrs` 与 `pkrs` 不相等，以 `xxrs` 为准
- 已选人数、剩余容量、是否已满是抓取时刻的快照，会随选课进行实时变化，最终以教务系统为准
- 上课时间/地点中的 `<br>` 会替换为“；”；HTML 标签会去掉并还原实体；上课安排明细由 `kkapList` 拼接

## 适配说明

- 已匹配地址：`https://jxgl.hainanu.edu.cn/jsxsd/xsxk/*` 和 `http://jxgl.hainanu.edu.cn/jsxsd/xsxk/*`
- 教务系统页面改版后，标签页 iframe 的路径或查询接口可能变化；如面板提示找不到框架或接口返回非 JSON，需要按新页面更新脚本
- 脚本核心（数据清洗、汇总、xlsx/CSV 生成）已用真实原始数据回归验证，生成的 Excel 与上一轮 Python 导出按“选课类别 + 教学班 ID”逐字段比对一致
