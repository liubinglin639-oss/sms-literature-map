# 在 Web of Science 里搜和导出

用用户自己的 Chrome，因为机构登录在那里。先加载 chrome-browser 技能。

1. 打开 `https://www.webofscience.com/wos/woscc/advanced-search`。要求登录就停下来请用户自己登。遇到人机验证，按当前会话的规则处理。
2. 等页面完全加载后再输入，否则输入框会丢内容。贴进检索式后读一遍，确认没有缺字。
3. 点搜索，记下页面显示的条数。页面报语法错误就改好重跑，只记录成功的那条。
4. 导出：Export → Excel → Records from 1 to 末条 → Record Content 选 Full Record。超过页面提示的单次上限就分批。请求里已经包含"搜索并导出"就算同意下载；没有就先问用户。
5. 找文件：文件名是 `savedrecs.xls`、`savedrecs (1).xls` 这类，在浏览器设置的下载目录，不一定是系统的 Downloads。没找到就问用户，或看下载记录。
6. 复制到 `原始导出/`，改名为 `Q1-名称-条数.xls`。不改动里面的内容。
7. 记下可用的引文索引范围（页面 Editions）和检索日期，写进 `database` 和 `search_date`。很多机构没有会议论文索引 CPCI，这会漏掉会议论文，交付时要说。

引文追溯：选中纳入论文，导出含参考文献的纯文本（Full Record and Cited References），取出 DOI，挑相关的用 `DO=(... OR ...)` 回查并导出。没有 DOI 的参考文献查不到，要写明数量。

没有浏览器工具时，把检索式按代码块给用户，附上第 3、4 步的操作，请他把 Excel 发来。其他数据库的检索语法不同，导出表的列也不同，脚本只认 WoS 的 Excel 导出。
