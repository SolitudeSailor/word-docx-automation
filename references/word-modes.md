# 实时编辑
PowerShell 7，$skill 为技能根目录，输出路径须不存在。默认保留同一个 Word 窗口，--close 在完成后退出。八节实验报告可使用 --lab 代替 --plan，模板不匹配时停止。光标丢帧或不可用不重试排版。
~~~powershell
& "$skill/scripts/_word_env/Scripts/python.exe" "$skill/scripts/word_modes.py" $source $output --plan $plan --pdf
~~~
计划以全文唯一的普通段落精确文本（不含末尾回车）为键。示例：
~~~json
{"城市巡检":{"role":"heading1","NameFarEast":"黑体","NameAscii":"Times New Roman","Size":16,"Bold":-1,"SpaceBefore":22,"SpaceAfter":10,"KeepWithNext":-1},"$objects":{"table1":{"repeat":true},"figure1":{"center":true}}}
~~~
role 用 heading1、heading2、heading3、body、figure_caption、table_caption 等，仅作标识，标题层级在暂存稿建立。另支持 Word COM 的 Color、Alignment、LineSpacingRule、LineSpacing、FirstLineIndent、CharacterUnitFirstLineIndent。只传需要统一的属性，混排段落勿整体覆盖字体等局部格式。表及内嵌图片按各自正文集合从 1 编号，只给数据表设置重复表头。公式只核对。先确认图片独占段落。重复文本、含域链接、列表、控件等不进计划。未匹配或保护冲突要检查，不得强制覆盖。
程序核对主文档非域文字和部分对象数量，公式减号按等价处理，不替代原有逐页检查。没有定位框时说明限制。
安装与可选光标模块见仓库 README.md 和 THIRD_PARTY.md。
