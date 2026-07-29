"""公文排版规范常量（依据 GB/T 9704-2012《党政机关公文格式》）。

约定：
- 字体名按优先级列出，渲染时第一个系统能找到的生效
- 字号单位统一使用 pt（小四号=12pt、小三号=15pt、三号=16pt、二号=22pt 等）
- 距离单位：版心用 mm，段内缩进/行距用 pt
"""

# ---- 字体优先级（第一个系统可用的生效）----
FONT_FANGSONG = ("仿宋_GB2312", "仿宋", "FangSong", "STFangsong")
FONT_HEITI = ("黑体", "SimHei", "STHeiti", "Microsoft YaHei")
FONT_KAITI = ("楷体_GB2312", "楷体", "KaiTi", "STKaiti")
# 公文大标题：方正小标宋简体（GB/T 9704-2012 强制要求）。
# 系统无此字体时，依次回退到方正小标宋_GBK、思源宋体、华文小标宋、Source Han Serif。
FONT_XIAOBIAOSONG = (
    "方正小标宋简体",
    "方正小标宋_GBK",
    "FZXiaoBiaoSong-B05S",
    "FZXBiaoSong-B05S",
    "华文小标宋",
    "STSong-Bold",
    "Source Han Serif SC Heavy",
)
FONT_LATIN = ("Times New Roman", "Liberation Serif")

# ---- 页面 ----
PAGE_WIDTH_MM = 210          # A4 宽
PAGE_HEIGHT_MM = 297         # A4 高
MARGIN_TOP_MM = 37           # 上白边
MARGIN_BOTTOM_MM = 35        # 下白边
MARGIN_LEFT_MM = 28          # 左白边
MARGIN_RIGHT_MM = 26         # 右白边

# ---- 字号（pt）----
SIZE_XIAOCHU = 36            # 小初（极少用）
SIZE_YI_HAO = 26             # 一号
SIZE_XIAO_YI = 24            # 小一
SIZE_ER_HAO = 22             # 二号（公文大标题）
SIZE_XIAO_ER = 18            # 小二
SIZE_SAN_HAO = 16            # 三号（公文正文）
SIZE_XIAO_SAN = 15           # 小三
SIZE_SI_HAO = 14             # 四号（页码、表格）
SIZE_XIAO_SI = 12            # 小四
SIZE_WU_HAO = 10.5           # 五号（图注等）
SIZE_XIAO_WU = 9             # 小五

# ---- 段落 ----
BODY_LINE_SPACING_PT = 28    # 正文固定行距 28pt
BODY_FIRST_LINE_INDENT_CHARS = 2  # 首行缩进 2 字符
LIST_INDENT_CM_PER_LEVEL = 0.74   # 列表层级缩进 ≈ 2 个 3号字

# ---- 列表编号样式 ----
BULLET_CHAR = "·"            # 无序列表前缀
