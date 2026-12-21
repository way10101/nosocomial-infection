# -*- coding: utf-8 -*-
"""
院內感染統計報表 - 業務規則與對照設定檔 (config.py)
所有容易變動的菌種合併、抗藥性分類、各部位菌種清單與病房分類規則皆集中於此，
方便日後維護與透過 Git 追蹤規則變更歷史。
"""

# ---------------------------------------------------------------------------
# 1. 基本路徑與欄位定義
# ---------------------------------------------------------------------------
DEFAULT_RAW_DIR = "raw_data"
DEFAULT_OUTPUT_FILE = "output/統計彙總.xlsx"

# 13 個標準感染部位欄位（順序須與原始報表及彙總表一致）
INFECTION_SITES = [
    "BSI", "UTI", "CVS", "LRI", "SSI", "GII",
    "SKN", "BON", "CNS", "REP", "ENT", "SYS", "USI",
]

# 單一菌種23頁_合併總數 顯示之主要部位（其餘 8 個部位合併為 Others）
SINGLE_SPECIES_MAIN_SITES = ["BSI", "UTI", "SSI", "CVS", "SKN"]

# ---------------------------------------------------------------------------
# 2. 細菌大類定義（依原始報表「小計 ...」分區自動對應）
# ---------------------------------------------------------------------------
SUBTOTAL_TO_CATEGORY = {
    "小計 革蘭氏陽性": "革蘭氏陽性菌",
    "小計 革蘭氏陰性": "革蘭氏陰性菌",
    "小計 ANAEROBIC": "厭氧菌",
    "小計 FUNGUS": "真菌",
}

CATEGORY_DISPLAY_ORDER = [
    "革蘭氏陽性菌",
    "革蘭氏陰性菌",
    "厭氧菌",
    "真菌",
]

# ---------------------------------------------------------------------------
# 3. 抗藥性分類關鍵字規則（依優先順序判斷）
# ---------------------------------------------------------------------------
CR_PATTERNS = ["-CR strain", "- CR strain", "--CR strain"]
MDR_PATTERNS = ["-MDR strain"]
VR_PATTERNS = ["(VRE)"]
MRSA_PATTERNS = ["(MRSA)"]

# 去除抗藥性與分型標記，還原基礎學名時需移除的片段
NAME_CLEAN_REGEXES = [
    r"\s*\(Enterobacter aerogenes-CR strain\)",
    r"\s*mCIM\([+-]\)",
    r"\s*--CR strain",
    r"\s*-\s*CR strain",
    r"\s*-MDR strain",
    r"\s*\(VRE\)",
    r"\s*\(MRSA\)",
]

# ---------------------------------------------------------------------------
# 4. 菌種合併規則 (A. baumannii 複合群 & 其他 Acinetobacter spp.)
# ---------------------------------------------------------------------------
# A. baumannii = AB + AN + AP + ABC + AS
A_BAUMANNII_SPECIES = {
    "Acinetobacter baumannii",
    "Acinetobacter nosocomialis",
    "Acinetobacter pittii",
    "Acinetobacter calcoaceticus",
    "Acinetobacter seifertii",
}

A_BAUMANNII_MERGED_NAME = "A. baumannii (AB+AN+AP+ABC+AS)"
ACINETOBACTER_SPP_MERGED_NAME = "Acinetobacter spp. (其他A.屬)"

# ---------------------------------------------------------------------------
# 5. 「菌種合併明細」與「單一菌種23頁_合併總數」群組對應規則
# ---------------------------------------------------------------------------
# 精確學名 -> 報表對應群組
EXACT_SPECIES_TO_GROUP = {
    "Staphylococcus aureus": "S. aureus",
    "Enterococcus faecalis": "E. faecalis",
    "Enterococcus faecium": "E. faecium",
    "Escherichia coli": "E. coli",
    "Klebsiella pneumoniae": "K. pneumoniae",
    "Pseudomonas aeruginosa": "P. aeruginosa",
    A_BAUMANNII_MERGED_NAME: A_BAUMANNII_MERGED_NAME,
    ACINETOBACTER_SPP_MERGED_NAME: ACINETOBACTER_SPP_MERGED_NAME,
    "Enterobacter cloacae complex": "E. cloacae",
    "Enterobacter cloacae": "E. cloacae",
    "Serratia marcescens": "S. marcescens",
    "Candida albicans": "C. albicans",
    "Yeast-like": "Yeast-like",
    "Candida tropicalis": "C. tropicalis",
    "Candida glabrata (Torulopsis glabrata)": "C. glabrata",
    "Candida glabrata": "C. glabrata",
    "Candida parapsilosis": "C. parapsilosis",
    "Candida parapsilosis complex": "C. parapsilosis",
}

# 屬於 other Candida 群組的非 Candida 開頭同義學名
OTHER_CANDIDA_EXTRA_NAMES = {
    "Kodamaea ohmeri(Pichia ohmeri)",
    "Kodamaea ohmeri",
    "Clavispora lusitaniae",
    "Cyberlindnera fabianii",
    "Meyerozyma guilliermondii",
    "Pichia kudriavzevii",
    "Pichia norvegensis",
    "Yarrowia lipolytica",
}

# 單一菌種23頁_合併總數 工作表固定列順序（完全對齊使用者歷年總表順序）
# match_type: "group" | "species" | "contains" | "all"
SINGLE_SPECIES_SUMMARY_ROWS = [
    {"label": "E. coli", "match_type": "group", "targets": ["E. coli"]},
    {"label": "S. aureus", "match_type": "group", "targets": ["S. aureus"]},
    {"label": "P. aeruginosa", "match_type": "group", "targets": ["P. aeruginosa"]},
    {"label": "K. pneumoniae", "match_type": "group", "targets": ["K. pneumoniae"]},
    {"label": "E. faecalis", "match_type": "group", "targets": ["E. faecalis"]},
    {
        "label": "A. baumannii + Acinetobacter spp.",
        "match_type": "group",
        "targets": [A_BAUMANNII_MERGED_NAME, ACINETOBACTER_SPP_MERGED_NAME],
    },
    {"label": "Coag. (-) staphylococcus", "match_type": "group", "targets": ["CONS"]},
    {"label": "C. albicans +Yeast-like", "match_type": "group", "targets": ["C. albicans", "Yeast-like"]},
    {"label": "E. cloacae", "match_type": "group", "targets": ["E. cloacae"]},
    {"label": "S. marcescens", "match_type": "group", "targets": ["S. marcescens"]},
    {"label": "E. faecium", "match_type": "group", "targets": ["E. faecium"]},
    {"label": "C. tropicalis", "match_type": "group", "targets": ["C. tropicalis"]},
    {"label": "C. glabrata", "match_type": "group", "targets": ["C. glabrata"]},
    {"label": "S. maltophilia", "match_type": "species", "targets": ["Stenotrophomonas maltophilia (Xanthomonas maltophilia)", "Stenotrophomonas maltophilia"]},
    {"label": "P. mirabilis", "match_type": "species", "targets": ["Proteus mirabilis"]},
    {
        "label": "Viridans streptococcus",
        "match_type": "contains",
        "targets": [
            "Viridans", "Streptococcus anginosus", "Streptococcus constellatus",
            "Streptococcus mitis", "Streptococcus oralis", "Streptococcus vestibularis",
            "Streptococcus salivarius", "Streptococcus sanguinis", "Streptococcus mutans",
            "Streptococcus gordonii", "Streptococcus intermedius",
        ],
    },
    {"label": "S. epidermidis", "match_type": "species", "targets": ["Staphylococcus epidermidis"]},
    {"label": "Prevotella spp.", "match_type": "contains", "targets": ["Prevotella"]},
    {"label": "B. fragilis", "match_type": "species", "targets": ["Bacteroides fragilis"]},
    {"label": "B. thetaiotaomicron", "match_type": "species", "targets": ["Bacteroides thetaiotaomicron"]},
    {"label": "Peptostreptococcus spp.", "match_type": "contains", "targets": ["Peptostreptococcus", "Peptoniphilus indolicus"]},
    {"label": "C. albicans", "match_type": "group", "targets": ["C. albicans"]},
    {"label": "Yeast-like", "match_type": "group", "targets": ["Yeast-like"]},
    {"label": "A. baumannii", "match_type": "group", "targets": [A_BAUMANNII_MERGED_NAME]},
    {"label": "Acinetobacter spp.", "match_type": "group", "targets": [ACINETOBACTER_SPP_MERGED_NAME]},
    {"label": "總菌株數", "match_type": "all", "targets": []},
]

# ---------------------------------------------------------------------------
# 6. 四大感染部位獨立菌種清單（完全對齊 v8 範本順序與合併列）
#    match_type:
#      - "species": 依「合併菌種」精確比對（可給 list）
#      - "contains": 依「合併菌種」關鍵字包含比對（可給 list）
#      - "zero": 歷年總表保留欄位（固定為 0，除非未來啟用）
# ---------------------------------------------------------------------------
BSI_SPECIES_LIST = [
    {"label": "A. baumannii", "match_type": "species", "targets": [A_BAUMANNII_MERGED_NAME]},
    {"label": "C. albicans", "match_type": "species", "targets": ["Candida albicans"]},
    {"label": "Coag. (-) staphylococci", "match_type": "zero", "targets": []},
    {"label": "E. cloacae", "match_type": "species", "targets": ["Enterobacter cloacae complex", "Enterobacter cloacae"]},
    {"label": "E. coli", "match_type": "species", "targets": ["Escherichia coli"]},
    {"label": "E. faecalis", "match_type": "species", "targets": ["Enterococcus faecalis"]},
    {"label": "E. faecium", "match_type": "species", "targets": ["Enterococcus faecium"]},
    {"label": "K. pneumoniae", "match_type": "species", "targets": ["Klebsiella pneumoniae"]},
    {"label": "P. aeruginosa", "match_type": "species", "targets": ["Pseudomonas aeruginosa"]},
    {"label": "S. aureus", "match_type": "species", "targets": ["Staphylococcus aureus"]},
    {"label": "S. marcescens", "match_type": "species", "targets": ["Serratia marcescens"]},
    {"label": "S. maltophilia", "match_type": "species", "targets": ["Stenotrophomonas maltophilia (Xanthomonas maltophilia)", "Stenotrophomonas maltophilia"]},
    {"label": "S. epidermidis", "match_type": "species", "targets": ["Staphylococcus epidermidis"]},
]

UTI_SPECIES_LIST = [
    {"label": "A. baumannii", "match_type": "species", "targets": [A_BAUMANNII_MERGED_NAME]},
    {"label": "Acinetobacter sp.", "match_type": "species", "targets": [ACINETOBACTER_SPP_MERGED_NAME]},
    {"label": "Acinetobacter sp. +A. baumannii", "match_type": "species", "targets": [A_BAUMANNII_MERGED_NAME, ACINETOBACTER_SPP_MERGED_NAME]},
    {"label": "C. albicans", "match_type": "species", "targets": ["Candida albicans"]},
    {"label": "C. albicans +Yeast-like", "match_type": "species", "targets": ["Candida albicans", "Yeast-like"]},
    {"label": "Yeast-like", "match_type": "species", "targets": ["Yeast-like"]},
    {"label": "C. freundii", "match_type": "species", "targets": ["Citrobacter freundii complex", "Citrobacter freundii"]},
    {"label": "C. glabrata", "match_type": "species", "targets": ["Candida glabrata (Torulopsis glabrata)", "Candida glabrata"]},
    {"label": "C. tropicalis", "match_type": "species", "targets": ["Candida tropicalis"]},
    {"label": "E. cloacae", "match_type": "species", "targets": ["Enterobacter cloacae complex", "Enterobacter cloacae"]},
    {"label": "E. coli", "match_type": "species", "targets": ["Escherichia coli"]},
    {"label": "E. faecalis", "match_type": "species", "targets": ["Enterococcus faecalis"]},
    {"label": "E. faecium", "match_type": "species", "targets": ["Enterococcus faecium"]},
    {"label": "K. pneumoniae", "match_type": "species", "targets": ["Klebsiella pneumoniae"]},
    {"label": "M. morganii", "match_type": "species", "targets": ["Morganella morganii"]},
    {"label": "P. aeruginosa", "match_type": "species", "targets": ["Pseudomonas aeruginosa"]},
    {"label": "P. mirabilis", "match_type": "species", "targets": ["Proteus mirabilis"]},
    {"label": "S. aureus", "match_type": "species", "targets": ["Staphylococcus aureus"]},
    {"label": "S. marcescens", "match_type": "species", "targets": ["Serratia marcescens"]},
]

SSI_SPECIES_LIST = [
    {"label": "A. baumannii", "match_type": "species", "targets": [A_BAUMANNII_MERGED_NAME]},
    {"label": "B. fragilis", "match_type": "species", "targets": ["Bacteroides fragilis"]},
    {"label": "C. albicans", "match_type": "species", "targets": ["Candida albicans"]},
    {"label": "C. albicans +Yeast-like", "match_type": "species", "targets": ["Candida albicans", "Yeast-like"]},
    {"label": "Yeast-like", "match_type": "species", "targets": ["Yeast-like"]},
    {"label": "C. freundii", "match_type": "species", "targets": ["Citrobacter freundii complex", "Citrobacter freundii"]},
    {"label": "Coag. (-) staphylococci", "match_type": "zero", "targets": []},
    {"label": "E. cloacae", "match_type": "species", "targets": ["Enterobacter cloacae complex", "Enterobacter cloacae"]},
    {"label": "E. coli", "match_type": "species", "targets": ["Escherichia coli"]},
    {"label": "E. faecalis", "match_type": "species", "targets": ["Enterococcus faecalis"]},
    {"label": "K. pneumoniae", "match_type": "species", "targets": ["Klebsiella pneumoniae"]},
    {"label": "P. aeruginosa", "match_type": "species", "targets": ["Pseudomonas aeruginosa"]},
    {"label": "Peptostreptococcus sp.", "match_type": "contains", "targets": ["Peptostreptococcus", "Peptoniphilus indolicus"]},
    {"label": "Prevotella sp.", "match_type": "contains", "targets": ["Prevotella"]},
    {"label": "S. aureus", "match_type": "species", "targets": ["Staphylococcus aureus"]},
    {"label": "S. marcescens", "match_type": "species", "targets": ["Serratia marcescens"]},
    {"label": "Viridans streptococci", "match_type": "zero", "targets": []},
    {"label": "strept. anginosus", "match_type": "species", "targets": ["Streptococcus anginosus"]},
    {"label": "S. epidermidis", "match_type": "species", "targets": ["Staphylococcus epidermidis"]},
]

LRI_SPECIES_LIST = [
    {"label": "A. baumannii", "match_type": "species", "targets": [A_BAUMANNII_MERGED_NAME]},
    {"label": "E. cloacae", "match_type": "species", "targets": ["Enterobacter cloacae complex", "Enterobacter cloacae"]},
    {"label": "E. coli", "match_type": "species", "targets": ["Escherichia coli"]},
    {"label": "H. influenzae", "match_type": "species", "targets": ["Haemophilus influenzae"]},
    {"label": "K. pneumoniae", "match_type": "species", "targets": ["Klebsiella pneumoniae"]},
    {"label": "P. aeruginosa", "match_type": "species", "targets": ["Pseudomonas aeruginosa"]},
    {"label": "S. aureus", "match_type": "species", "targets": ["Staphylococcus aureus"]},
    {"label": "S. maltophilia", "match_type": "species", "targets": ["Stenotrophomonas maltophilia (Xanthomonas maltophilia)", "Stenotrophomonas maltophilia"]},
    {"label": "S. marcescens", "match_type": "species", "targets": ["Serratia marcescens"]},
]

SITE_SPECIES_LISTS = {
    "BSI": BSI_SPECIES_LIST,
    "UTI": UTI_SPECIES_LIST,
    "SSI": SSI_SPECIES_LIST,
    "LRI": LRI_SPECIES_LIST,
}

# ---------------------------------------------------------------------------
# 7. 病房 ICU 分類規則
# ---------------------------------------------------------------------------
ICU_WARD_KEYWORDS = ["ICU", "RCC"]
