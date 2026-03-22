CONFIG = {
    "file": {
        "源文件": r"C:\Users\86249\Desktop\BOM.xlsx",
        "坐标文件": r"C:\Users\86249\Desktop\ZB.xlsx",
        "output_suffix": "_done.xlsx"
    },
    "sheet": {
        "源表": "BOM",
        "坐标表": "ZB"
    },
    "range": {
        "start_row": 6,
        "end_row": 100,
        "header_row": 5,
        "start_col": "G", 
        "end_col": "F"
    },

    "column_map": {
        '位号': 'J',
        '规格': 'F',
        '数量': 'K',
        '封装':'G',
        '厂家': 'H',
    },

    "write_map": {
        '规格处理结果': 0,
        '规格': "U",
        '位号': "V",
    }
}