#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""把 2021 年地质灾害基本情况调查表整理成标准字段表。

标准字段以《数据标准格式.xls》的 hp 表头为准，取值约束以
《地质灾害隐患综合遥感识别监测数据库建设技术要求》里
“突发滑坡灾害（面）属性结构表”为准。源表没有的字段留空。
"""

from __future__ import annotations

import re
import sys
from collections import Counter, OrderedDict
from datetime import date, datetime, time as time_of_day
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path

import xlrd
import xlwt
from pyproj import Transformer

ROOT = Path(__file__).resolve().parent
DEFAULT_SOURCE = ROOT / "source" / "2021年1-12月地质灾害基本情况调查表.xls"
DEFAULT_TEMPLATE = ROOT / "source" / "数据标准格式.xls"
DEFAULT_OUT = ROOT / "output"

# 与数据标准格式.xls 第一行一致。QTFZSJYTZM 是 shp 字段名 10 字符限制下的写法。
TEMPLATE_HEADERS = [
    "FID", "TYBH", "ZHLX", "ZHMC", "YWBH", "XSBH", "XCBH", "WZS", "WZDS", "WZX",
    "WZXZ", "WZC", "WZZ", "JD", "WD", "X", "Y", "SARSJY", "JCKSSJ", "JCJSSJ",
    "GCMS", "YWXB", "XBMJ", "ZYXBBW", "ZXBL", "XBJSSJ", "ZDSL", "ZDSLSJ", "TZMS",
    "OSSJY", "OSSJSX", "OSTZMS", "QTFZSJY", "QTFZSJYTZM", "FXCBPS", "FSSJN",
    "FSSJY", "FSSJR", "FSSJS", "FSSJF", "HTLX", "XPJGLX", "ZYHDFX", "QZHMLX",
    "HGWDZT", "HDZT", "KZFS", "HPSD", "YFYS", "HPPMXT", "HPPOUMXT", "QYGC",
    "HYGC", "HTPJHD", "HPMJ",     "HTTJ", "GMDJ", "ZQDJ", "SWRS", "ZJSS", "STGH",
    "DXPP",
]
# 治理表在标准字段 ZQDJ 后增加一列，只在与伤亡、损失不一致时填写应属等级。
OUTPUT_HEADERS = list(TEMPLATE_HEADERS)
OUTPUT_HEADERS.insert(OUTPUT_HEADERS.index("ZQDJ") + 1, "ZQDJXZ")

HEADER_ALIAS = {
    "FID": "序号",
    "TYBH": "统一编号",
    "ZHLX": "灾害类型",
    "ZHMC": "灾害名称",
    "YWBH": "野外编号",
    "XSBH": "县市编号",
    "XCBH": "详查编号",
    "WZS": "省",
    "WZDS": "市",
    "WZX": "县",
    "WZXZ": "乡",
    "WZC": "村",
    "WZZ": "组",
    "JD": "经度",
    "WD": "纬度",
    "X": "X坐标",
    "Y": "Y坐标",
    "SARSJY": "InSAR形变特征信息-雷达数据源",
    "JCKSSJ": "InSAR形变特征信息-监测开始时间",
    "JCJSSJ": "InSAR形变特征信息-监测结束时间",
    "GCMS": "InSAR形变特征信息-观测模式",
    "YWXB": "InSAR形变特征信息-有无形变",
    "XBMJ": "InSAR形变特征信息-形变区面积",
    "ZYXBBW": "InSAR形变特征信息-主要形变部位",
    "ZXBL": "InSAR形变特征信息-总形变量",
    "XBJSSJ": "InSAR形变特征信息-形变加速起始时间",
    "ZDSL": "InSAR形变特征信息-最大速率",
    "ZDSLSJ": "InSAR形变特征信息-最大速率对应时间",
    "TZMS": "InSAR形变特征信息-特征描述",
    "OSSJY": "光学特征-光学数据源",
    "OSSJSX": "光学特征-数据时相",
    "OSTZMS": "光学特征-特征描述",
    "QTFZSJY": "其他辅助数据源",
    "QTFZSJYTZM": "其他辅助数据源特征描述",
    "FXCBPS": "风险初步判识",
    "FSSJN": "发生年",
    "FSSJY": "发生月",
    "FSSJR": "发生日",
    "FSSJS": "发生时",
    "FSSJF": "发生分",
    "HTLX": "滑体类型",
    "XPJGLX": "斜坡结构类型",
    "ZYHDFX": "主滑方向",
    "QZHMLX": "（潜在）滑面类型",
    "HGWDZT": "宏观稳定性",
    "HDZT": "活动状态",
    "KZFS": "扩展方式",
    "HPSD": "滑坡时代",
    "YFYS": "诱发因素",
    "HPPMXT": "滑坡平面形态",
    "HPPOUMXT": "滑坡剖面形态",
    "QYGC": "前缘高程",
    "HYGC": "后缘高程",
    "HTPJHD": "滑体平均厚度",
    "HPMJ": "滑坡面积",
    "HTTJ": "滑坡体积",
    "GMDJ": "规模等级",
    "ZQDJ": "灾情等级",
    "ZQDJXZ": "治理后等级修正",
    "SWRS": "死亡人数",
    "ZJSS": "直接损失",
    "STGH": "实体勾绘",
    "DXPP": "风险定性评判",
}

# 源表整列都不存在、无法回填的字段。X/Y 由经纬度重算，不在此列。
TABLE_MISSING_FIELDS = [
    "ZHMC", "YWBH", "XSBH", "XCBH",
    "SARSJY", "JCKSSJ", "JCJSSJ", "GCMS", "YWXB", "XBMJ", "ZYXBBW", "ZXBL",
    "XBJSSJ", "ZDSL", "ZDSLSJ", "TZMS", "OSSJY", "OSSJSX", "OSTZMS",
    "QTFZSJY", "QTFZSJYTZM", "FXCBPS",
    "HTLX", "XPJGLX", "ZYHDFX", "QZHMLX", "HGWDZT", "HDZT", "KZFS", "HPSD",
    "HPPMXT", "HPPOUMXT", "QYGC", "HYGC", "HTPJHD", "HPMJ",
    "STGH", "DXPP",
]

DISASTER_TYPES = {
    "滑坡(m3)": ("滑坡", "m3"),
    "崩塌(m3)": ("崩塌", "m3"),
    "泥石流(m3)": ("泥石流", "m3"),
    "地面塌陷(m2)": ("地面塌陷", "m2"),
    "地面沉降(km2)": ("地面沉降", "km2"),
    "地裂缝(km)": ("地裂缝", "km"),
}

ZQDJ_LEVELS = ["小型", "中型", "大型", "特大型"]
GMDJ_LEVELS = {"小型", "中型", "大型", "特大型", "巨型"}
YFYS_VOCAB = ["降雨", "地震", "河流侵蚀", "冻融", "切坡", "加载", "水事活动", "地下采掘", "其他"]

# 湖南省外包范围，略放宽，用于判断经纬度是否对调、是否出省。
HUNAN_LON = (108.6, 114.4)
HUNAN_LAT = (24.4, 30.3)
# 度分秒与十进制互差超过约 100 米再单列问题。
COORD_TOLERANCE_DEG = 0.001

# 诱发因素词表。按原文出现位置排序，同一类只记一次。
YFYS_PATTERNS = [
    ("降雨", re.compile(r"降雨|暴雨|雨水|大雨|降水|雨季|下雨|隆雨")),
    ("切坡", re.compile(r"切坡|切破|临坡|开挖坡|开挖边坡|削坡|坡脚|高切坡|人工切坡|人工开挖|修路|修道|修公路")),
    ("地下采掘", re.compile(r"采空|采矿|矿业|地下采掘|爆破")),
    ("水事活动", re.compile(r"地下水|抽排|抽取|抽水|打水井|打井|抽井|钻井|水位|渗水|水渠|渠道")),
    ("加载", re.compile(r"加载|堆载")),
    ("河流侵蚀", re.compile(r"河流侵蚀|河水")),
    ("地震", re.compile(r"地震")),
    ("冻融", re.compile(r"冻融")),
]

TOWN_RE = re.compile(r"^(?P<town>.+?(?:街道办事处|办事处|街道|管理委员会|管委会|管理区|片区|林场|镇|乡))")
VILLAGE_SUFFIX_RE = re.compile(r"居民委员会|村民委员会|居委会|村委会|社区|村(?!民|道|级)")
# 组本身也在汉字区里，组名用字不能把下一个组一起吞掉。
_HAN_NOT_GROUP = r"[\u4e00-\u7ec3\u7ec5-\u9fff]"
GROUP_TOKEN = (
    rf"(?:{_HAN_NOT_GROUP}{{0,8}}?\d+(?:\.\d+)?组"
    rf"|[〇零一二三四五六七八九十百]{{1,4}}组"
    rf"|{_HAN_NOT_GROUP}{{1,8}}组)"
)
GROUP_ONE_RE = re.compile(GROUP_TOKEN)
ID_INVALID = {"无", "否", "无。", "/", "-", "—", "——", "暂无", "空", "0", "0.0"}

_TRANSFORMERS = {}


def round_half_up(value, places):
    quant = Decimal("1").scaleb(-places)
    return float(Decimal(format(value, ".12f")).quantize(quant, rounding=ROUND_HALF_UP))


def parse_number(value):
    if value is None or value == "":
        return None
    if isinstance(value, (int, float)):
        return float(value)
    text = str(value).strip().replace(",", "").replace("，", "")
    if re.fullmatch(r"-?\d+(?:\.\d+)?", text):
        return float(text)
    return None


def parse_dms(text):
    """度分秒或已经是十进制的经纬度文本。解析失败返回 None。"""
    if text is None or str(text).strip() == "":
        return None
    compact = re.sub(r"[\x00-\x1f\x7f]", "", str(text).strip())
    compact = re.sub(r"\s+", "", compact)
    compact = (
        compact.replace("。", "°")
        .replace("º", "°")
        .replace("˚", "°")
        .replace("度", "°")
        .replace("〫", "°")
        .replace("\ue78e", "°")
    )
    for char in "′’＇´ˊʹˈ＇｀ˋ`":
        compact = compact.replace(char, "'")
    for char in "″“”＂〃〞〟ʺ":
        compact = compact.replace(char, '"')
    compact = compact.replace("分", "'").replace("秒", '"').replace("''", '"')
    # 29°28°07.2″：第二个度符号实际是分。
    compact = re.sub(r"°(\d+(?:\.\d*)?)°", r"°\1'", compact, count=1)
    # 113°92.64.47″：分符号写成了点。
    dotted_minute = re.fullmatch(r"(\d+)°(\d+)\.(\d+)\.(\d+)\"?", compact)
    if dotted_minute:
        degrees, minutes, second_int, second_frac = dotted_minute.groups()
        compact = "%s°%s'%s.%s\"" % (degrees, minutes, second_int, second_frac)
    # 28″57′39″：度符号写成了秒符号。29′00′39″：缺度符号。
    misplaced_degree = re.fullmatch(r"(\d+)\"(\d+)'(\d+)\"?", compact)
    if misplaced_degree and "°" not in compact:
        degrees, minutes, seconds = misplaced_degree.groups()
        return int(degrees) + int(minutes) / 60.0 + float(seconds) / 3600.0
    missing_degree = re.fullmatch(r"(\d+)'(\d+)'(\d+)\"?", compact)
    if missing_degree and "°" not in compact:
        degrees, minutes, seconds = missing_degree.groups()
        return int(degrees) + int(minutes) / 60.0 + float(seconds) / 3600.0
    # 113.02′54″：小数点代替了度符号。
    dotted_degree = re.fullmatch(r"(\d{2,3})\.(\d{1,2})'(\d{1,2}(?:\.\d*)?)\"?", compact)
    if dotted_degree:
        degrees, minutes, seconds = dotted_degree.groups()
        return int(degrees) + int(minutes) / 60.0 + float(seconds) / 3600.0
    if re.fullmatch(r"-?\d+(?:\.\d+)?", compact):
        return float(compact)
    # 26°33″06′：分秒符号写反。
    swapped_marks = re.fullmatch(
        r"(-?\d+(?:\.\d+)?)°(\d+(?:\.\d+)?)\"(\d+(?:\.\d+)?)'",
        compact,
    )
    if swapped_marks:
        compact = "%s°%s'%s\"" % swapped_marks.groups()
    # 112°26′38′ 分秒都用了分号；109°47″03.8″ 分秒都用了秒号。
    if compact.count("'") >= 2 and '"' not in compact:
        compact = compact[::-1].replace("'", '"', 1)[::-1]
    if compact.count('"') >= 2 and "'" not in compact:
        compact = compact.replace('"', "'", 1)
    matched = re.fullmatch(
        r"(?P<d>-?\d+(?:\.\d+)?)°"
        r"(?:(?P<m>\d+(?:\.\d*)?)')?"
        r"(?:(?P<s>\d+(?:\.\d*)?)\"?)?",
        compact,
    )
    if not matched:
        return None
    degrees = float(matched.group("d"))
    minutes = float(matched.group("m") or 0)
    seconds = float(matched.group("s") or 0)
    sign = -1 if degrees < 0 else 1
    return sign * (abs(degrees) + minutes / 60.0 + seconds / 3600.0)


def unpack_ddmmss(value):
    """1104651.85 表示 110°46′51.85″。只接受分、秒都小于 60 的紧凑数字。"""
    if value is None:
        return None
    sign = -1 if value < 0 else 1
    value = abs(value)
    if value < 10000:
        return None
    degrees = int(value // 10000)
    minutes = int((value % 10000) // 100)
    seconds = value % 100
    if degrees > 180 or minutes >= 60 or seconds >= 60:
        return None
    return sign * (degrees + minutes / 60.0 + seconds / 3600.0)


def dms_component_overflow(text):
    if text is None or isinstance(text, (int, float)):
        return False
    if not re.search(r"[°º˚度′'\"″]", str(text)):
        return False
    numbers = [float(item) for item in re.findall(r"\d+(?:\.\d+)?", str(text))]
    if len(numbers) >= 2 and numbers[1] >= 60:
        return True
    if len(numbers) >= 3 and numbers[2] >= 60:
        return True
    return False


def read_coord(raw):
    """返回 (十进制度或 None, 标记)。标记为 ok、packed、overflow、fail。"""
    number = parse_number(raw)
    if number is not None and abs(number) >= 10000:
        unpacked = unpack_ddmmss(number)
        if unpacked is not None:
            return unpacked, "packed"
        return None, "fail"
    value = parse_dms(raw)
    if value is None:
        return None, "fail"
    if dms_component_overflow(raw):
        return value, "overflow"
    return value, "ok"


def in_range(value, bounds):
    return value is not None and bounds[0] <= value <= bounds[1]


def looks_swapped(lon, lat):
    return in_range(lon, HUNAN_LAT) and in_range(lat, HUNAN_LON)


def choose_coordinates(lon_text, lat_text, x_value, y_value):
    """返回 (jd, wd, issues)。

    issues 为 (问题类型, 字段, 源值, 采用值, 说明) 列表。
    技术要求写明经纬度以度为单位、保留 6 位小数，因此不改成数学弧度。
    """
    issues = []
    lon_dms, lon_kind = read_coord(lon_text)
    lat_dms, lat_kind = read_coord(lat_text)
    x_num = parse_number(x_value)
    y_num = parse_number(y_value)
    source = "经度坐标=%s；纬度坐标=%s；X=%s；Y=%s" % (lon_text, lat_text, x_value, y_value)
    if str(lon_text).strip() and str(lon_text).strip() == str(lat_text).strip():
        issues.append((
            "纬度与经度相同",
            "经度坐标/纬度坐标",
            source,
            "",
            "纬度照抄了经度，没有另一套坐标可回退，经纬度留空",
        ))

    lon_text_present = str(lon_text).strip() not in ("", "None")
    lat_text_present = str(lat_text).strip() not in ("", "None")
    if lon_dms is None and lon_text_present:
        issues.append(("度分秒无法解析", "经度坐标", str(lon_text), "", "经度坐标不能换算成十进制度"))
    if lat_dms is None and lat_text_present:
        issues.append(("度分秒无法解析", "纬度坐标", str(lat_text), "", "纬度坐标不能换算成十进制度"))
    if "packed" in (lon_kind, lat_kind):
        issues.append((
            "经纬度是度分秒紧凑数字",
            "经度坐标/纬度坐标",
            source,
            "已按度分秒紧凑数字换算",
            "数值如 1104651.85 表示 110°46′51.85″，不是十进制度",
        ))
    if "overflow" in (lon_kind, lat_kind):
        issues.append((
            "分或秒超过59",
            "经度坐标/纬度坐标",
            source,
            "已进位换算",
            "分或秒大于等于 60，按 60 进 1 度或 1 分后换成十进制度",
        ))

    dms_swapped = False
    if (
        lon_dms is not None and lat_dms is not None
        and 10 <= lon_dms < 20
        and in_range(lat_dms, HUNAN_LAT)
        and in_range(lon_dms + 100, HUNAN_LON)
    ):
        lon_dms += 100
        issues.append((
            "经度缺少百位",
            "经度坐标",
            source,
            "已加 100 度",
            "经度只有 11° 量级，纬度已在湖南。按湖南经度补上百位",
        ))

    if lon_dms is not None and lat_dms is not None and looks_swapped(lon_dms, lat_dms):
        lon_dms, lat_dms = lat_dms, lon_dms
        dms_swapped = True
        issues.append((
            "经纬度对调",
            "经度坐标/纬度坐标",
            source,
            "已按湖南省范围对调后再换算",
            "经度落在纬度区间、纬度落在经度区间",
        ))

    xy_lon = xy_lat = None
    if x_num is not None and y_num is not None and not (x_num == 0 and y_num == 0):
        if looks_swapped(x_num, y_num):
            xy_lon, xy_lat = y_num, x_num
            issues.append(("经纬度对调", "X/Y", source, "已对调 X/Y", "源表 X/Y 方向与经纬度相反"))
        elif in_range(x_num, HUNAN_LON) and in_range(y_num, HUNAN_LAT):
            xy_lon, xy_lat = x_num, y_num
        elif 0 < abs(x_num) < 3.5 and 0 < abs(y_num) < 3.5:
            # 数学弧度约在这个量级。技术要求要的是度，这里只识别并换回度。
            deg_x = x_num * 180.0 / 3.141592653589793
            deg_y = y_num * 180.0 / 3.141592653589793
            issues.append((
                "坐标疑似弧度",
                "X/Y",
                source,
                "已按弧度转度",
                "数值量级像数学弧度，已乘 180/π。成果仍按技术要求写成十进制度",
            ))
            if in_range(deg_x, HUNAN_LON) and in_range(deg_y, HUNAN_LAT):
                xy_lon, xy_lat = deg_x, deg_y
            elif looks_swapped(deg_x, deg_y):
                xy_lon, xy_lat = deg_y, deg_x

    chosen_lon = chosen_lat = None
    if lon_dms is not None and lat_dms is not None and in_range(lon_dms, HUNAN_LON) and in_range(lat_dms, HUNAN_LAT):
        chosen_lon, chosen_lat = lon_dms, lat_dms
        origin = "度分秒换算"
    elif xy_lon is not None:
        chosen_lon, chosen_lat = xy_lon, xy_lat
        origin = "源表十进制 X/Y"
        if lon_dms is not None and lat_dms is not None:
            issues.append((
                "度分秒超出湖南省范围",
                "经度坐标/纬度坐标",
                source,
                "改用 X/Y",
                "度分秒换算后不在湖南省范围内，改用源表十进制 X/Y",
            ))
    else:
        if lon_text_present or lat_text_present:
            issues.append(("坐标无法采用", "JD/WD", source, "", "度分秒和 X/Y 都不能得到湖南省范围内的经纬度"))
        return None, None, issues

    if (
        chosen_lon is not None
        and xy_lon is not None
        and origin == "度分秒换算"
        and (
            abs(chosen_lon - xy_lon) > COORD_TOLERANCE_DEG
            or abs(chosen_lat - xy_lat) > COORD_TOLERANCE_DEG
        )
    ):
        issues.append((
            "度分秒与十进制不一致",
            "JD/WD",
            source,
            "采用度分秒换算结果",
            "二者相差超过 %.3f 度（约 100 米）。JD/WD 采用度分秒换算值" % COORD_TOLERANCE_DEG,
        ))

    jd = round_half_up(chosen_lon, 6)
    wd = round_half_up(chosen_lat, 6)
    if not (in_range(jd, HUNAN_LON) and in_range(wd, HUNAN_LAT)):
        issues.append(("坐标超出湖南省范围", "JD/WD", source, "%s,%s" % (jd, wd), "换算结果不在湖南省范围内"))
    if dms_swapped:
        for item in issues:
            if item[0] == "经纬度对调" and item[1] == "经度坐标/纬度坐标":
                break
        else:
            issues.append(("经纬度对调", "经度坐标/纬度坐标", source, "%s,%s" % (jd, wd), "已纠正"))
    return jd, wd, issues


def gk3_zone(lon):
    """3°带带号。109.5°、112.5° 这类分带界线归入东侧一带。"""
    return int((lon + 1.5) / 3.0)


def project_cgcs2000(lon, lat):
    zone = gk3_zone(lon)
    if zone not in _TRANSFORMERS:
        _TRANSFORMERS[zone] = Transformer.from_crs(4490, 4488 + zone, always_xy=True)
    easting, northing = _TRANSFORMERS[zone].transform(lon, lat)
    return zone, round_half_up(easting, 2), round_half_up(northing, 2)


def month_day_number(value):
    """6.21 这类小于 13 的日期序列，按月.日理解。"""
    if isinstance(value, bool) or not isinstance(value, float):
        return None
    if not (1 <= value < 13):
        return None
    month = int(value)
    day = int(round((value - month) * 100))
    if 1 <= month <= 12 and 1 <= day <= 31:
        return month, day
    return None


def parse_date(value, datemode):
    if value is None or value == "":
        return None, None, "发生日期为空"
    if isinstance(value, datetime):
        clock = (value.hour, value.minute) if (value.hour or value.minute or value.second) else None
        return value.date(), clock, None
    if isinstance(value, date):
        return value, None, None
    if isinstance(value, float):
        try:
            parsed = xlrd.xldate_as_datetime(value, datemode)
        except Exception:
            return None, None, "发生日期序列号无法换算"
        clock = (parsed.hour, parsed.minute) if (value % 1) > 1e-8 else None
        return parsed.date(), clock, None
    text = str(value).strip()
    matched = re.fullmatch(r"(\d{4})\s*年\s*(\d{1,2})\s*月\s*(\d{1,2})\s*日", text)
    if matched:
        try:
            return date(int(matched.group(1)), int(matched.group(2)), int(matched.group(3))), None, None
        except ValueError:
            return None, None, "发生日期不是合法公历日"
    for fmt in ("%Y-%m-%d", "%Y/%m/%d", "%Y.%m.%d"):
        try:
            return datetime.strptime(text, fmt).date(), None, None
        except ValueError:
            continue
    return None, None, "发生日期无法解析"


def parse_time(value, datemode):
    """返回 (hour, minute, embedded_day, notes)。无法解析时 hour 为 None。"""
    notes = []
    if value is None or value == "":
        return None, None, None, ["发生时间为空"]
    if isinstance(value, time_of_day):
        return value.hour, value.minute, None, []
    if isinstance(value, datetime):
        return value.hour, value.minute, value.day, ["发生时间单元格带有日期，只取时分"]
    if isinstance(value, float):
        if value < 0:
            return None, None, None, ["发生时间是负数"]
        if value >= 1:
            try:
                parsed = xlrd.xldate_as_datetime(value, datemode)
            except Exception:
                return None, None, None, ["发生时间序列号无法换算"]
            notes.append("发生时间单元格带有日期，只取时分")
            return parsed.hour, parsed.minute, parsed.day, notes
        minutes = int((Decimal(format(value, ".12f")) * Decimal(1440)).quantize(Decimal("1"), rounding=ROUND_HALF_UP))
        if minutes == 1440:
            notes.append("发生时间对应 24:00，按 0 时 0 分记入，日期不进位")
            return 0, 0, None, notes
        if minutes > 1440:
            return None, None, None, ["发生时间超出一天"]
        hour, minute = divmod(minutes, 60)
        if value == 0:
            notes.append("发生时间为 0，按 0 时 0 分记入，请核对是不是空值被写成了 0")
        return hour, minute, None, notes

    text = str(value).strip()
    dotted = re.fullmatch(r"(\d{1,2})\.(\d{2})(?:\.(\d{2}))?", text)
    if dotted:
        hour = int(dotted.group(1))
        minute = int(dotted.group(2))
        if 0 <= hour <= 23 and 0 <= minute <= 59:
            return hour, minute, None, ["发生时间用点号分隔，按时、分读取，秒不入库"]
        return None, None, None, ["发生时间无法解析：%s" % text]
    dated = re.fullmatch(r"1900/(\d{1,2})/(\d{1,2}):(\d{2}):(\d{2})", text)
    if dated:
        hour = int(dated.group(3))
        minute = int(dated.group(4))
        if 0 <= hour <= 23 and 0 <= minute <= 59:
            return hour, minute, None, ["发生时间写成 1900 年日期串，只取其中的时分"]
        return None, None, None, ["发生时间无法解析：%s" % text]
    normalized = text.replace("：", ":").replace("点", "时").replace("－", "-").replace("—", "-")
    embedded_day = None
    day_match = re.search(r"(\d{1,2})\s*日", normalized)
    if day_match:
        embedded_day = int(day_match.group(1))
        notes.append("发生时间里写了日，日以发生日期为准")
    clock = re.search(r"(\d{1,2})\s*时\s*(\d{1,2})?\s*-?\s*分?", normalized)
    if clock:
        hour = int(clock.group(1))
        minute = int(clock.group(2) or 0)
    else:
        clock = re.search(r"(\d{1,2})\s*:\s*(\d{1,2})", normalized)
        if not clock:
            return None, None, embedded_day, ["发生时间无法解析：%s" % text]
        hour = int(clock.group(1))
        minute = int(clock.group(2))
    if "-" in normalized:
        notes.append("发生时间含多余符号“-”，已去掉后解析：%s" % text)
    if hour == 24 and minute == 0:
        notes.append("24时00分按 0 时 0 分记入，日期不进位")
        return 0, 0, embedded_day, notes
    if not (0 <= hour <= 23 and 0 <= minute <= 59):
        return None, None, embedded_day, ["发生时间超出合法时分：%s" % text]
    return hour, minute, embedded_day, notes


def normalize_cause(text):
    """返回 (标准诱发因素, 备注)。无法归类且不宜填“其他”时，标准值为空。"""
    raw = "" if text is None else str(text).strip()
    if raw == "":
        return "", "具体原因为空"
    if raw in {"正在勘查", "待查", "不详", "未知", "有待详查", "待详查"}:
        return "", "具体原因“%s”，原因未查明，诱发因素留空" % raw
    if raw in {"自然因素", "人为因素", "自然灾害"}:
        return "", "具体原因只写了“%s”，对不上诱发因素词表，留空" % raw
    found = []
    for name, pattern in YFYS_PATTERNS:
        matched = pattern.search(raw)
        if matched:
            found.append((matched.start(), name))
    found.sort()
    ordered = []
    for _, name in found:
        if name not in ordered:
            ordered.append(name)
    notes = []
    if "切破" in raw:
        notes.append("原文“切破”按“切坡”归并")
    if "隆雨" in raw:
        notes.append("原文“隆雨”按“降雨”归并")
    if "人工开挖" in raw and not re.search(r"切坡|切破|削坡", raw):
        notes.append("原文“人工开挖”按“切坡”归并")
    if re.search(r"抽水|抽排|抽取", raw) and "水事活动" in ordered and "地下采掘" in ordered:
        notes.append("原文同时有采掘和抽排水，诱发因素记两项")
    if re.search(r"修路|修道|修公路", raw) and not re.search(r"切坡|切破|开挖|削坡", raw):
        notes.append("原文“修路/修道/修公路”按“切坡”归并")
    if not ordered:
        return "其他", "具体原因不能归入词表，记为“其他”。原文：%s" % raw
    value = "、".join(ordered)
    if len(value) > 50:
        value = value[:50]
        notes.append("诱发因素超过 50 字，已截断")
    return value, "；".join(notes)


def scale_grade(disaster_type, magnitude):
    """按灾种把灾害规模数值换成规模等级。magnitude 用源表单位。"""
    if magnitude is None:
        return "", "灾害规模为空"
    if magnitude < 0:
        return "", "灾害规模为负数"
    if disaster_type == "滑坡":
        # DZ/T 0261 / 突发滑坡调查常用分级，单位 10^4 m³。
        return _grade5(magnitude, (1e5, 1e6, 1e7, 1e8)), ""
    if disaster_type == "崩塌":
        return _grade5(magnitude, (1e4, 1e5, 1e6, 1e7)), ""
    if disaster_type == "泥石流":
        # 技术要求里泥石流规模等级没有“巨型”。一次堆积方量，单位 10^4 m³。
        if magnitude >= 50 * 1e4:
            return "特大型", ""
        if magnitude >= 10 * 1e4:
            return "大型", ""
        if magnitude >= 1 * 1e4:
            return "中型", ""
        return "小型", ""
    if disaster_type == "地面塌陷":
        # 源表单位 m²，分级用 km²。
        return _grade5(magnitude / 1e6, (0.01, 0.1, 1, 10)), ""
    if disaster_type == "地面沉降":
        # 源表单位 km²。该灾种常用四级，没有单独的“特大型”。
        if magnitude >= 500:
            return "巨型", ""
        if magnitude >= 100:
            return "大型", ""
        if magnitude >= 10:
            return "中型", ""
        return "小型", ""
    if disaster_type == "地裂缝":
        # 小于 20 的按表头 km 换算成米。20 及以上按千米会是几十到几百公里，
        # 和单点灾情对不上，按米又是另一种等级，留空交给人工核对。
        if magnitude >= 20:
            as_meter = _grade5(magnitude, (500, 1000, 5000, 10000))
            as_kilometer = _grade5(magnitude * 1000, (500, 1000, 5000, 10000))
            return "", "源表单位写成 km，数值为 %s。按米是%s，按千米是%s。单位互相矛盾，规模等级留空" % (
                magnitude, as_meter, as_kilometer
            )
        return _grade5(magnitude * 1000, (500, 1000, 5000, 10000)), ""
    return "", "灾害类型没有对应的规模分级"


def _grade5(value, breaks):
    names = ["小型", "中型", "大型", "特大型", "巨型"]
    index = 0
    for bound in breaks:
        if value >= bound:
            index += 1
        else:
            break
    return names[index]


def disaster_situation(deaths, loss):
    """死亡失踪人数、直接经济损失（万元）就高确定灾情等级。"""
    def death_level(count):
        if count >= 30:
            return 3
        if count >= 10:
            return 2
        if count >= 3:
            return 1
        return 0

    def loss_level(amount):
        if amount >= 1000:
            return 3
        if amount >= 500:
            return 2
        if amount >= 100:
            return 1
        return 0

    return ZQDJ_LEVELS[max(death_level(deaths), loss_level(loss))]


def normalize_identifier(value):
    if value is None or value == "":
        return "", "隐患点编号为空，统一编号留空"
    if isinstance(value, float) and value == int(value):
        text = str(int(value))
    else:
        text = str(value).strip()
        if re.fullmatch(r"\d+\.0+", text):
            text = str(int(float(text)))
    if text in ID_INVALID:
        return "", "隐患点编号为“%s”，不是统一编号，留空" % text
    if re.fullmatch(r"\d{6,20}", text):
        return text, ""
    if re.search(r"[\u4e00-\u9fff]", text):
        return "", "隐患点编号“%s”是人名或文字，疑似填表人、复核人错列，统一编号留空" % text
    return "", "隐患点编号“%s”不是 6–20 位数字，统一编号留空" % text


def _clean_group(group):
    group = group.lstrip("至到")
    if group.startswith("村"):
        group = group[1:]
    if "片" in group and "片区" not in group:
        group = group.split("片")[-1]
    if group in {"个组", "等组", "多组", "余组", "处组", "约组"}:
        return ""
    return group


_LIST_NUM = r"(?:\d+|[〇零一二三四五六七八九十百]+)"


def _expand_group_lists(text):
    """把 15、16组、1、2、6、10组、8-10组、十七、十八组 展开成逐个组名。

    名单本身从数字或中文数字起算，避免把“十”留在地名里。地名和名单之间补顿号，
    避免“文溪三、五组”粘成“文溪三组”。
    """
    def repl_range(match):
        start, end = int(match.group(1)), int(match.group(2))
        if end <= start or end - start > 20:
            return match.group(0)
        groups = "、".join("%d组" % number for number in range(start, end + 1))
        if match.start() > 0 and "\u4e00" <= match.string[match.start() - 1] <= "\u9fff":
            return "、" + groups
        return groups

    text = re.sub(r"(\d+)\s*[-~～—至]\s*(\d+)组", repl_range, text)

    def repl_list(match):
        numbers = re.findall(_LIST_NUM, match.group(1))
        groups = "、".join(number + "组" for number in numbers)
        if match.start() > 0 and "\u4e00" <= match.string[match.start() - 1] <= "\u9fff":
            return "、" + groups
        return groups

    text = re.sub(rf"({_LIST_NUM}(?:[、，,]{_LIST_NUM})+)组", repl_list, text)

    def repl_named(match):
        names = [name for name in match.group(1).split("、") if name and name not in {"等", "个"}]
        return "、".join(name if name.endswith("组") else name + "组" for name in names)

    return re.sub(r"([\u4e00-\u9fff]{1,8}(?:、[\u4e00-\u9fff]{1,8})+)\d*个组", repl_named, text)


def _extract_group(text):
    expanded = _expand_group_lists(text)
    found = []
    for matched in GROUP_ONE_RE.finditer(expanded):
        cleaned = _clean_group(matched.group(0))
        if cleaned and cleaned not in found:
            found.append(cleaned)
    return "、".join(found)


def _extract_village(text):
    if text.startswith("居委会"):
        return "居委会", text[len("居委会"):]
    if text.startswith("社区"):
        return "社区", text[len("社区"):]
    candidates = []
    for matched in VILLAGE_SUFFIX_RE.finditer(text):
        suffix = matched.group(0)
        prefix = text[:matched.start()]
        if suffix == "村" and prefix.endswith(("会", "区", "村")):
            continue
        cut = max(prefix.rfind(mark) for mark in "组镇乡、，,")
        tail = prefix[cut + 1:] if cut >= 0 else prefix
        name_match = re.search(r"([\u4e00-\u9fff]{1,8})$", tail)
        if not name_match:
            continue
        name = name_match.group(1) + suffix
        if "组" in name:
            continue
        candidates.append((matched.start() - len(name_match.group(1)), matched.end(), name))
    if not candidates:
        return "", text
    at_start = [item for item in candidates if item[0] <= 0]
    if at_start:
        earliest = min(at_start, key=lambda item: item[1])
        rest = text[earliest[1]:]
        if re.match(r"[\u4e00-\u9fff]{1,8}组", rest) or re.match(
            r"[\u4e00-\u9fff]{0,6}村[\u4e00-\u9fff]{0,6}组", rest
        ):
            start, end, name = earliest
        else:
            start, end, name = max(at_start, key=lambda item: item[1] - item[0])
    else:
        start, end, name = min(candidates, key=lambda item: len(item[2]))
        suffix = VILLAGE_SUFFIX_RE.search(name)
        if suffix and len(name) - len(suffix.group(0)) > 4:
            name = name[-len(suffix.group(0)) - 2:]
    if name.endswith("村") and text[end:end + 1] == "村":
        name += "村"
        end += 1
    return name.lstrip("，,、"), text[:start] + text[end:]


def extract_place(place, county, city):
    original = "" if place is None else str(place)
    text = re.sub(r"\s+", "", original)
    text = (
        text.replace("（镇）", "镇")
        .replace("(镇)", "镇")
        .replace("（乡）", "乡")
        .replace("(乡)", "乡")
        .replace("（", "")
        .replace("）", "")
        .replace("(", "")
        .replace(")", "")
    )
    for prefix in (county, city, "湖南省", "湖南"):
        if prefix and text.startswith(prefix):
            text = text[len(prefix):]
    text = text.lstrip("，,、")
    town = ""
    missing = []
    matched = TOWN_RE.match(text)
    if matched and matched.group("town").endswith(("片区", "林场")) and "村" in matched.group("town"):
        # “何家洞村何家洞片区”里的片区在村名后面，不当成乡。
        matched = None
    if matched:
        town = matched.group("town").lstrip("，,、")
        text = text[matched.end():].lstrip("，,、")
    else:
        missing.append(("WZXZ", "乡", "具体地点中没有识别到乡、镇、街道或管委会"))
    village, rest = _extract_village(text)
    if not village:
        missing.append(("WZC", "村", "具体地点中没有识别到村、社区或居委会"))
    group = _extract_group(rest if village else text)
    if village and not group:
        group = _extract_group(text)
    if not group:
        missing.append(("WZZ", "组", "具体地点中没有识别到组、社或队"))
    failed = []
    if not town and re.search(r"镇|乡|街道|办事处|管委会", original):
        failed.append("具体地点里有乡级字样，但没有抽出乡")
    if not village and re.search(r"社区|居委会|村(?!民|道|级)", original):
        failed.append("具体地点里有村级字样，但没有抽出村")
    if not group and "组" in original:
        failed.append("具体地点里有“组”，但没有抽出组")
    if group and original.count("组") > group.count("组"):
        failed.append("具体地点里有多处组，成果写入了“%s”，请核对是不是还有别的组" % group)
    return town, village, group, missing, failed


def load_template_headers(path):
    if not path.exists():
        return list(TEMPLATE_HEADERS)
    book = xlrd.open_workbook(str(path))
    sheet = book.sheet_by_index(0)
    headers = [str(sheet.cell_value(0, col)).strip() for col in range(sheet.ncols)]
    if headers != TEMPLATE_HEADERS:
        raise SystemExit("标准格式表头与脚本内置字段不一致：%s" % headers)
    return headers


COLUMN_ALIASES = {
    "发生日期": ("发生日期",),
    "发生时间": ("发生时间",),
    "省": ("省",),
    "市": ("市",),
    "县": ("县",),
    "具体地点": ("具体地点", "乡镇、村组及具体地点"),
    "经度坐标": ("经度坐标",),
    "纬度坐标": ("纬度坐标",),
    "X": ("X",),
    "Y": ("Y",),
    "具体原因": ("具体原因",),
    "灾害类型": ("灾害类型",),
    "灾情等级": ("灾情等级",),
    "灾害规模": ("灾害规模",),
    "死亡(人)": ("死亡(人)",),
    "失踪(人)": ("失踪(人)",),
    "直接经济损失(万元)": ("直接经济损失(万元)",),
    "隐患点编号": ("隐患点编号",),
    "监测预警类型": ("监测预警类型",),
    "是否成功避让点": ("是否成功避让点",),
    "备注": ("备注",),
    "复核人": ("复核人",),
}
REQUIRED_SOURCE_FIELDS = (
    "发生日期", "发生时间", "省", "市", "县", "具体地点", "经度坐标", "纬度坐标",
    "具体原因", "灾害类型", "灾情等级", "灾害规模", "死亡(人)", "直接经济损失(万元)",
)


def resolve_columns(headers):
    found = {}
    for key, aliases in COLUMN_ALIASES.items():
        for alias in aliases:
            if alias in headers:
                found[key] = headers.index(alias)
                break
    absent = [name for name in REQUIRED_SOURCE_FIELDS if name not in found]
    if absent:
        raise SystemExit("源表缺少字段：%s。实际表头：%s" % ("、".join(absent), "、".join(headers)))
    return found


def load_source_table(path):
    """返回表头、带 Excel 行号的数据行、xlrd 日期模式。xlsx 由 openpyxl 读取。"""
    path = Path(path)
    if path.suffix.lower() == ".xlsx":
        import openpyxl
        workbook = openpyxl.load_workbook(str(path), data_only=True, read_only=True)
        sheet_name = "主表" if "主表" in workbook.sheetnames else workbook.sheetnames[0]
        matrix = [list(row) for row in workbook[sheet_name].iter_rows(values_only=True)]
        workbook.close()
        headers = [str(cell).strip() if cell not in (None, "") else "" for cell in matrix[0]]
        while headers and headers[-1] == "":
            headers.pop()
        table = []
        for offset, row in enumerate(matrix[1:], start=2):
            values = list(row[:len(headers)])
            if len(values) < len(headers):
                values.extend([None] * (len(headers) - len(values)))
            if all(value in (None, "") for value in values[:8]):
                continue
            table.append((offset, values))
        return headers, table, 0
    book = xlrd.open_workbook(str(path))
    sheet = book.sheet_by_name("主表") if "主表" in book.sheet_names() else book.sheet_by_index(0)
    headers = [str(sheet.cell_value(0, col)).strip() for col in range(sheet.ncols)]
    table = []
    for row in range(1, sheet.nrows):
        values = [sheet.cell_value(row, col) for col in range(sheet.ncols)]
        if all(str(value).strip() == "" for value in values[:8]):
            continue
        table.append((row + 1, values))
    return headers, table, book.datemode


def build_records(source_path, expected_year=2021):
    headers, table, datemode = load_source_table(source_path)
    columns = resolve_columns(headers)
    has_xy = "X" in columns and "Y" in columns
    has_identifier = "隐患点编号" in columns

    records = []
    problems = []
    missing = []
    audits = []
    shifted = 0
    name_shift = 0

    for excel_row, values in table:
        def raw(name):
            if name not in columns:
                return ""
            value = values[columns[name]]
            if value is None:
                return ""
            if isinstance(value, str):
                return value.replace("\xa0", " ").replace("\n", "").strip()
            return value

        county = str(raw("县"))
        city = str(raw("市"))
        place = str(raw("具体地点"))
        monitor = str(raw("监测预警类型"))
        avoid = str(raw("是否成功避让点"))
        if monitor in {"是", "否"} and avoid in {"群测群防", "专业监测", "专业监测和群测群防", "无"}:
            shifted += 1

        problems_here = []
        missing_here = []
        if city == "湘西州":
            problems_here.append((
                "市名简写",
                "WZDS",
                "湘西州",
                "湘西土家族苗族自治州",
                "与同年其余记录的全称对齐",
            ))
            city = "湘西土家族苗族自治州"

        province = str(raw("省"))
        if province in {"湖南", "湖南省"}:
            province_out = "湖南省"
        else:
            province_out = province
            problems_here.append(("省名异常", "WZS", province, province_out, "省字段不是湖南"))

        type_text = str(raw("灾害类型"))
        if type_text in DISASTER_TYPES:
            disaster_type, unit = DISASTER_TYPES[type_text]
        else:
            disaster_type, unit = type_text, ""
            problems_here.append(("灾害类型不在已知六类", "ZHLX", type_text, disaster_type, "去掉单位后仍无法归类，原样写入"))

        jd, wd, coord_issues = choose_coordinates(raw("经度坐标"), raw("纬度坐标"), raw("X"), raw("Y"))
        problems_here.extend(coord_issues)
        zone = easting = northing = None
        if jd is not None and wd is not None:
            zone, easting, northing = project_cgcs2000(jd, wd)
        else:
            missing_here.append(("JD", "经度", "经纬度无法换算，留空"))
            missing_here.append(("WD", "纬度", "经纬度无法换算，留空"))
            missing_here.append(("X", "X坐标", "没有可用经纬度，投影坐标留空"))
            missing_here.append(("Y", "Y坐标", "没有可用经纬度，投影坐标留空"))

        raw_date = raw("发生日期")
        occurred, date_clock, date_note = parse_date(raw_date, datemode)
        month_day = month_day_number(raw_date)
        if month_day and (occurred is None or occurred.year <= 1900):
            try:
                read_as_month_day = date(expected_year, month_day[0], month_day[1])
            except ValueError:
                read_as_month_day = None
            if read_as_month_day is not None:
                problems_here.append((
                    "发生日期按月.日读取",
                    "FSSJN",
                    str(raw_date),
                    read_as_month_day.isoformat(),
                    "单元格数值是 %s，Excel 读成了 %s。按月.日写入 %d 年" % (
                        raw_date,
                        occurred.isoformat() if occurred else "空",
                        expected_year,
                    ),
                ))
                occurred = read_as_month_day
                date_clock = None
        year = month = day = None
        if occurred is not None and occurred.year < 1990:
            problems_here.append((
                "发生日期无效",
                "FSSJN",
                str(raw_date),
                "",
                "换算结果是 %s，不像调查年份，年月日留空" % occurred.isoformat(),
            ))
            missing_here.append(("FSSJN", "发生年", "发生日期无效"))
            missing_here.append(("FSSJY", "发生月", "发生日期无效"))
            missing_here.append(("FSSJR", "发生日", "发生日期无效"))
            occurred = None
        if occurred is None:
            problems_here.append(("发生日期无法解析", "FSSJN", str(raw("发生日期")), "", date_note or ""))
            missing_here.append(("FSSJN", "发生年", date_note or "发生日期无法解析"))
            missing_here.append(("FSSJY", "发生月", date_note or "发生日期无法解析"))
            missing_here.append(("FSSJR", "发生日", date_note or "发生日期无法解析"))
        else:
            if occurred.year == expected_year + 100:
                corrected = occurred.replace(year=expected_year)
                problems_here.append((
                    "发生日期多了100年",
                    "FSSJN",
                    str(raw("发生日期")),
                    corrected.isoformat(),
                    "序列号换算是 %s，同月日正好比 %d 年多 100 年，按 %d 年写入" % (
                        occurred.isoformat(), expected_year, expected_year
                    ),
                ))
                occurred = corrected
            year, month, day = occurred.year, occurred.month, occurred.day
            if occurred.year != expected_year:
                problems_here.append((
                    "发生日期不在%d年" % expected_year,
                    "FSSJN",
                    str(raw("发生日期")),
                    occurred.isoformat(),
                    "调查表名为 %d 年 1–12 月，这条日期是 %s，仍按原日期写入" % (
                        expected_year, occurred.isoformat()
                    ),
                ))

        hour, minute, embedded_day, time_notes = parse_time(raw("发生时间"), datemode)
        if date_clock and hour is None:
            hour, minute = date_clock
            time_notes.append("发生时间空着，改用发生日期单元格里的时分")
        for note in time_notes:
            if note == "发生时间为空":
                missing_here.append(("FSSJS", "发生时", "发生时间为空"))
                missing_here.append(("FSSJF", "发生分", "发生时间为空"))
            elif note.startswith("发生时间无法解析") or note.startswith("发生时间超出") or note.startswith("发生时间是负数") or note.startswith("发生时间序列"):
                problems_here.append(("发生时间无法解析", "FSSJS", str(raw("发生时间")), "", note))
                missing_here.append(("FSSJS", "发生时", note))
                missing_here.append(("FSSJF", "发生分", note))
            else:
                problems_here.append(("发生时间需核对", "FSSJS", str(raw("发生时间")), "" if hour is None else "%d时%d分" % (hour, minute), note))
        if embedded_day is not None and day is not None and embedded_day != day:
            problems_here.append((
                "发生时间中的日与发生日期不一致",
                "FSSJR",
                str(raw("发生时间")),
                str(day),
                "时间栏写了 %d 日，发生日期是 %d 日，日以发生日期为准" % (embedded_day, day),
            ))

        town, village, group, place_missing, place_failed = extract_place(place, county, city)
        for code, name, reason in place_missing:
            missing_here.append((code, name, reason + "。原文：" + place))
        for reason in place_failed:
            problems_here.append(("行政区提取失败", "WZXZ/WZC/WZZ", place, " / ".join(x for x in (town, village, group) if x), reason))

        if has_identifier:
            raw_identifier = raw("隐患点编号")
            identifier, id_note = normalize_identifier(raw_identifier)
            if not identifier:
                missing_here.append(("TYBH", "统一编号", id_note))
                identifier_text = "" if isinstance(raw_identifier, float) else str(raw_identifier).strip()
                if identifier_text and identifier_text not in ID_INVALID and re.search(r"[\u4e00-\u9fff]", identifier_text):
                    name_shift += 1
                    problems_here.append(("隐患点编号错位", "TYBH", identifier_text, "", id_note))
        else:
            identifier = ""
            remark = str(raw("备注"))
            found_id = re.search(r"统一编号\s*(\d{6,20})", remark)
            if found_id:
                identifier = found_id.group(1)
                problems_here.append((
                    "备注中的统一编号",
                    "TYBH",
                    remark,
                    identifier,
                    "源表没有隐患点编号列，从备注提取统一编号",
                ))
            elif re.fullmatch(r"[\u4e00-\u9fff]{2,4}", remark) and not str(raw("复核人")).strip():
                problems_here.append((
                    "尾部列疑似错位",
                    "备注",
                    remark,
                    "",
                    "备注是人名且复核人为空，疑似填表人、复核人左移。标准字段未使用这些列",
                ))

        cause, cause_note = normalize_cause(raw("具体原因"))
        if not cause:
            missing_here.append(("YFYS", "诱发因素", cause_note))
        elif cause == "其他" or cause_note:
            problems_here.append(("诱发因素已归并", "YFYS", str(raw("具体原因")), cause, cause_note or "已按词表归并"))

        magnitude = parse_number(raw("灾害规模"))
        grade, grade_note = scale_grade(disaster_type, magnitude)
        if magnitude is None:
            problems_here.append(("灾害规模无法解析", "GMDJ", str(raw("灾害规模")), "", "不能换算规模等级"))
            missing_here.append(("GMDJ", "规模等级", "灾害规模无法解析"))
        elif grade_note:
            problems_here.append(("规模等级无法换算", "GMDJ", str(raw("灾害规模")), "", grade_note))
            missing_here.append(("GMDJ", "规模等级", grade_note))
        elif magnitude == 0:
            problems_here.append(("灾害规模为0", "GMDJ", "0", grade, "规模为 0 仍按阈值下限计入，请核对是不是没填"))
        if disaster_type == "地面塌陷" and magnitude is not None and 0 <= magnitude < 1:
            problems_here.append((
                "地面塌陷面积异常",
                "GMDJ",
                str(raw("灾害规模")),
                grade,
                "源表单位是 m²，数值小于 1。请核对是不是平方千米，或小数点位错了",
            ))
        if disaster_type == "地面沉降" and magnitude is not None and magnitude >= 100:
            problems_here.append((
                "地面沉降面积异常",
                "GMDJ",
                str(raw("灾害规模")),
                grade,
                "按源表标注的 km² 分成 %s。数值达到 %s km²，请核对是不是把平方米写成了平方千米" % (grade, magnitude),
            ))

        volume = magnitude if disaster_type == "滑坡" and magnitude is not None and magnitude >= 0 else None

        deaths = parse_number(raw("死亡(人)"))
        missing_people = parse_number(raw("失踪(人)")) if len(values) > 17 else 0
        loss = parse_number(raw("直接经济损失(万元)"))
        if deaths is None:
            problems_here.append(("死亡人数无法解析", "SWRS", str(raw("死亡(人)")), "", "死亡人数留空"))
            missing_here.append(("SWRS", "死亡人数", "死亡人数无法解析"))
        if loss is None:
            problems_here.append(("直接损失无法解析", "ZJSS", str(raw("直接经济损失(万元)")), "", "直接经济损失留空"))
            missing_here.append(("ZJSS", "直接损失", "直接经济损失无法解析"))

        situation = str(raw("灾情等级"))
        if situation not in ZQDJ_LEVELS:
            problems_here.append(("灾情等级不在词表", "ZQDJ", situation, "", "不是特大型、大型、中型、小型，留空"))
            situation_out = ""
            missing_here.append(("ZQDJ", "灾情等级", "源值不在词表"))
            calculated = ""
        else:
            situation_out = situation
            calculated = ""
            if deaths is not None and loss is not None:
                calculated = disaster_situation((deaths or 0) + (missing_people or 0), loss)
                if calculated != situation:
                    problems_here.append((
                        "灾情等级与伤亡损失不一致",
                        "ZQDJXZ",
                        situation,
                        calculated,
                        "按死亡 %s、失踪 %s、直接损失 %s 万元就高应为 %s。ZQDJ 保留源表等级，治理后等级修正列填写 %s" % (
                            deaths, missing_people or 0, loss, calculated, calculated
                        ),
                    ))

        record = {key: "" for key in OUTPUT_HEADERS}
        record.update({
            "FID": len(records),
            "TYBH": identifier,
            "ZHLX": disaster_type,
            "WZS": province_out,
            "WZDS": city,
            "WZX": county,
            "WZXZ": town,
            "WZC": village,
            "WZZ": group,
            "JD": "" if jd is None else jd,
            "WD": "" if wd is None else wd,
            "X": "" if easting is None else easting,
            "Y": "" if northing is None else northing,
            "FSSJN": "" if year is None else year,
            "FSSJY": "" if month is None else month,
            "FSSJR": "" if day is None else day,
            "FSSJS": "" if hour is None else hour,
            "FSSJF": "" if minute is None else minute,
            "YFYS": cause,
            "HTTJ": "" if volume is None else volume,
            "GMDJ": grade,
            "ZQDJ": situation_out,
            "ZQDJXZ": calculated if calculated and calculated != situation_out else "",
            "SWRS": "" if deaths is None else int(deaths),
            "ZJSS": "" if loss is None else loss,
        })
        records.append(record)
        for kind, field, source, adopted, detail in problems_here:
            problems.append({
                "源表行号": excel_row,
                "问题类型": kind,
                "字段": field,
                "源值": source,
                "采用值": adopted,
                "说明": detail,
                "县": county,
                "具体地点": place,
            })
        for code, name, reason in missing_here:
            missing.append({
                "级别": "单条",
                "源表行号": excel_row,
                "字段代码": code,
                "字段名称": name,
                "原因": reason,
                "县": county,
                "具体地点": place,
            })
        audits.append({
            "源表行号": excel_row,
            "县": county,
            "具体地点": place,
            "灾害类型": disaster_type,
            "原始经度": raw("经度坐标"),
            "原始纬度": raw("纬度坐标"),
            "原始X": raw("X"),
            "原始Y": raw("Y"),
            "JD": record["JD"],
            "WD": record["WD"],
            "投影带号": "" if zone is None else zone,
            "投影X": record["X"],
            "投影Y": record["Y"],
            "原始规模": raw("灾害规模"),
            "规模单位": unit,
            "GMDJ": grade,
            "HTTJ": record["HTTJ"],
            "原始灾情": raw("灾情等级"),
            "核算灾情": calculated,
            "ZQDJ": situation_out,
            "ZQDJXZ": calculated if calculated and calculated != situation_out else "",
            "原始原因": raw("具体原因"),
            "YFYS": cause,
            "发生日期原文": raw("发生日期"),
            "发生时间原文": raw("发生时间"),
            "年": record["FSSJN"],
            "月": record["FSSJY"],
            "日": record["FSSJR"],
            "时": record["FSSJS"],
            "分": record["FSSJF"],
            "乡": town,
            "村": village,
            "组": group,
            "TYBH": identifier,
        })

    for code in TABLE_MISSING_FIELDS:
        missing.append({
            "级别": "全表",
            "源表行号": "",
            "字段代码": code,
            "字段名称": HEADER_ALIAS.get(code, code),
            "原因": "源调查表没有这个字段，技术要求中的对应内容无法回填，整列留空",
            "县": "",
            "具体地点": "",
        })
    missing.append({
        "级别": "全表",
        "源表行号": "",
        "字段代码": "HTTJ",
        "字段名称": "滑坡体积",
        "原因": "只把灾种为滑坡、单位为 m³ 的灾害规模写入 HTTJ。崩塌、泥石流等方量不写入滑坡体积，数值保留在转换对照的原始规模列",
        "县": "",
        "具体地点": "",
    })
    if not has_identifier:
        missing.append({
            "级别": "全表",
            "源表行号": "",
            "字段代码": "TYBH",
            "字段名称": "统一编号",
            "原因": "源调查表没有隐患点编号字段。备注里写明统一编号的已提取，其余留空",
            "县": "",
            "具体地点": "",
        })

    if has_xy:
        xy_source = "源表 X、Y 实际是十进制经纬度，不是投影米"
        xy_note = "技术要求规定 CGCS2000、高斯-克吕格 3°分带并加带号。成果按 ArcGIS 轴向：X 为东坐标，Y 为北坐标。逐条带号见转换对照"
    else:
        xy_source = "源表没有 X、Y 列"
        xy_note = "平面坐标由纠正后的经纬度直接计算。CGCS2000、高斯-克吕格 3°分带并加带号。X 为东坐标，Y 为北坐标"
    problems.insert(0, {
        "源表行号": "",
        "问题类型": "全表：平面坐标已重算",
        "字段": "X/Y",
        "源值": xy_source,
        "采用值": "CGCS2000 高斯-克吕格 3°带，带号加在东坐标前",
        "说明": xy_note,
        "县": "",
        "具体地点": "",
    })
    problems.insert(1, {
        "源表行号": "",
        "问题类型": "全表：经纬度写成十进制度",
        "字段": "JD/WD",
        "源值": "源表经度坐标、纬度坐标是度分秒文本",
        "采用值": "十进制度，保留 6 位小数",
        "说明": "技术要求写明“以度为单位数值，保留 6 位有效小数”，标准样例也是 113.722211 这种十进制度。没有改成数学弧度。对调、无法解析、和 X/Y 不一致的记录另列",
        "县": "",
        "具体地点": "",
    })
    if shifted:
        problems.insert(2, {
            "源表行号": "",
            "问题类型": "全表：监测预警列错位",
            "字段": "监测预警类型/是否成功避让点/备注",
            "源值": "约 %d 行把“是/否”填在监测预警类型，把群测群防填在是否成功避让点" % shifted,
            "采用值": "这三列不进入标准表",
            "说明": "标准字段没有这些列。错位没有参与本次填表，避免把错列内容写进成果",
            "县": "",
            "具体地点": "",
        })
    if name_shift:
        problems.insert(2, {
            "源表行号": "",
            "问题类型": "全表：隐患点编号写成了人名",
            "字段": "TYBH",
            "源值": "%d 行的是否为隐患点、隐患点编号是人名，填表人和复核人列为空" % name_shift,
            "采用值": "统一编号留空",
            "说明": "这是填表人、复核人向左错了两列。标准表不采用人名当统一编号，逐条见问题清单",
            "县": "",
            "具体地点": "",
        })
    return records, problems, missing, audits, shifted, name_shift


def _styles():
    return {
        "header": xlwt.easyxf("font: bold on, height 200; align: horiz center, vert center, wrap on; pattern: pattern solid, fore_colour gray25"),
        "text": xlwt.easyxf("align: vert center, wrap on"),
        "int": xlwt.easyxf("align: vert center", num_format_str="0"),
        "deg": xlwt.easyxf("align: vert center", num_format_str="0.000000"),
        "meter": xlwt.easyxf("align: vert center", num_format_str="#,##0.00"),
        "num": xlwt.easyxf("align: vert center", num_format_str="0.###"),
    }


def _write_header(sheet, headers, style):
    for col, name in enumerate(headers):
        sheet.write(0, col, name, style)
    sheet.row(0).height_mismatch = True
    sheet.row(0).height = 360
    sheet.panes_frozen = True
    sheet.horz_split_pos = 1


def write_standard(path, records):
    book = xlwt.Workbook(encoding="utf-8")
    sheet = book.add_sheet("hp")
    styles = _styles()
    _write_header(sheet, OUTPUT_HEADERS, styles["header"])
    integer_fields = {"FID", "FSSJN", "FSSJY", "FSSJR", "FSSJS", "FSSJF", "SWRS"}
    degree_fields = {"JD", "WD"}
    meter_fields = {"X", "Y"}
    number_fields = {"HTTJ", "ZJSS"}
    widths = {
        "FID": 8, "TYBH": 18, "ZHLX": 12, "WZS": 12, "WZDS": 22, "WZX": 14,
        "WZXZ": 16, "WZC": 16, "WZZ": 16, "JD": 14, "WD": 14, "X": 16, "Y": 14,
        "YFYS": 28, "GMDJ": 12, "ZQDJ": 12, "ZQDJXZ": 16, "HTTJ": 12, "ZJSS": 12,
    }
    for col, name in enumerate(OUTPUT_HEADERS):
        sheet.col(col).width = 256 * widths.get(name, 12)
    for row_index, record in enumerate(records, start=1):
        for col, name in enumerate(OUTPUT_HEADERS):
            value = record[name]
            if value == "" or value is None:
                continue
            if name in integer_fields:
                sheet.write(row_index, col, int(value), styles["int"])
            elif name in degree_fields:
                sheet.write(row_index, col, float(value), styles["deg"])
            elif name in meter_fields:
                sheet.write(row_index, col, float(value), styles["meter"])
            elif name in number_fields:
                sheet.write(row_index, col, float(value), styles["num"])
            else:
                sheet.write(row_index, col, value, styles["text"])
    book.save(str(path))


def write_table(path, sheet_name, rows, columns, extra_sheets=None):
    book = xlwt.Workbook(encoding="utf-8")
    sheet = book.add_sheet(sheet_name)
    styles = _styles()
    _write_header(sheet, columns, styles["header"])
    for col, name in enumerate(columns):
        sheet.col(col).width = 256 * (48 if name in {"说明", "原因", "源值", "具体地点", "内容"} else 18)
    for row_index, row in enumerate(rows, start=1):
        for col, name in enumerate(columns):
            value = row.get(name, "")
            if value == "" or value is None:
                continue
            if name in {"源表行号", "FID"} and isinstance(value, int):
                sheet.write(row_index, col, value, styles["int"])
            else:
                sheet.write(row_index, col, value, styles["text"])
    if extra_sheets:
        for name, content_rows, content_columns in extra_sheets:
            extra = book.add_sheet(name)
            _write_header(extra, content_columns, styles["header"])
            for col, title in enumerate(content_columns):
                extra.col(col).width = 256 * (80 if title in {"内容", "说明"} else 22)
            for row_index, row in enumerate(content_rows, start=1):
                for col, title in enumerate(content_columns):
                    value = row.get(title, "")
                    if value != "" and value is not None:
                        extra.write(row_index, col, value, styles["text"])
    book.save(str(path))


def processing_notes(records, problems, missing, shifted, expected_year=2021, name_shift=0):
    type_counts = Counter(row["ZHLX"] for row in records)
    grade_counts = Counter(row["GMDJ"] for row in records)
    problem_counts = Counter(row["问题类型"] for row in problems)
    fissure_blank = sum(1 for row in records if row["ZHLX"] == "地裂缝" and row["GMDJ"] == "")
    full_notes = sum(1 for row in problems if str(row["问题类型"]).startswith("全表"))
    if fissure_blank:
        fissure_text = "表头单位是 km，数值和单点灾情对不上。按千米、按米会分成不同等级，%d 条规模等级留空" % fissure_blank
    else:
        fissure_text = "本年没有地裂缝记录"
    if shifted:
        monitor_text = "%d 行的监测预警类型、是否成功避让点、备注错位。标准表不使用这三列" % shifted
    else:
        monitor_text = "监测预警类型、是否成功避让点取值正常，没有出现列错位"
    lines = [
        ("记录数", "%d 条源记录全部写入成果，顺序与源表一致" % len(records)),
        ("成果表", "工作表名 hp。字段顺序与《数据标准格式.xls》一致，并在 ZQDJ 后增加 ZQDJXZ（治理后等级修正）"),
        ("灾种构成", "、".join("%s %d" % (name, type_counts[name]) for name in sorted(type_counts))),
        ("规模等级构成", "、".join("%s %d" % (name or "未分级", grade_counts[name]) for name in ["小型", "中型", "大型", "特大型", "巨型", ""] if grade_counts[name])),
        ("省", "源表“湖南”统一写成“湖南省”"),
        ("乡、村、组", "从具体地点拆出。县名如果重复写在具体地点开头，先去掉再拆。15、16组、1、2、6、10组这类并列组全部展开，不截成最后一个"),
        ("经纬度", "度分秒换成十进制度并保留 6 位小数。经度落到 24–30、纬度落到 108–114 时判定为对调并纠正"),
        ("弧度", "技术要求和标准样例都是“度”，不是数学弧度。成果 JD、WD 不用弧度。源数据里也没有落在弧度量级的经纬度"),
        ("平面坐标", "源 X/Y 是十进制经纬度。成果 X/Y 为 CGCS2000 三度带高斯投影，东坐标含带号。X 东、Y 北"),
        ("统一编号", "沿用能识别的隐患点编号；空、无、否留空"),
        ("灾害类型", "去掉源表括号里的单位，写成滑坡、崩塌、泥石流、地面塌陷、地裂缝、地面沉降"),
        ("发生时间", "发生日期拆成年月日，发生时间拆成时分。空的时分留空，不写成 0"),
        ("滑坡体积", "只有滑坡的灾害规模（m³）写入 HTTJ"),
        ("规模等级-滑坡", "体积 m³：小型 <10万，中型 10万–100万，大型 100万–1000万，特大型 1000万–1亿，巨型 ≥1亿"),
        ("规模等级-崩塌", "体积 m³：小型 <1万，中型 1万–10万，大型 10万–100万，特大型 100万–1000万，巨型 ≥1000万"),
        ("规模等级-泥石流", "体积 m³：小型 <1万，中型 1万–10万，大型 10万–50万，特大型 ≥50万。技术要求此灾种无巨型"),
        ("规模等级-地面塌陷", "源单位 m²，先换算 km²：小型 <0.01，中型 0.01–0.1，大型 0.1–1，特大型 1–10，巨型 ≥10"),
        ("规模等级-地面沉降", "源单位 km²：小型 <10，中型 10–100，大型 100–500，巨型 ≥500"),
        ("规模等级-地裂缝", fissure_text),
        ("灾情等级", "ZQDJ 保留源表填写值。按死亡+失踪、直接损失就高核算，与源表不一致的写入 ZQDJXZ，并记入问题清单"),
        ("灾情核算标准", "特大型：死亡失踪≥30 或损失≥1000万；大型：≥10 人或 ≥500万；中型：≥3 人或 ≥100万；其余小型"),
        ("诱发因素", "从具体原因归入：降雨、地震、河流侵蚀、冻融、切坡、加载、水事活动、地下采掘、其他。同一条原因里能对上的类型都写入。强隆雨按降雨，修公路按切坡，采矿兼抽排水记地下采掘和水事活动"),
        ("监测预警错位", monitor_text),
        ("隐患点编号错列", "%d 行把人名写进隐患点编号，统一编号留空" % name_shift),
        ("留空原则", "源表和两份标准说明都找不到的内容留空，并记入缺失清单。不用 0 代替空值"),
        ("问题条数", "%d（含 %d 条全表说明）" % (len(problems), full_notes)),
        ("缺失条数", "%d（含全表字段说明）" % len(missing)),
        ("问题类型", "；".join("%s %d" % (name, problem_counts[name]) for name in problem_counts)),
    ]
    if expected_year == 2015:
        lines.extend([
            ("与2016相同", "没有 X、Y 列，投影只靠经纬度；没有隐患点编号列；地点列是乡镇、村组及具体地点；没有监测预警和是否成功避让列"),
            ("坐标", "空着的经纬度只记缺失，不当成解析失败。能认出的符号错误已换算，包括秒符号ʺ、第二个度符号当分、分符号写成点。分或秒大于等于 60 的已进位。换算后仍不在湖南的留空，没有改猜"),
            ("时间", "有 1 条日期在 2014 年，按原日期保留。直接经济损失有 1 格是空格，留空"),
            ("灾情与规模", "灾情等级与伤亡、损失不一致的ZQDJ 保留源表等级，应属等级写入 ZQDJXZ。地裂缝有 1 条数值按千米和按米等级不同，规模等级留空"),
            ("合计核对", "记录 2323 条，死亡合计 18 人，失踪 0 人，直接损失 43363.46 万元，与工作簿 Sheet4 透视表总计一致"),
            ("未入库表", "“市县”下拉菜单和 Sheet4 透视表不是逐条灾情，未写入成果"),
        ])
    if expected_year == 2016:
        lines.extend([
            ("与2017相同", "没有 X、Y 列，投影只靠经纬度；没有隐患点编号列；地点列是乡镇、村组及具体地点；没有监测预警和是否成功避让列"),
            ("坐标", "有经纬度对调，已纠正。新化县一批经度写成 11°，纬度已在湖南，已补成 111°。28″57′39″、29′00′39″ 按度分秒换算。仍超出湖南的纬度 38°、22°、20° 和经度 114° 以东的记录留空"),
            ("时间", "3 条日期单元格是 6.21、6.27、6.28，Excel 读成 1900 年，已按 2016 年的月.日写入。2015 年和 2013 年的日期按原值保留。发生时间“待查”留空"),
            ("诱发因素", "人工开挖归入切坡"),
            ("灾情与规模", "灾情等级与伤亡、损失不一致的ZQDJ 保留源表等级，应属等级写入 ZQDJXZ。地裂缝只有 0.002 km，按千米换算后仍是小型"),
            ("合计", "记录全部入库。死亡合计 25 人，失踪没有大于 0 的记录，直接损失合计 87802.08 万元。本年工作簿没有透视表可对照"),
            ("未入库表", "“市县”下拉菜单不是逐条灾情，未写入成果"),
        ])
    if expected_year == 2017:
        lines.extend([
            ("与2018相同", "没有 X、Y 列，投影只靠经纬度；没有隐患点编号列；地点列是乡镇、村组及具体地点；没有监测预警和是否成功避让列"),
            ("坐标", "多数是度分秒。部分分或秒大于等于 60，已进位。部分用〫代替度符号，已按度符号换算。纬度超出湖南、经纬度为空、或换算后仍不在湖南的记录留空"),
            ("时间", "日期文本 2017/6/12 已解析。落在 2016 年的记录按原日期写入并列入问题清单"),
            ("灾情与规模", "灾情等级与伤亡、损失不一致的ZQDJ 保留源表等级，应属等级写入 ZQDJXZ。地裂缝表头单位是 km，数值过大、按千米和按米等级不同的留空。地面沉降面积达到 100 km² 及以上的按标注单位分级，并列入问题清单"),
            ("合计核对", "记录 3490 条，死亡合计 33 人，失踪 1 人，直接损失 153116.406 万元，与工作簿透视表总计一致"),
            ("未入库表", "Sheet2 透视表和“市县”下拉菜单不是逐条灾情，未写入成果"),
        ])
    if expected_year == 2018:
        lines.extend([
            ("与2019相同", "没有 X、Y 列，投影只靠经纬度；没有隐患点编号列；地点列名是乡镇、村组及具体地点；没有监测预警和是否成功避让，因此没有后两年的那两种列错位"),
            ("2018年单独处理", "1 条市名“湘西州”改成“湘西土家族苗族自治州”。备注写明统一编号的提取为统一编号。片区、林场开头的地点按乡级拆出。“三、五组”拆成两个组"),
            ("坐标", "276 条经纬度都是度分秒文本，没有对调，没有紧凑数字，没有分秒大于等于 60。已换成十进制度并投影"),
            ("尾部列", "3 行备注是人名且复核人为空，疑似尾部列左移。受灾对象备注有时重复了主要受灾对象。这两列不进入标准表"),
            ("灾情与规模", "灾情等级与伤亡、损失不一致的记录ZQDJ 保留源表等级，应属等级写入 ZQDJXZ。地面沉降面积按标注的 km² 分级，最大 40 km²，未达到 100 km² 的异常线。本年没有地裂缝"),
            ("合计核对", "记录 276 条，死亡合计 9 人，失踪 1 人，直接损失 6564.5 万元，与工作簿透视表总计一致"),
            ("未入库表", "“市县”下拉菜单和 Sheet2 透视表不是逐条灾情，未写入成果"),
        ])
    if expected_year == 2019:
        lines.extend([
            ("与后两年相同", "度分秒换成十进制度；省名补成湖南省；乡、村、组从地点拆出；灾害规模按灾种换成等级；诱发因素按词表归并；遥感和滑坡结构字段整列留空；平面坐标用 CGCS2000 三度带"),
            ("与后两年不同-表结构", "2019 年没有 X、Y 列，投影只靠经纬度。没有隐患点编号，统一编号整列留空。没有监测预警、是否成功避让这两列，因此没有 2021 年的列错位，也没有 2020 年的人名错列"),
            ("与后两年不同-坐标", "2019 年有 1 条经纬度对调。没有 2020 年那种度分秒紧凑数字。分或秒大于等于 60 的条数比 2020 年多。个别纬度超出湖南或与经度相同，且没有 X、Y 可回退，这两类经纬度留空"),
            ("与后两年不同-时间灾情", "绝大多数日期在 2019 年，另有落在其他年份的记录，仍按原日期写入并列入问题清单。灾情等级与直接损失不一致的记录ZQDJ 保留源表等级，应属等级写入 ZQDJXZ。本年没有地裂缝"),
            ("未入库表", "工作簿中的“市县”下拉菜单不是灾情记录，未写入成果"),
        ])
    if expected_year == 2020:
        lines.extend([
            ("与2021相同", "度分秒要换成十进制度；源表 X/Y 是十进制经纬度，成果改为投影坐标；省名补成湖南省；乡、村、组从具体地点拆；灾害规模是数量，要换成规模等级；诱发因素按词表归并；统一编号大量缺失；遥感和滑坡结构字段整列没有"),
            ("与2021不同-列", "2021 年有 535 行监测预警类型、是否成功避让点、备注错位。2020 年这三列是群测群防、无、是、否，没有这种错位。2020 年另有 %d 行把人名写进是否为隐患点和隐患点编号" % name_shift),
            ("与2021不同-坐标", "2020 年没有经纬度对调。慈利县 20 条是度分秒紧凑数字。另有分或秒大于等于 60、私用字符当度符号、分秒符号写反。2021 年的主要坐标问题是 3 条经纬度对调"),
            ("与2021不同-灾情", "2020 年有灾情等级与直接损失不一致的记录，成果ZQDJ 保留源表等级，应属等级写入 ZQDJXZ。2020 年没有地裂缝，因此没有 2021 年那种千米和米互相矛盾。2020 年日期都落在 2020 年，没有 2121 这种整百年偏移"),
            ("未入库表", "工作簿中的“市县”下拉菜单和“透视表”不是灾情记录，未写入成果。主表末尾空行已跳过"),
        ])
    return [{"项目": name, "内容": text} for name, text in lines]


def validate(records, problems, require_swap=True):
    errors = []
    if not records:
        errors.append("没有记录")
    swapped_rows = {row["源表行号"] for row in problems if row["问题类型"] == "经纬度对调"}
    for record in records:
        if record["ZHLX"] not in {"滑坡", "崩塌", "泥石流", "地面塌陷", "地裂缝", "地面沉降"}:
            errors.append("非法灾种 %s" % record["ZHLX"])
        if record["GMDJ"] and record["GMDJ"] not in GMDJ_LEVELS:
            errors.append("非法规模 %s" % record["GMDJ"])
        if record["ZQDJ"] and record["ZQDJ"] not in ZQDJ_LEVELS:
            errors.append("非法灾情 %s" % record["ZQDJ"])
        if record.get("ZQDJXZ") and record["ZQDJXZ"] not in ZQDJ_LEVELS:
            errors.append("非法治理后等级 %s" % record["ZQDJXZ"])
        if record.get("ZQDJXZ") and record["ZQDJXZ"] == record["ZQDJ"]:
            errors.append("治理后等级与源等级相同，不应填写 %s" % record["ZQDJXZ"])
        if record["WZS"] != "湖南省":
            errors.append("省未规范化 %s" % record["WZS"])
        for token in filter(None, str(record["YFYS"]).split("、")):
            if token not in YFYS_VOCAB:
                errors.append("诱发因素超出词表 %s" % record["YFYS"])
        if record["JD"] != "" and not in_range(record["JD"], HUNAN_LON):
            errors.append("经度出范围 %s" % record["JD"])
        if record["WD"] != "" and not in_range(record["WD"], HUNAN_LAT):
            errors.append("纬度出范围 %s" % record["WD"])
        if record["ZHLX"] != "滑坡" and record["HTTJ"] != "":
            errors.append("非滑坡写入了滑坡体积")
        if record["JD"] != "" and record["X"] != "":
            zone = gk3_zone(record["JD"])
            if int(record["X"] // 1000000) != zone:
                errors.append("投影带号与经度不一致 %s %s" % (record["JD"], record["X"]))
    if require_swap and not swapped_rows:
        errors.append("没有识别到任何经纬度对调，与源表不符")
    return errors


def run(source_path, template_path, out_dir, expected_year=2021):
    load_template_headers(template_path)
    records, problems, missing, audits, shifted, name_shift = build_records(source_path, expected_year)
    errors = validate(records, problems, require_swap=(expected_year == 2021))
    if errors:
        raise SystemExit("成果校验未通过：\n" + "\n".join(errors[:30]))
    out_dir.mkdir(parents=True, exist_ok=True)
    standard_path = out_dir / ("%d年地质灾害基本情况_标准格式.xls" % expected_year)
    problem_path = out_dir / ("%d年地质灾害_数据问题清单.xls" % expected_year)
    missing_path = out_dir / ("%d年地质灾害_数据缺失清单.xls" % expected_year)
    audit_path = out_dir / ("%d年地质灾害_转换对照.xls" % expected_year)
    write_standard(standard_path, records)
    notes = processing_notes(records, problems, missing, shifted, expected_year, name_shift)
    write_table(
        problem_path,
        "问题清单",
        problems,
        ["源表行号", "问题类型", "字段", "源值", "采用值", "说明", "县", "具体地点"],
        extra_sheets=[("处理说明", notes, ["项目", "内容"])],
    )
    write_table(
        missing_path,
        "缺失清单",
        missing,
        ["级别", "源表行号", "字段代码", "字段名称", "原因", "县", "具体地点"],
    )
    write_table(
        audit_path,
        "转换对照",
        audits,
        list(audits[0].keys()) if audits else ["源表行号"],
    )
    return {
        "records": len(records),
        "problems": len(problems),
        "missing": len(missing),
        "shifted": shifted,
        "standard": standard_path,
        "problems_path": problem_path,
        "missing_path": missing_path,
        "audit_path": audit_path,
        "notes": notes,
        "problem_counts": Counter(row["问题类型"] for row in problems),
    }


def _sheet_rows(path, sheet_name=None):
    book = xlrd.open_workbook(str(path))
    if sheet_name is None:
        sheet = book.sheet_by_index(0)
    else:
        try:
            sheet = book.sheet_by_name(sheet_name)
        except xlrd.XLRDError:
            return [], []
    headers = [str(sheet.cell_value(0, col)).strip() for col in range(sheet.ncols)]
    integer_names = {
        "FID", "FSSJN", "FSSJY", "FSSJR", "FSSJS", "FSSJF", "SWRS",
        "源表行号", "投影带号", "年", "月", "日", "时", "分",
    }
    float_names = {"JD", "WD", "X", "Y", "HTTJ", "ZJSS", "投影X", "投影Y"}
    rows = []
    for row_index in range(1, sheet.nrows):
        item = {}
        for col, name in enumerate(headers):
            value = sheet.cell_value(row_index, col)
            if value == "":
                item[name] = ""
            elif isinstance(value, float) and name in integer_names:
                item[name] = int(value)
            elif isinstance(value, float) and name == "TYBH" and value == int(value):
                item[name] = str(int(value))
            elif isinstance(value, float) and name not in float_names and value == int(value) and name not in {"原始经度", "原始纬度", "原始X", "原始Y", "原始规模"}:
                item[name] = str(int(value))
            else:
                item[name] = value
        rows.append(item)
    return headers, rows


def _parts(text):
    return [part for part in re.split(r"[、，,]", str(text)) if part]


def _group_contained(part, text):
    start = 0
    while True:
        index = text.find(part, start)
        if index < 0:
            return False
        if index > 0 and text[index - 1].isdigit() and part[:1].isdigit():
            start = index + 1
            continue
        return True


def _prefer_place(old, new, kind):
    old = "" if old is None else str(old).strip()
    new = "" if new is None else str(new).strip()
    if not new or old == new:
        return old
    if not old:
        return new
    if kind == "组":
        old_parts, new_parts = _parts(old), _parts(new)
        if len(new_parts) > len(old_parts) and set(old_parts) <= set(new_parts):
            return new
        if len(new_parts) > len(old_parts) and old_parts == new_parts[-len(old_parts):]:
            return new
        if len(new_parts) > len(old_parts) and all(part in old for part in new_parts):
            return new
        if (
            len(old_parts) == len(new_parts)
            and old_parts != new_parts
            and all(old_part.endswith(new_part) for old_part, new_part in zip(old_parts, new_parts))
        ):
            return new
        if new.endswith("组") and old.startswith("区") and new.endswith(old):
            return new
        messy = ("村", "片区", "林场")
        if any(token in old for token in messy) and not any(token in new for token in messy):
            return new
        if (
            old.endswith(new)
            and new.endswith("组")
            and 0 < len(old) - len(new) <= 8
            and any(token in old[: len(old) - len(new)] for token in ("区", "场", "镇", "乡"))
        ):
            return new
        junk = {"个组", "组", "等组", "组组"}
        old_real = [part for part in old_parts if part not in junk and not part.endswith("组组")]
        new_real = [part for part in new_parts if part not in junk and not part.endswith("组组")]
        if new_real and set(old_real) <= set(new_real) and (
            len(new_real) > len(old_real) or any(part in junk or part.endswith("组组") for part in old_parts)
        ):
            return new
        if new_real and len(new_real) > len(old_parts) and all(_group_contained(part, old) for part in new_real):
            return "、".join(new_real)
        return old
    if kind == "乡":
        if new.endswith(("片区", "林场")) and not old.endswith(("片区", "林场", "镇", "乡", "街道", "办事处", "管委会")):
            return new
        return old
    if "片区" in old or "林场" in old:
        return new
    return old


def _prefer_cause(old, new):
    old = "" if old is None else str(old).strip()
    new = "" if new is None else str(new).strip()
    old_parts = _parts(old)
    new_parts = _parts(new)
    if not new_parts:
        return old
    if not old_parts:
        return new
    if set(old_parts) < set(new_parts):
        return "、".join(new_parts)
    return old


def _place_failures(place, town, village, group):
    failed = []
    if not town and re.search(r"镇|乡|街道|办事处|管委会", place):
        failed.append("具体地点里有乡级字样，但没有抽出乡")
    if not village and re.search(r"社区|居委会|村(?!民|道|级)", place):
        failed.append("具体地点里有村级字样，但没有抽出村")
    if not group and "组" in place:
        failed.append("具体地点里有“组”，但没有抽出组")
    if group and place.count("组") > group.count("组"):
        failed.append("具体地点里有多处组，成果写入了“%s”，请核对是不是还有别的组" % group)
    return failed


def _patch_notes(notes):
    replacements = {
        "成果表": "工作表名 hp。字段顺序与《数据标准格式.xls》一致，并在 ZQDJ 后增加 ZQDJXZ（治理后等级修正）",
        "乡、村、组": "从具体地点拆出。县名如果重复写在具体地点开头，先去掉再拆。15、16组、1、2、6、10组这类并列组全部展开，不截成最后一个",
        "灾情等级": "ZQDJ 保留源表填写值。按死亡+失踪、直接损失就高核算，与源表不一致的写入 ZQDJXZ，并记入问题清单",
        "诱发因素": "从具体原因归入：降雨、地震、河流侵蚀、冻融、切坡、加载、水事活动、地下采掘、其他。同一条原因里能对上的类型都写入。强隆雨按降雨，修公路按切坡，采矿兼抽排水记地下采掘和水事活动",
    }
    seen = set()
    for row in notes:
        if row.get("项目") in replacements:
            row["内容"] = replacements[row["项目"]]
            seen.add(row["项目"])
        content = str(row.get("内容") or "")
        if "保留源表等级" in content and "ZQDJXZ" not in content:
            row["内容"] = content.replace("保留源表等级", "ZQDJ 保留源表等级，应属等级写入 ZQDJXZ")
    for name, text in replacements.items():
        if name not in seen:
            notes.append({"项目": name, "内容": text})
    return notes


def refresh_outputs(out_dir):
    """按现行提取规则回写已有治理表。日期、规模等级、统一编号保持原成果。"""
    summary = []
    for year in range(2015, 2022):
        standard_path = out_dir / ("%d年地质灾害基本情况_标准格式.xls" % year)
        audit_path = out_dir / ("%d年地质灾害_转换对照.xls" % year)
        problem_path = out_dir / ("%d年地质灾害_数据问题清单.xls" % year)
        missing_path = out_dir / ("%d年地质灾害_数据缺失清单.xls" % year)
        if not standard_path.exists() or not audit_path.exists():
            continue
        _, records = _sheet_rows(standard_path)
        audit_headers, audits = _sheet_rows(audit_path)
        _, problems = _sheet_rows(problem_path)
        _, missing = _sheet_rows(missing_path)
        _, notes = _sheet_rows(problem_path, "处理说明")
        if len(records) != len(audits):
            raise SystemExit("%d 年成果与对照行数不一致" % year)
        adopted = {}
        place_changes = Counter()
        cause_changes = 0
        grade_fills = 0
        for record, audit in zip(records, audits):
            place = str(audit.get("具体地点") or "")
            county = str(audit.get("县") or record.get("WZX") or "")
            city = str(record.get("WZDS") or "")
            town, village, group, _, _ = extract_place(place, county, city)
            town = _prefer_place(record.get("WZXZ", ""), town, "乡")
            village = _prefer_place(record.get("WZC", ""), village, "村")
            group = _prefer_place(record.get("WZZ", ""), group, "组")
            if town != str(record.get("WZXZ") or ""):
                place_changes["乡"] += 1
            if village != str(record.get("WZC") or ""):
                place_changes["村"] += 1
            if group != str(record.get("WZZ") or ""):
                place_changes["组"] += 1
            record["WZXZ"] = town
            record["WZC"] = village
            record["WZZ"] = group
            fresh_cause, cause_note = normalize_cause(str(audit.get("原始原因") or ""))
            cause = _prefer_cause(record.get("YFYS", ""), fresh_cause)
            if cause != str(record.get("YFYS") or ""):
                cause_changes += 1
            record["YFYS"] = cause
            calculated = str(audit.get("核算灾情") or "").strip()
            source_grade = str(record.get("ZQDJ") or "").strip()
            record["ZQDJXZ"] = calculated if calculated and calculated != source_grade else ""
            if record["ZQDJXZ"]:
                grade_fills += 1
            audit["乡"] = town
            audit["村"] = village
            audit["组"] = group
            audit["YFYS"] = cause
            audit["ZQDJXZ"] = record["ZQDJXZ"]
            row_no = audit.get("源表行号")
            adopted[row_no] = {
                "town": town,
                "village": village,
                "group": group,
                "cause": cause,
                "grade": record["ZQDJXZ"],
                "failed": _place_failures(place, town, village, group),
                "place": place,
                "county": county,
                "cause_note": cause_note,
                "raw_cause": str(audit.get("原始原因") or ""),
            }
        if "ZQDJXZ" not in audit_headers:
            index = audit_headers.index("ZQDJ") + 1 if "ZQDJ" in audit_headers else len(audit_headers)
            audit_headers.insert(index, "ZQDJXZ")
        kept_problems = []
        for row in problems:
            row_no = row.get("源表行号")
            info = adopted.get(row_no)
            kind = str(row.get("问题类型") or "")
            detail = str(row.get("说明") or "")
            if info and kind == "行政区提取失败":
                if detail in info["failed"]:
                    kept_problems.append(row)
                    continue
                if detail.startswith("具体地点里有多处组"):
                    updated = [item for item in info["failed"] if item.startswith("具体地点里有多处组")]
                    if updated:
                        row["说明"] = updated[0]
                        row["采用值"] = info["group"]
                        kept_problems.append(row)
                    continue
                continue
            if info and kind == "灾情等级与伤亡损失不一致":
                row["字段"] = "ZQDJXZ"
                row["采用值"] = info["grade"]
                if "治理后等级修正" not in detail:
                    row["说明"] = detail.rstrip("。") + "。ZQDJ 保留源表等级，治理后等级修正列填写 %s" % info["grade"]
            if info and kind == "诱发因素已归并" and info["cause"] and str(row.get("采用值") or "") != info["cause"]:
                if set(_parts(row.get("采用值") or "")) < set(_parts(info["cause"])):
                    row["采用值"] = info["cause"]
                    row["说明"] = info["cause_note"] or row.get("说明") or ""
            kept_problems.append(row)
        present = {(row.get("源表行号"), str(row.get("问题类型") or "")) for row in kept_problems}
        for row_no, info in adopted.items():
            if info["cause"] and info["cause_note"] and (row_no, "诱发因素已归并") not in present:
                kept_problems.append({
                    "源表行号": row_no,
                    "问题类型": "诱发因素已归并",
                    "字段": "YFYS",
                    "源值": info["raw_cause"],
                    "采用值": info["cause"],
                    "说明": info["cause_note"],
                    "县": info["county"],
                    "具体地点": info["place"],
                })
        kept_missing = []
        for row in missing:
            info = adopted.get(row.get("源表行号"))
            code = str(row.get("字段代码") or "")
            if info and str(row.get("级别") or "") == "单条":
                if code == "WZXZ" and info["town"]:
                    continue
                if code == "WZC" and info["village"]:
                    continue
                if code == "WZZ" and info["group"]:
                    continue
                if code == "YFYS" and info["cause"]:
                    continue
            kept_missing.append(row)
        for record in records:
            record.setdefault("ZQDJXZ", "")
        write_standard(standard_path, records)
        write_table(audit_path, "转换对照", audits, audit_headers)
        write_table(
            problem_path,
            "问题清单",
            kept_problems,
            ["源表行号", "问题类型", "字段", "源值", "采用值", "说明", "县", "具体地点"],
            extra_sheets=[("处理说明", _patch_notes(notes), ["项目", "内容"])],
        )
        write_table(
            missing_path,
            "缺失清单",
            kept_missing,
            ["级别", "源表行号", "字段代码", "字段名称", "原因", "县", "具体地点"],
        )
        summary.append((year, len(records), dict(place_changes), cause_changes, grade_fills, len(problems) - len(kept_problems), len(missing) - len(kept_missing)))
    return summary


def main(argv):
    source = Path(argv[1]) if len(argv) > 1 else DEFAULT_SOURCE
    template = Path(argv[2]) if len(argv) > 2 else DEFAULT_TEMPLATE
    out_dir = Path(argv[3]) if len(argv) > 3 else DEFAULT_OUT
    if len(argv) > 4:
        expected_year = int(argv[4])
    elif "2015" in source.name:
        expected_year = 2015
    elif "2016" in source.name:
        expected_year = 2016
    elif "2017" in source.name:
        expected_year = 2017
    elif "2018" in source.name:
        expected_year = 2018
    elif "2019" in source.name:
        expected_year = 2019
    elif "2020" in source.name:
        expected_year = 2020
    else:
        expected_year = 2021
    result = run(source, template, out_dir, expected_year)
    print("records", result["records"])
    print("problems", result["problems"])
    print("missing", result["missing"])
    print("shifted_monitor_rows", result["shifted"])
    for name, count in result["problem_counts"].most_common():
        print("problem\t%d\t%s" % (count, name))
    print("wrote", result["standard"])
    print("wrote", result["problems_path"])
    print("wrote", result["missing_path"])
    print("wrote", result["audit_path"])


if __name__ == "__main__":
    main(sys.argv)
