#!/usr/bin/env python3
# -*- coding: utf-8 -*-

import unittest
from datetime import date, datetime, time

import xlrd

from standardize_2021 import (
    month_day_number,
    choose_coordinates,
    disaster_situation,
    extract_place,
    gk3_zone,
    normalize_cause,
    parse_date,
    parse_dms,
    parse_time,
    project_cgcs2000,
    round_half_up,
    scale_grade,
)


class CoordinateTests(unittest.TestCase):
    def test_dms_to_decimal(self):
        self.assertEqual(round_half_up(parse_dms("111°42′10″"), 6), 111.702778)
        self.assertEqual(round_half_up(parse_dms("24°50′41″"), 6), 24.844722)
        self.assertEqual(round_half_up(parse_dms("112。  31′29\""), 6), 112.524722)
        self.assertAlmostEqual(parse_dms("26°05′45.10″"), 26.09586111, places=6)
        self.assertAlmostEqual(parse_dms("112°46ˊ37.56〃"), 112 + 46 / 60 + 37.56 / 3600, places=6)
        self.assertAlmostEqual(parse_dms("112 °26′38′"), 112.44388889, places=6)
        self.assertAlmostEqual(parse_dms("111°43′28"), 111.72444444, places=6)
        self.assertAlmostEqual(parse_dms("109°47″03.8″"), 109.78438889, places=6)
        self.assertAlmostEqual(parse_dms("27°86′50″"), 28.44722222, places=6)
        self.assertAlmostEqual(parse_dms("111\ue78e37′43″"), 111.62861111, places=6)
        self.assertAlmostEqual(parse_dms("26°33″06′"), 26.55166667, places=5)
        self.assertAlmostEqual(parse_dms("112°32｀54〃"), 112.54833333, places=6)
        self.assertAlmostEqual(parse_dms("109〫09′11″"), 109 + 9 / 60 + 11 / 3600, places=6)
        self.assertAlmostEqual(parse_dms("113.02′54″"), 113 + 2 / 60 + 54 / 3600, places=6)
        self.assertAlmostEqual(parse_dms("28″57′39″"), 28 + 57 / 60 + 39 / 3600, places=6)
        self.assertAlmostEqual(parse_dms("29′00′39″"), 29 + 39 / 3600, places=6)
        self.assertAlmostEqual(parse_dms("112°31′22ʺ"), 112 + 31 / 60 + 22 / 3600, places=6)
        self.assertAlmostEqual(parse_dms("29°28°07.2″"), 29 + 28 / 60 + 7.2 / 3600, places=6)

    def test_missing_longitude_hundreds(self):
        jd, wd, issues = choose_coordinates("11°38′26″", "27°35′39″", "", "")
        self.assertEqual(jd, round_half_up(111 + 38 / 60 + 26 / 3600, 6))
        self.assertTrue(any(item[0] == "经度缺少百位" for item in issues))

    def test_packed_dms_and_overflow(self):
        jd, wd, issues = choose_coordinates(1104651.85, 291317.34, 110.78106944, 29.22148333)
        self.assertEqual(jd, 110.781069)
        self.assertEqual(wd, 29.221483)
        self.assertTrue(any(item[0] == "经纬度是度分秒紧凑数字" for item in issues))
        self.assertFalse(any(item[0] == "度分秒无法解析" for item in issues))
        _, _, overflow = choose_coordinates("111°10′28″", "27°86′50″", 111.17444444, 28.44722222)
        self.assertTrue(any(item[0] == "分或秒超过59" for item in overflow))

    def test_swap_uses_hunan_range(self):
        jd, wd, issues = choose_coordinates("26°05′45.10″", "112°42′23.87″", 112.70663056, 26.09586111)
        self.assertEqual(jd, 112.706631)
        self.assertEqual(wd, 26.095861)
        self.assertTrue(any(item[0] == "经纬度对调" for item in issues))

    def test_consistent_dms_has_no_swap(self):
        jd, wd, issues = choose_coordinates("111°42′10″", "24°50′41″", 111.70277778, 24.84472222)
        self.assertEqual((jd, wd), (111.702778, 24.844722))
        self.assertFalse(any(item[0] == "经纬度对调" for item in issues))
        self.assertFalse(any(item[0] == "度分秒与十进制不一致" for item in issues))

    def test_projection_zone_and_axis(self):
        self.assertEqual(gk3_zone(111.702778), 37)
        self.assertEqual(gk3_zone(112.9388), 38)
        self.assertEqual(gk3_zone(109.95), 37)
        zone, easting, northing = project_cgcs2000(112.9388, 28.2282)
        self.assertEqual(zone, 38)
        self.assertTrue(38000000 < easting < 39000000)
        self.assertTrue(2500000 < northing < 3500000)
        self.assertEqual(int(easting // 1000000), 38)


class TimeAndGradeTests(unittest.TestCase):
    def test_excel_fraction_and_text_time(self):
        self.assertEqual(parse_time(0.854166666666667, 0)[:2], (20, 30))
        self.assertEqual(parse_time("9日22时", 0)[:3], (22, 0, 9))
        self.assertEqual(parse_time("24时00分", 0)[:2], (0, 0))
        self.assertEqual(parse_time("10时3-分", 0)[:2], (10, 3))
        self.assertEqual(parse_time("01:10", 0)[:2], (1, 10))
        self.assertEqual(parse_time("16点30分", 0)[:2], (16, 30))
        self.assertEqual(parse_time("1900/1/10:00:00", 0)[:2], (0, 0))
        self.assertEqual(parse_time("20.20.01", 0)[:2], (20, 20))
        self.assertAlmostEqual(parse_dms("26°21′15.″"), 26 + 21 / 60 + 15 / 3600, places=6)
        self.assertAlmostEqual(parse_dms('113°9′18.″'), 113 + 9 / 60 + 18 / 3600, places=6)
        self.assertEqual(normalize_cause("强隆雨")[0], "降雨")
        self.assertEqual(normalize_cause("修公路")[0], "切坡")
        self.assertEqual(normalize_cause("当地居民深水抽井")[0], "水事活动")

    def test_text_date(self):
        parsed, clock, note = parse_date("2021年8月24日", 0)
        self.assertEqual(parse_date(datetime(2018, 1, 6), 0)[0], date(2018, 1, 6))
        self.assertEqual(parse_time(time(6, 0), 0)[:2], (6, 0))
        self.assertEqual(month_day_number(6.21), (6, 21))
        self.assertEqual(month_day_number(6.27), (6, 27))
        self.assertIsNone(month_day_number(42367.0))
        self.assertEqual(parsed, date(2021, 8, 24))
        self.assertIsNone(clock)
        self.assertIsNone(note)

    def test_scale_and_situation(self):
        self.assertEqual(scale_grade("滑坡", 100)[0], "小型")
        self.assertEqual(scale_grade("滑坡", 183000)[0], "中型")
        self.assertEqual(scale_grade("崩塌", 56)[0], "小型")
        self.assertEqual(scale_grade("崩塌", 20000)[0], "中型")
        self.assertEqual(scale_grade("泥石流", 285000)[0], "大型")
        self.assertEqual(scale_grade("泥石流", 25300)[0], "中型")
        self.assertEqual(scale_grade("泥石流", 600000)[0], "特大型")
        self.assertEqual(scale_grade("地面塌陷", 24)[0], "小型")
        self.assertEqual(scale_grade("地面沉降", 0.2)[0], "小型")
        self.assertEqual(scale_grade("地裂缝", 0.6)[0], "中型")
        self.assertEqual(disaster_situation(0, 100), "中型")
        self.assertEqual(disaster_situation(0, 2000), "特大型")
        self.assertEqual(disaster_situation(1, 5), "小型")
        self.assertEqual(disaster_situation(30, 1), "特大型")

    def test_cause_mapping(self):
        self.assertEqual(normalize_cause("强降雨、切坡建房、地质条件较差")[0], "降雨、切坡")
        self.assertEqual(normalize_cause("岩溶发育")[0], "其他")
        self.assertEqual(normalize_cause("爆破、采空")[0], "地下采掘")
        self.assertEqual(normalize_cause("雨水侵蚀")[0], "降雨")
        self.assertEqual(normalize_cause("地基不稳固，建房加载")[0], "加载")
        self.assertEqual(normalize_cause("降雨/切破建房")[0], "降雨、切坡")
        self.assertEqual(normalize_cause("自然因素")[0], "")
        self.assertEqual(normalize_cause("正在勘查")[0], "")
        self.assertEqual(normalize_cause("采矿和地下水活动")[0], "地下采掘、水事活动")
        self.assertEqual(normalize_cause("采矿、矿坑抽水等人类活动")[0], "地下采掘、水事活动")


class PlaceTests(unittest.TestCase):
    def test_places(self):
        cases = [
            ("大圩镇大村村", "江华县", "", "大圩镇", "大村村", ""),
            ("桂阳县雷坪镇陈溪村五组", "桂阳县", "", "雷坪镇", "陈溪村", "五组"),
            ("集兵镇白马村簸箕坪组", "衡阳县", "", "集兵镇", "白马村", "簸箕坪组"),
            (" 大洲上洲村4组 ", "平江县", "", "", "大洲上洲村", "4组"),
            ("平口镇山洋村G354--K725+900", "安化县", "", "平口镇", "山洋村", ""),
            ("桥市乡塘湾村", "", "", "桥市乡", "塘湾村", ""),
            ("桂阳县方元镇周家村水窝头组", "桂阳县", "", "方元镇", "周家村", "水窝头组"),
            ("虎踞镇峰仙村下屋组村道旁", "", "", "虎踞镇", "峰仙村", "下屋组"),
            ("宜阳街道新建三组", "", "", "宜阳街道", "", "新建三组"),
            ("三合镇西庄居委会4组", "", "", "三合镇", "西庄居委会", "4组"),
            ("源口瑶族乡三源村横开河3组", "", "", "源口瑶族乡", "三源村", "横开河3组"),
            ("金竹山镇金竹村10组刘铁丁屋前滑坡", "", "", "金竹山镇", "金竹村", "10组"),
            ("太和堂镇园珠山村34组", "", "", "太和堂镇", "园珠山村", "34组"),
            ("兰江乡新山村真武形组", "", "", "兰江乡", "新山村", "真武形组"),
            ("桑植县上洞街乡院子村张家湾组", "桑植县", "", "上洞街乡", "院子村", "张家湾组"),
            ("花岩溪管委会高峰村3组", "", "", "花岩溪管委会", "高峰村", "3组"),
            ("已略乡上夯坨组村民龙爱全屋后", "", "", "已略乡", "", "上夯坨组"),
            ("灶市街道办事处彭桥九组彭桥社区网格楼栋5-13号楼前道路边山体", "", "", "灶市街道办事处", "彭桥社区", "彭桥九组"),
            ("西岭（镇）双安完小学校", "", "", "西岭镇", "", ""),
            ("教子垭居委会村刘家岗组", "", "", "", "教子垭居委会", "刘家岗组"),
            ("滔溪镇长乐社区村4组", "", "", "滔溪镇", "长乐社区", "4组"),
            ("长寿镇、将民村", "", "", "长寿镇", "将民村", ""),
            ("东湖镇坪田村杉山组、大屋组", "", "", "东湖镇", "坪田村", "杉山组、大屋组"),
            ("骆村坪村向绪球屋后", "", "", "", "骆村坪村", ""),
            ("桂东县人社局办公楼后山坡（琴山社区）", "桂东县", "", "", "琴山社区", ""),
            ("壶天镇中石村2组湘壶连接线西侧水田内、18组旱地内", "", "", "壶天镇", "中石村", "2组、18组"),
            ("茅柳村城背组（桃树窝）、水口组（盆脑）", "", "", "", "茅柳村", "城背组、水口组"),
            ("三市镇居委会农一组", "", "", "三市镇", "居委会", "农一组"),
            ("石市镇石玉村石门组/中湾组/秧田组", "", "", "石市镇", "石玉村", "石门组、中湾组、秧田组"),
            ("宜潭片区黄桥村福十组", "", "", "宜潭片区", "黄桥村", "福十组"),
            ("大熊山林场蚩尤工区9组", "", "", "大熊山林场", "", "蚩尤工区9组"),
            ("滔溪镇文溪三、五组", "", "", "滔溪镇", "", "三组、五组"),
            ("何家洞村何家洞片区2组", "", "", "", "何家洞村", "何家洞片区2组"),
            ("白溪镇戴冠村1、2、6、10组段公路", "", "", "白溪镇", "戴冠村", "1组、2组、6组、10组"),
            ("蒋家桥镇胡坪村15、16组", "", "", "蒋家桥镇", "胡坪村", "15组、16组"),
            ("伍市镇青冲村2组、8-10组", "", "", "伍市镇", "青冲村", "2组、8组、9组、10组"),
            ("官铺村11、12组", "", "", "", "官铺村", "11组、12组"),
            ("南金乡九龙池村十七、十八组", "", "", "南金乡", "九龙池村", "十七组、十八组"),
            ("岚角山街道春光村十一、十二组", "", "", "岚角山街道", "春光村", "十一组、十二组"),
            ("安沙镇安沙社区安沙组等6个组", "", "", "安沙镇", "安沙社区", "安沙组"),
            ("井头镇上源村五四组至左家组村级公路", "", "", "井头镇", "上源村", "五四组、左家组"),
            ("川口片区敏东村石村组", "", "", "川口片区", "敏东村", "石村组"),
            ("川口片区畔冲组油铺湾组", "", "", "川口片区", "", "畔冲组、油铺湾组"),
            ("宜潭片区禄福村禄福、新屋2个组", "", "", "宜潭片区", "禄福村", "禄福组、新屋组"),
        ]
        for place, county, city, town, village, group in cases:
            got = extract_place(place, county, city)
            self.assertEqual((got[0], got[1], got[2]), (town, village, group), place)


class WorkbookTests(unittest.TestCase):
    def test_known_source_rows(self):
        from pathlib import Path
        import standardize_2021 as job

        source = Path(__file__).resolve().parent / "source" / "2021年1-12月地质灾害基本情况调查表.xls"
        if not source.exists():
            self.skipTest("source workbook is not in the workspace")
        records, problems, _, _, _, _ = job.build_records(source)
        self.assertEqual(len(records), 543)
        first = records[0]
        self.assertEqual(first["ZHLX"], "地面塌陷")
        self.assertEqual(first["WZXZ"], "大圩镇")
        self.assertEqual(first["WZC"], "大村村")
        self.assertEqual(first["WZZ"], "")
        self.assertEqual((first["JD"], first["WD"]), (111.702778, 24.844722))
        self.assertEqual(first["GMDJ"], "小型")
        self.assertEqual(first["YFYS"], "其他")
        self.assertEqual((first["FSSJN"], first["FSSJY"], first["FSSJR"]), (2021, 1, 2))
        self.assertEqual((first["FSSJS"], first["FSSJF"]), (20, 30))
        self.assertEqual(int(first["X"] // 1000000), 37)
        second = records[1]
        self.assertEqual((second["JD"], second["WD"]), (112.706631, 26.095861))
        self.assertTrue(any(item["源表行号"] == 3 and item["问题类型"] == "经纬度对调" for item in problems))
        book = xlrd.open_workbook(str(source))
        self.assertEqual(job.parse_date(book.sheet_by_index(0).cell_value(1, 0), book.datemode)[0], date(2021, 1, 2))


if __name__ == "__main__":
    unittest.main()
