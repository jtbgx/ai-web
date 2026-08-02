/*
 * 由 scripts/build_data.py 从 2026 年浙江、贵州投档表生成
 * 仅保留江苏、浙江院校；专业为浙江与贵州考生可报考的重叠专业
 * 手工修改会被重新生成覆盖，请优先修改 Excel 后重新运行脚本
 */

const DATA_NOTICE = '真实数据：由 2026 年浙江全量、贵州首选历史/首选物理投档表生成；仅保留江浙沪院校的重叠专业。';

const SCHOOLS = 
[
  {
    "name": "上海中医药大学",
    "region": "上海",
    "city": "上海",
    "type": "双一流",
    "tags": "双一流",
    "zj": 608,
    "zjRank": 45251,
    "gzHistory": null,
    "gzHistoryRank": null,
    "gzPhysics": 543,
    "gzPhysicsRank": 34533,
    "majors": [
      {
        "name": "中医学(屠呦呦班)",
        "zjScore": 660,
        "zjRank": 7694,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 609,
        "gzPhysicsRank": 8730
      },
      {
        "name": "中西医临床医学(岳阳创新班)",
        "zjScore": 650,
        "zjRank": 12474,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 600,
        "gzPhysicsRank": 11323
      },
      {
        "name": "中药学(创新班)",
        "zjScore": 633,
        "zjRank": 22933,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 562,
        "gzPhysicsRank": 25068
      },
      {
        "name": "中药制药(创新班)",
        "zjScore": 641,
        "zjRank": 17530,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 579,
        "gzPhysicsRank": 18201
      },
      {
        "name": "中医学(5+3一体化)",
        "zjScore": 653,
        "zjRank": 10718,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 609,
        "gzPhysicsRank": 8730
      },
      {
        "name": "中医学(5+3一体化，汇聚创新班)",
        "zjScore": 658,
        "zjRank": 8459,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 609,
        "gzPhysicsRank": 8730
      },
      {
        "name": "中医学(5+3一体化，针推骨伤英语方向)",
        "zjScore": 658,
        "zjRank": 8742,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 609,
        "gzPhysicsRank": 8730
      },
      {
        "name": "中西医临床医学",
        "zjScore": 633,
        "zjRank": 22874,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 600,
        "gzPhysicsRank": 11323
      },
      {
        "name": "智能医学工程(医工创新班)",
        "zjScore": 629,
        "zjRank": 25918,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 573,
        "gzPhysicsRank": 20486
      },
      {
        "name": "生物医学工程(中医信息与工程方向)",
        "zjScore": 626,
        "zjRank": 28363,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 579,
        "gzPhysicsRank": 18367
      },
      {
        "name": "药学(中外合作办学)",
        "zjScore": 608,
        "zjRank": 45251,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 543,
        "gzPhysicsRank": 34533
      }
    ]
  },
  {
    "name": "上海交通大学",
    "region": "上海",
    "city": "上海",
    "type": "双一流",
    "tags": "985/211",
    "zj": 698,
    "zjRank": 150,
    "gzHistory": null,
    "gzHistoryRank": null,
    "gzPhysics": 685,
    "gzPhysicsRank": 89,
    "majors": [
      {
        "name": "电子信息类(含IEEE班、CS永强班、IC英才班、AI学院专业)",
        "zjScore": 698,
        "zjRank": 150,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 685,
        "gzPhysicsRank": 89
      },
      {
        "name": "电子信息类(含致远ACM班、CS永强班、AI学院专业)",
        "zjScore": 700,
        "zjRank": 81,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 685,
        "gzPhysicsRank": 89
      }
    ]
  },
  {
    "name": "上海交通大学医学院",
    "region": "上海",
    "city": "上海",
    "type": "双一流",
    "tags": "985/211",
    "zj": 675,
    "zjRank": 2955,
    "gzHistory": null,
    "gzHistoryRank": null,
    "gzPhysics": 648,
    "gzPhysicsRank": 1811,
    "majors": [
      {
        "name": "临床医学(八年制本博连读)",
        "zjScore": 694,
        "zjRank": 321,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 648,
        "gzPhysicsRank": 1811
      },
      {
        "name": "临床医学(八年制本博连读，法语班)",
        "zjScore": 698,
        "zjRank": 153,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 648,
        "gzPhysicsRank": 1811
      },
      {
        "name": "临床医学(八年制本博连读，口腔方向)",
        "zjScore": 695,
        "zjRank": 279,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 648,
        "gzPhysicsRank": 1811
      },
      {
        "name": "临床医学(英语班)",
        "zjScore": 675,
        "zjRank": 2955,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 648,
        "gzPhysicsRank": 1811
      }
    ]
  },
  {
    "name": "上海体育大学",
    "region": "上海",
    "city": "上海",
    "type": "双一流",
    "tags": "双一流",
    "zj": 597,
    "zjRank": 57397,
    "gzHistory": null,
    "gzHistoryRank": null,
    "gzPhysics": 491,
    "gzPhysicsRank": 68285,
    "majors": [
      {
        "name": "体育经济与管理",
        "zjScore": 616,
        "zjRank": 37583,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 520,
        "gzPhysicsRank": 47409
      },
      {
        "name": "数据科学与大数据技术",
        "zjScore": 604,
        "zjRank": 49338,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 561,
        "gzPhysicsRank": 25480
      },
      {
        "name": "运动人体科学(中外合作办学)",
        "zjScore": 597,
        "zjRank": 57397,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 491,
        "gzPhysicsRank": 68285
      },
      {
        "name": "运动康复",
        "zjScore": 619,
        "zjRank": 34368,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 528,
        "gzPhysicsRank": 42560
      },
      {
        "name": "康复治疗学",
        "zjScore": 605,
        "zjRank": 48971,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 518,
        "gzPhysicsRank": 48791
      },
      {
        "name": "运动与公共健康",
        "zjScore": 598,
        "zjRank": 56544,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 515,
        "gzPhysicsRank": 50900
      },
      {
        "name": "应用心理学",
        "zjScore": 603,
        "zjRank": 50433,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 527,
        "gzPhysicsRank": 43233
      },
      {
        "name": "运动能力开发",
        "zjScore": 613,
        "zjRank": 40077,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 523,
        "gzPhysicsRank": 46046
      }
    ]
  },
  {
    "name": "上海外国语大学",
    "region": "上海",
    "city": "上海",
    "type": "双一流",
    "tags": "211",
    "zj": 648,
    "zjRank": 13638,
    "gzHistory": null,
    "gzHistoryRank": null,
    "gzPhysics": 569,
    "gzPhysicsRank": 22209,
    "majors": [
      {
        "name": "翻译(多元方向)",
        "zjScore": 648,
        "zjRank": 13638,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 607,
        "gzPhysicsRank": 9273
      },
      {
        "name": "国际经济与贸易",
        "zjScore": 654,
        "zjRank": 10306,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 569,
        "gzPhysicsRank": 22209
      },
      {
        "name": "法学",
        "zjScore": 653,
        "zjRank": 11056,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 607,
        "gzPhysicsRank": 9367
      },
      {
        "name": "工商管理类(卓越管理人才计划)",
        "zjScore": 650,
        "zjRank": 12454,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 611,
        "gzPhysicsRank": 8212
      },
      {
        "name": "新闻传播学类(卓越国际新闻传播人才计划)",
        "zjScore": 649,
        "zjRank": 12912,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 600,
        "gzPhysicsRank": 11422
      }
    ]
  },
  {
    "name": "上海大学",
    "region": "上海",
    "city": "上海",
    "type": "双一流",
    "tags": "211",
    "zj": 633,
    "zjRank": 22848,
    "gzHistory": 595,
    "gzHistoryRank": 1834,
    "gzPhysics": 576,
    "gzPhysicsRank": 19364,
    "majors": [
      {
        "name": "思想政治教育",
        "zjScore": 651,
        "zjRank": 12034,
        "gzHistoryScore": 595,
        "gzHistoryRank": 1834,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "工商管理(中外合作办学)",
        "zjScore": 643,
        "zjRank": 16048,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 593,
        "gzPhysicsRank": 13461
      },
      {
        "name": "理科试验班类",
        "zjScore": 652,
        "zjRank": 11219,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 610,
        "gzPhysicsRank": 8503
      },
      {
        "name": "理科试验班(钱伟长学院)",
        "zjScore": 652,
        "zjRank": 11327,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 620,
        "gzPhysicsRank": 6178
      },
      {
        "name": "经济学类",
        "zjScore": 643,
        "zjRank": 16107,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 607,
        "gzPhysicsRank": 9439
      },
      {
        "name": "电气类",
        "zjScore": 652,
        "zjRank": 11388,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 611,
        "gzPhysicsRank": 8217
      },
      {
        "name": "通信工程(卓越工程师班)",
        "zjScore": 654,
        "zjRank": 10263,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 630,
        "gzPhysicsRank": 4261
      },
      {
        "name": "电子信息工程(卓越工程师班)",
        "zjScore": 656,
        "zjRank": 9597,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 630,
        "gzPhysicsRank": 4187
      },
      {
        "name": "材料类",
        "zjScore": 649,
        "zjRank": 13034,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 607,
        "gzPhysicsRank": 9355
      },
      {
        "name": "电气工程及其自动化(中外合作办学)",
        "zjScore": 649,
        "zjRank": 12845,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 610,
        "gzPhysicsRank": 8577
      },
      {
        "name": "土木工程(中外合作办学)",
        "zjScore": 633,
        "zjRank": 22848,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 576,
        "gzPhysicsRank": 19364
      },
      {
        "name": "环境工程(中外合作办学)",
        "zjScore": 637,
        "zjRank": 20069,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 579,
        "gzPhysicsRank": 18493
      },
      {
        "name": "电子信息类",
        "zjScore": 655,
        "zjRank": 10037,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 620,
        "gzPhysicsRank": 6152
      },
      {
        "name": "电子信息类(未来技术学院)",
        "zjScore": 655,
        "zjRank": 9828,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 620,
        "gzPhysicsRank": 6152
      }
    ]
  },
  {
    "name": "上海海洋大学",
    "region": "上海",
    "city": "上海",
    "type": "双一流",
    "tags": "双一流",
    "zj": 599,
    "zjRank": 54881,
    "gzHistory": 535,
    "gzHistoryRank": 8494,
    "gzPhysics": 537,
    "gzPhysicsRank": 37795,
    "majors": [
      {
        "name": "水产类",
        "zjScore": 603,
        "zjRank": 51158,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 539,
        "gzPhysicsRank": 36307
      },
      {
        "name": "海洋渔业科学与技术",
        "zjScore": 599,
        "zjRank": 54881,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 537,
        "gzPhysicsRank": 37795
      },
      {
        "name": "会计学",
        "zjScore": 624,
        "zjRank": 30276,
        "gzHistoryScore": 574,
        "gzHistoryRank": 3441,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "国际经济与贸易",
        "zjScore": 614,
        "zjRank": 39612,
        "gzHistoryScore": 565,
        "gzHistoryRank": 4277,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "工商管理",
        "zjScore": 614,
        "zjRank": 39748,
        "gzHistoryScore": 562,
        "gzHistoryRank": 4674,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "电气工程及其自动化",
        "zjScore": 622,
        "zjRank": 31696,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 587,
        "gzPhysicsRank": 15314
      },
      {
        "name": "计算机科学与技术",
        "zjScore": 623,
        "zjRank": 30856,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 586,
        "gzPhysicsRank": 15711
      },
      {
        "name": "日语",
        "zjScore": 606,
        "zjRank": 47831,
        "gzHistoryScore": 535,
        "gzHistoryRank": 8494,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      }
    ]
  },
  {
    "name": "上海财经大学",
    "region": "上海",
    "city": "上海",
    "type": "双一流",
    "tags": "211",
    "zj": 658,
    "zjRank": 8705,
    "gzHistory": 626,
    "gzHistoryRank": 521,
    "gzPhysics": 607,
    "gzPhysicsRank": 9351,
    "majors": [
      {
        "name": "会计学",
        "zjScore": 669,
        "zjRank": 4688,
        "gzHistoryScore": 636,
        "gzHistoryRank": 256,
        "gzPhysicsScore": 639,
        "gzPhysicsRank": 2875
      },
      {
        "name": "财务管理(智能化)",
        "zjScore": 666,
        "zjRank": 5713,
        "gzHistoryScore": 629,
        "gzHistoryRank": 417,
        "gzPhysicsScore": 634,
        "gzPhysicsRank": 3559
      },
      {
        "name": "会计学(ACCA方向)",
        "zjScore": 668,
        "zjRank": 5092,
        "gzHistoryScore": 636,
        "gzHistoryRank": 256,
        "gzPhysicsScore": 639,
        "gzPhysicsRank": 2875
      },
      {
        "name": "审计学",
        "zjScore": 663,
        "zjRank": 6704,
        "gzHistoryScore": 630,
        "gzHistoryRank": 392,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "金融学(金融学、数字与智能金融)",
        "zjScore": 663,
        "zjRank": 6774,
        "gzHistoryScore": 633,
        "gzHistoryRank": 308,
        "gzPhysicsScore": 639,
        "gzPhysicsRank": 2905
      },
      {
        "name": "金融学(双学士学位)",
        "zjScore": 672,
        "zjRank": 3806,
        "gzHistoryScore": 633,
        "gzHistoryRank": 308,
        "gzPhysicsScore": 639,
        "gzPhysicsRank": 2905
      },
      {
        "name": "保险学(智能精算与大数据)",
        "zjScore": 658,
        "zjRank": 8705,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 627,
        "gzPhysicsRank": 4823
      },
      {
        "name": "工商管理类",
        "zjScore": 659,
        "zjRank": 8409,
        "gzHistoryScore": 626,
        "gzHistoryRank": 521,
        "gzPhysicsScore": 621,
        "gzPhysicsRank": 6085
      },
      {
        "name": "经济学(经济学、数量经济、双学士学位)",
        "zjScore": 662,
        "zjRank": 7109,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 631,
        "gzPhysicsRank": 4044
      },
      {
        "name": "法学(双学士学位)",
        "zjScore": 663,
        "zjRank": 6832,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 632,
        "gzPhysicsRank": 3893
      },
      {
        "name": "财政学类",
        "zjScore": 663,
        "zjRank": 6833,
        "gzHistoryScore": 628,
        "gzHistoryRank": 445,
        "gzPhysicsScore": 630,
        "gzPhysicsRank": 4304
      },
      {
        "name": "公共管理类",
        "zjScore": 658,
        "zjRank": 8663,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 607,
        "gzPhysicsRank": 9351
      },
      {
        "name": "统计学类",
        "zjScore": 661,
        "zjRank": 7279,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 628,
        "gzPhysicsRank": 4557
      },
      {
        "name": "人工智能",
        "zjScore": 659,
        "zjRank": 8348,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 633,
        "gzPhysicsRank": 3764
      },
      {
        "name": "信息管理与信息系统",
        "zjScore": 660,
        "zjRank": 7742,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 627,
        "gzPhysicsRank": 4808
      },
      {
        "name": "数据科学与大数据技术",
        "zjScore": 659,
        "zjRank": 8216,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 621,
        "gzPhysicsRank": 6015
      },
      {
        "name": "数学类",
        "zjScore": 658,
        "zjRank": 8539,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 619,
        "gzPhysicsRank": 6526
      },
      {
        "name": "数字经济",
        "zjScore": 658,
        "zjRank": 8556,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 625,
        "gzPhysicsRank": 5163
      },
      {
        "name": "数据科学与大数据技术(前沿交叉)",
        "zjScore": 660,
        "zjRank": 7624,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 621,
        "gzPhysicsRank": 6015
      }
    ]
  },
  {
    "name": "东华大学",
    "region": "上海",
    "city": "上海",
    "type": "双一流",
    "tags": "211",
    "zj": 642,
    "zjRank": 16881,
    "gzHistory": 584,
    "gzHistoryRank": 2627,
    "gzPhysics": 584,
    "gzPhysicsRank": 16432,
    "majors": [
      {
        "name": "管理科学与工程类",
        "zjScore": 642,
        "zjRank": 16881,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 604,
        "gzPhysicsRank": 10023
      },
      {
        "name": "经济与贸易类",
        "zjScore": 646,
        "zjRank": 14452,
        "gzHistoryScore": 586,
        "gzHistoryRank": 2461,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "经济管理试验班",
        "zjScore": 648,
        "zjRank": 13623,
        "gzHistoryScore": 589,
        "gzHistoryRank": 2211,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "新闻传播学类",
        "zjScore": 647,
        "zjRank": 14239,
        "gzHistoryScore": 584,
        "gzHistoryRank": 2627,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "计算机类",
        "zjScore": 651,
        "zjRank": 11842,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 623,
        "gzPhysicsRank": 5672
      },
      {
        "name": "电子信息类",
        "zjScore": 649,
        "zjRank": 13051,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 615,
        "gzPhysicsRank": 7389
      },
      {
        "name": "数学类(智能科学方向)",
        "zjScore": 646,
        "zjRank": 14394,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 615,
        "gzPhysicsRank": 7309
      },
      {
        "name": "机械工程",
        "zjScore": 647,
        "zjRank": 13719,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 616,
        "gzPhysicsRank": 7048
      },
      {
        "name": "环境科学与工程类(环境方向)",
        "zjScore": 642,
        "zjRank": 16748,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 587,
        "gzPhysicsRank": 15631
      },
      {
        "name": "生物工程(生物医药方向)",
        "zjScore": 642,
        "zjRank": 16666,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 607,
        "gzPhysicsRank": 9396
      },
      {
        "name": "生物医学工程",
        "zjScore": 644,
        "zjRank": 15912,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 599,
        "gzPhysicsRank": 11453
      },
      {
        "name": "化学类",
        "zjScore": 644,
        "zjRank": 15906,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 594,
        "gzPhysicsRank": 13040
      },
      {
        "name": "功能材料",
        "zjScore": 646,
        "zjRank": 14513,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 609,
        "gzPhysicsRank": 8760
      },
      {
        "name": "材料类",
        "zjScore": 645,
        "zjRank": 15103,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 601,
        "gzPhysicsRank": 10927
      },
      {
        "name": "理科试验班(钱宝钧精英班)",
        "zjScore": 650,
        "zjRank": 12284,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 624,
        "gzPhysicsRank": 5365
      },
      {
        "name": "服装设计与工程(双学位)",
        "zjScore": 646,
        "zjRank": 14705,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 584,
        "gzPhysicsRank": 16432
      }
    ]
  },
  {
    "name": "华东师范大学",
    "region": "上海",
    "city": "上海",
    "type": "双一流",
    "tags": "985/211",
    "zj": 660,
    "zjRank": 7653,
    "gzHistory": 617,
    "gzHistoryRank": 826,
    "gzPhysics": 639,
    "gzPhysicsRank": 2903,
    "majors": [
      {
        "name": "汉语言文学",
        "zjScore": 666,
        "zjRank": 5589,
        "gzHistoryScore": 636,
        "gzHistoryRank": 261,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "金融学类",
        "zjScore": 660,
        "zjRank": 7653,
        "gzHistoryScore": 617,
        "gzHistoryRank": 826,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "工商管理类",
        "zjScore": 661,
        "zjRank": 7578,
        "gzHistoryScore": 620,
        "gzHistoryRank": 693,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "人力资源管理(双学位)",
        "zjScore": 661,
        "zjRank": 7432,
        "gzHistoryScore": 620,
        "gzHistoryRank": 729,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "心理学(双学位)",
        "zjScore": 664,
        "zjRank": 6279,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 651,
        "gzPhysicsRank": 1515
      },
      {
        "name": "数学与应用数学",
        "zjScore": 665,
        "zjRank": 5798,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 640,
        "gzPhysicsRank": 2757
      },
      {
        "name": "统计学类",
        "zjScore": 663,
        "zjRank": 6537,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 644,
        "gzPhysicsRank": 2340
      },
      {
        "name": "统计学(双学位)",
        "zjScore": 668,
        "zjRank": 4911,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 650,
        "gzPhysicsRank": 1595
      },
      {
        "name": "物理学",
        "zjScore": 664,
        "zjRank": 6362,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 639,
        "gzPhysicsRank": 2903
      },
      {
        "name": "通信工程",
        "zjScore": 664,
        "zjRank": 6275,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 643,
        "gzPhysicsRank": 2366
      },
      {
        "name": "微电子科学与工程",
        "zjScore": 665,
        "zjRank": 5899,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 644,
        "gzPhysicsRank": 2267
      },
      {
        "name": "计算机科学与技术",
        "zjScore": 664,
        "zjRank": 6230,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 649,
        "gzPhysicsRank": 1691
      },
      {
        "name": "软件工程",
        "zjScore": 664,
        "zjRank": 6336,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 650,
        "gzPhysicsRank": 1604
      },
      {
        "name": "数据科学与大数据技术",
        "zjScore": 665,
        "zjRank": 5898,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 644,
        "gzPhysicsRank": 2272
      }
    ]
  },
  {
    "name": "华东理工大学",
    "region": "上海",
    "city": "上海",
    "type": "双一流",
    "tags": "211",
    "zj": 641,
    "zjRank": 17644,
    "gzHistory": 517,
    "gzHistoryRank": 12124,
    "gzPhysics": 617,
    "gzPhysicsRank": 6925,
    "majors": [
      {
        "name": "工科试验班(智能与机器人)",
        "zjScore": 656,
        "zjRank": 9589,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 617,
        "gzPhysicsRank": 6925
      },
      {
        "name": "电子信息类",
        "zjScore": 654,
        "zjRank": 10411,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 634,
        "gzPhysicsRank": 3570
      },
      {
        "name": "计算机类",
        "zjScore": 657,
        "zjRank": 9004,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 634,
        "gzPhysicsRank": 3691
      },
      {
        "name": "计算机科学与技术(双学士学位项目)",
        "zjScore": 660,
        "zjRank": 7776,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 630,
        "gzPhysicsRank": 4257
      },
      {
        "name": "机械类(机械智能化实验班)",
        "zjScore": 651,
        "zjRank": 11974,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 626,
        "gzPhysicsRank": 5002
      },
      {
        "name": "数学类",
        "zjScore": 652,
        "zjRank": 11283,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 617,
        "gzPhysicsRank": 6854
      },
      {
        "name": "工科试验班(生物医药)",
        "zjScore": 644,
        "zjRank": 15780,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 617,
        "gzPhysicsRank": 6925
      },
      {
        "name": "工科试验班(智慧化工)",
        "zjScore": 645,
        "zjRank": 15057,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 617,
        "gzPhysicsRank": 6925
      },
      {
        "name": "化学类(新工科化学实验班)",
        "zjScore": 647,
        "zjRank": 13974,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 617,
        "gzPhysicsRank": 6923
      },
      {
        "name": "化学类(智创化学实验班)",
        "zjScore": 645,
        "zjRank": 15085,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 617,
        "gzPhysicsRank": 6923
      },
      {
        "name": "应用化学(双学士学位项目)",
        "zjScore": 652,
        "zjRank": 11462,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 621,
        "gzPhysicsRank": 6051
      },
      {
        "name": "风景园林(未来人居环境方向)",
        "zjScore": 641,
        "zjRank": 17644,
        "gzHistoryScore": 517,
        "gzHistoryRank": 12124,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      }
    ]
  },
  {
    "name": "同济大学",
    "region": "上海",
    "city": "上海",
    "type": "双一流",
    "tags": "985/211",
    "zj": 663,
    "zjRank": 6745,
    "gzHistory": 631,
    "gzHistoryRank": 383,
    "gzPhysics": 618,
    "gzPhysicsRank": 6563,
    "majors": [
      {
        "name": "工科试验班(国豪精英班)",
        "zjScore": 678,
        "zjRank": 2448,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 618,
        "gzPhysicsRank": 6563
      },
      {
        "name": "工科试验班(卓越计划班)",
        "zjScore": 673,
        "zjRank": 3404,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 618,
        "gzPhysicsRank": 6563
      },
      {
        "name": "工科试验班(机器人与智能化制造类)",
        "zjScore": 670,
        "zjRank": 4401,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 618,
        "gzPhysicsRank": 6563
      },
      {
        "name": "工科试验班(计算机与电子类)",
        "zjScore": 672,
        "zjRank": 3830,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 618,
        "gzPhysicsRank": 6563
      },
      {
        "name": "医学试验班",
        "zjScore": 665,
        "zjRank": 5928,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 647,
        "gzPhysicsRank": 1928
      },
      {
        "name": "临床医学(5+3一体化)",
        "zjScore": 669,
        "zjRank": 4554,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 654,
        "gzPhysicsRank": 1336
      },
      {
        "name": "人工智能(拔尖班)",
        "zjScore": 677,
        "zjRank": 2620,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 664,
        "gzPhysicsRank": 668
      },
      {
        "name": "人文科学试验班",
        "zjScore": 663,
        "zjRank": 6745,
        "gzHistoryScore": 631,
        "gzHistoryRank": 383,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "机械类(中外合作办学)",
        "zjScore": 666,
        "zjRank": 5471,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 645,
        "gzPhysicsRank": 2129
      },
      {
        "name": "理科试验班(数理化拔尖基地)",
        "zjScore": 669,
        "zjRank": 4730,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 654,
        "gzPhysicsRank": 1316
      },
      {
        "name": "会计学",
        "zjScore": 671,
        "zjRank": 4027,
        "gzHistoryScore": 633,
        "gzHistoryRank": 314,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      }
    ]
  },
  {
    "name": "复旦大学",
    "region": "上海",
    "city": "上海",
    "type": "双一流",
    "tags": "985/211",
    "zj": 691,
    "zjRank": 511,
    "gzHistory": 656,
    "gzHistoryRank": 55,
    "gzPhysics": 671,
    "gzPhysicsRank": 367,
    "majors": [
      {
        "name": "人文科学试验班",
        "zjScore": 691,
        "zjRank": 511,
        "gzHistoryScore": 657,
        "gzHistoryRank": 52,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "经济学类",
        "zjScore": 692,
        "zjRank": 441,
        "gzHistoryScore": 656,
        "gzHistoryRank": 55,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "工科试验班(相辉学堂香农计划)",
        "zjScore": 698,
        "zjRank": 159,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 671,
        "gzPhysicsRank": 367
      },
      {
        "name": "工科试验班(具身智能机器人班)",
        "zjScore": 694,
        "zjRank": 292,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 671,
        "gzPhysicsRank": 367
      },
      {
        "name": "工科试验班(未来信息领军人才班)",
        "zjScore": 696,
        "zjRank": 214,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 671,
        "gzPhysicsRank": 367
      }
    ]
  },
  {
    "name": "复旦大学医学院",
    "region": "上海",
    "city": "上海",
    "type": "双一流",
    "tags": "985/211",
    "zj": 680,
    "zjRank": 1870,
    "gzHistory": null,
    "gzHistoryRank": null,
    "gzPhysics": 678,
    "gzPhysicsRank": 208,
    "majors": [
      {
        "name": "临床医学(八年制正谊明道班)",
        "zjScore": 694,
        "zjRank": 330,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 678,
        "gzPhysicsRank": 208
      },
      {
        "name": "临床医学",
        "zjScore": 680,
        "zjRank": 1870,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 678,
        "gzPhysicsRank": 208
      }
    ]
  },
  {
    "name": "海军军医大学",
    "region": "上海",
    "city": "上海",
    "type": "双一流",
    "tags": "211/双一流",
    "zj": 628,
    "zjRank": 26844,
    "gzHistory": null,
    "gzHistoryRank": null,
    "gzPhysics": 582,
    "gzPhysicsRank": 17221,
    "majors": [
      {
        "name": "临床医学",
        "zjScore": 639,
        "zjRank": 18781,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 611,
        "gzPhysicsRank": 8284
      },
      {
        "name": "麻醉学",
        "zjScore": 646,
        "zjRank": 14510,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 603,
        "gzPhysicsRank": 10450
      },
      {
        "name": "医学影像学",
        "zjScore": 648,
        "zjRank": 13267,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 617,
        "gzPhysicsRank": 6910
      },
      {
        "name": "中医学",
        "zjScore": 640,
        "zjRank": 17940,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 617,
        "gzPhysicsRank": 6814
      },
      {
        "name": "药学",
        "zjScore": 636,
        "zjRank": 20617,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 600,
        "gzPhysicsRank": 11337
      },
      {
        "name": "中药学",
        "zjScore": 630,
        "zjRank": 24990,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 594,
        "gzPhysicsRank": 13006
      },
      {
        "name": "生物技术",
        "zjScore": 639,
        "zjRank": 18957,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 595,
        "gzPhysicsRank": 12783
      },
      {
        "name": "护理学",
        "zjScore": 628,
        "zjRank": 26844,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 582,
        "gzPhysicsRank": 17221
      }
    ]
  },
  {
    "name": "上海健康医学院",
    "region": "上海",
    "city": "上海",
    "type": "普通本科",
    "tags": "",
    "zj": 537,
    "zjRank": 132200,
    "gzHistory": null,
    "gzHistoryRank": null,
    "gzPhysics": 474,
    "gzPhysicsRank": 82567,
    "majors": [
      {
        "name": "护理学",
        "zjScore": 538,
        "zjRank": 130686,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 488,
        "gzPhysicsRank": 70065
      },
      {
        "name": "助产学",
        "zjScore": 537,
        "zjRank": 132200,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 474,
        "gzPhysicsRank": 82567
      },
      {
        "name": "口腔医学技术",
        "zjScore": 554,
        "zjRank": 110308,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 496,
        "gzPhysicsRank": 64537
      },
      {
        "name": "医学影像技术",
        "zjScore": 551,
        "zjRank": 113581,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 501,
        "gzPhysicsRank": 60318
      },
      {
        "name": "药学",
        "zjScore": 543,
        "zjRank": 124132,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 488,
        "gzPhysicsRank": 70759
      }
    ]
  },
  {
    "name": "上海商学院",
    "region": "上海",
    "city": "上海",
    "type": "普通本科",
    "tags": "",
    "zj": 556,
    "zjRank": 107366,
    "gzHistory": 510,
    "gzHistoryRank": 13764,
    "gzPhysics": 487,
    "gzPhysicsRank": 71473,
    "majors": [
      {
        "name": "商务经济学",
        "zjScore": 591,
        "zjRank": 64950,
        "gzHistoryScore": 521,
        "gzHistoryRank": 11098,
        "gzPhysicsScore": 509,
        "gzPhysicsRank": 54772
      },
      {
        "name": "金融学",
        "zjScore": 594,
        "zjRank": 61103,
        "gzHistoryScore": 528,
        "gzHistoryRank": 9689,
        "gzPhysicsScore": 518,
        "gzPhysicsRank": 49043
      },
      {
        "name": "食品质量与安全",
        "zjScore": 556,
        "zjRank": 107366,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 490,
        "gzPhysicsRank": 69102
      },
      {
        "name": "财务管理",
        "zjScore": 598,
        "zjRank": 56239,
        "gzHistoryScore": 534,
        "gzHistoryRank": 8571,
        "gzPhysicsScore": 529,
        "gzPhysicsRank": 42310
      },
      {
        "name": "电子商务(中外合作办学)",
        "zjScore": 570,
        "zjRank": 90655,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 493,
        "gzPhysicsRank": 66640
      },
      {
        "name": "酒店管理(中外合作办学)",
        "zjScore": 557,
        "zjRank": 107226,
        "gzHistoryScore": 510,
        "gzHistoryRank": 13764,
        "gzPhysicsScore": 487,
        "gzPhysicsRank": 71473
      }
    ]
  },
  {
    "name": "上海对外经贸大学",
    "region": "上海",
    "city": "上海",
    "type": "普通本科",
    "tags": "",
    "zj": 614,
    "zjRank": 39400,
    "gzHistory": 522,
    "gzHistoryRank": 10911,
    "gzPhysics": 528,
    "gzPhysicsRank": 42524,
    "majors": [
      {
        "name": "国际经济与贸易(数据科学与大数据技术双学士学位)",
        "zjScore": 644,
        "zjRank": 15638,
        "gzHistoryScore": 584,
        "gzHistoryRank": 2611,
        "gzPhysicsScore": 580,
        "gzPhysicsRank": 18139
      },
      {
        "name": "国际经济与贸易",
        "zjScore": 638,
        "zjRank": 19690,
        "gzHistoryScore": 584,
        "gzHistoryRank": 2611,
        "gzPhysicsScore": 580,
        "gzPhysicsRank": 18139
      },
      {
        "name": "经济学(国际投资方向)",
        "zjScore": 639,
        "zjRank": 18783,
        "gzHistoryScore": 579,
        "gzHistoryRank": 2953,
        "gzPhysicsScore": 577,
        "gzPhysicsRank": 18951
      },
      {
        "name": "电子商务",
        "zjScore": 633,
        "zjRank": 23405,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 563,
        "gzPhysicsRank": 24646
      },
      {
        "name": "物流管理(中外合作办学)(中澳合作)",
        "zjScore": 619,
        "zjRank": 34902,
        "gzHistoryScore": 522,
        "gzHistoryRank": 10911,
        "gzPhysicsScore": 533,
        "gzPhysicsRank": 39976
      },
      {
        "name": "国际商务(中外合作办学)(中澳合作)",
        "zjScore": 627,
        "zjRank": 28070,
        "gzHistoryScore": 543,
        "gzHistoryRank": 7164,
        "gzPhysicsScore": 545,
        "gzPhysicsRank": 33354
      },
      {
        "name": "国际经济发展合作",
        "zjScore": 638,
        "zjRank": 19882,
        "gzHistoryScore": 575,
        "gzHistoryRank": 3329,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "数字经济",
        "zjScore": 621,
        "zjRank": 32351,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 560,
        "gzPhysicsRank": 26170
      },
      {
        "name": "英语",
        "zjScore": 634,
        "zjRank": 22522,
        "gzHistoryScore": 533,
        "gzHistoryRank": 8779,
        "gzPhysicsScore": 528,
        "gzPhysicsRank": 42524
      },
      {
        "name": "商务英语",
        "zjScore": 635,
        "zjRank": 21940,
        "gzHistoryScore": 571,
        "gzHistoryRank": 3686,
        "gzPhysicsScore": 570,
        "gzPhysicsRank": 21953
      },
      {
        "name": "英语(中外合作办学)(中英合作)",
        "zjScore": 614,
        "zjRank": 39400,
        "gzHistoryScore": 533,
        "gzHistoryRank": 8779,
        "gzPhysicsScore": 528,
        "gzPhysicsRank": 42524
      },
      {
        "name": "法语(商务法语方向)",
        "zjScore": 631,
        "zjRank": 24892,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 560,
        "gzPhysicsRank": 26298
      },
      {
        "name": "金融学(应用统计学双学士学位)",
        "zjScore": 641,
        "zjRank": 17631,
        "gzHistoryScore": 580,
        "gzHistoryRank": 2884,
        "gzPhysicsScore": 564,
        "gzPhysicsRank": 24304
      },
      {
        "name": "金融学",
        "zjScore": 639,
        "zjRank": 19159,
        "gzHistoryScore": 580,
        "gzHistoryRank": 2884,
        "gzPhysicsScore": 564,
        "gzPhysicsRank": 24304
      },
      {
        "name": "金融学(中外合作办学)(中加合作)",
        "zjScore": 632,
        "zjRank": 23969,
        "gzHistoryScore": 580,
        "gzHistoryRank": 2884,
        "gzPhysicsScore": 564,
        "gzPhysicsRank": 24304
      },
      {
        "name": "财务管理",
        "zjScore": 642,
        "zjRank": 16837,
        "gzHistoryScore": 569,
        "gzHistoryRank": 3828,
        "gzPhysicsScore": 584,
        "gzPhysicsRank": 16631
      },
      {
        "name": "财务管理(中外合作办学)(中加合作)",
        "zjScore": 636,
        "zjRank": 21067,
        "gzHistoryScore": 569,
        "gzHistoryRank": 3828,
        "gzPhysicsScore": 584,
        "gzPhysicsRank": 16631
      },
      {
        "name": "资产评估",
        "zjScore": 635,
        "zjRank": 21469,
        "gzHistoryScore": 570,
        "gzHistoryRank": 3730,
        "gzPhysicsScore": 560,
        "gzPhysicsRank": 25998
      },
      {
        "name": "法学(国际经济法方向)",
        "zjScore": 646,
        "zjRank": 14829,
        "gzHistoryScore": 587,
        "gzHistoryRank": 2405,
        "gzPhysicsScore": 592,
        "gzPhysicsRank": 13908
      },
      {
        "name": "会计学(国际会计方向)",
        "zjScore": 646,
        "zjRank": 14460,
        "gzHistoryScore": 586,
        "gzHistoryRank": 2441,
        "gzPhysicsScore": 593,
        "gzPhysicsRank": 13407
      },
      {
        "name": "数据科学与大数据技术",
        "zjScore": 635,
        "zjRank": 21324,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 578,
        "gzPhysicsRank": 18693
      },
      {
        "name": "人工智能",
        "zjScore": 628,
        "zjRank": 26950,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 579,
        "gzPhysicsRank": 18281
      },
      {
        "name": "数据科学",
        "zjScore": 621,
        "zjRank": 32619,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 554,
        "gzPhysicsRank": 28991
      },
      {
        "name": "国际经贸规则",
        "zjScore": 641,
        "zjRank": 17759,
        "gzHistoryScore": 581,
        "gzHistoryRank": 2786,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "国际政治",
        "zjScore": 628,
        "zjRank": 26990,
        "gzHistoryScore": 553,
        "gzHistoryRank": 5739,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      }
    ]
  },
  {
    "name": "上海工程技术大学",
    "region": "上海",
    "city": "上海",
    "type": "普通本科",
    "tags": "",
    "zj": 590,
    "zjRank": 65431,
    "gzHistory": null,
    "gzHistoryRank": null,
    "gzPhysics": 508,
    "gzPhysicsRank": 55748,
    "majors": [
      {
        "name": "机械工程",
        "zjScore": 609,
        "zjRank": 44727,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 556,
        "gzPhysicsRank": 28020
      },
      {
        "name": "智能制造工程",
        "zjScore": 612,
        "zjRank": 40910,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 555,
        "gzPhysicsRank": 28613
      },
      {
        "name": "机器人工程",
        "zjScore": 611,
        "zjRank": 41871,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 546,
        "gzPhysicsRank": 32983
      },
      {
        "name": "车辆工程",
        "zjScore": 604,
        "zjRank": 49293,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 549,
        "gzPhysicsRank": 31306
      },
      {
        "name": "电子信息类",
        "zjScore": 613,
        "zjRank": 40042,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 547,
        "gzPhysicsRank": 32455
      },
      {
        "name": "电子信息工程",
        "zjScore": 612,
        "zjRank": 41393,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 559,
        "gzPhysicsRank": 26567
      },
      {
        "name": "信息管理与信息系统",
        "zjScore": 611,
        "zjRank": 42058,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 538,
        "gzPhysicsRank": 36794
      },
      {
        "name": "药物化学",
        "zjScore": 594,
        "zjRank": 61271,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 508,
        "gzPhysicsRank": 55748
      },
      {
        "name": "电子封装技术",
        "zjScore": 601,
        "zjRank": 53045,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 558,
        "gzPhysicsRank": 26785
      },
      {
        "name": "材料成型及控制工程",
        "zjScore": 599,
        "zjRank": 55700,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 521,
        "gzPhysicsRank": 47092
      },
      {
        "name": "飞行器制造工程",
        "zjScore": 600,
        "zjRank": 53809,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 546,
        "gzPhysicsRank": 32524
      },
      {
        "name": "低空技术与工程",
        "zjScore": 604,
        "zjRank": 49281,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 553,
        "gzPhysicsRank": 29495
      },
      {
        "name": "车辆工程(城市轨道交通车辆)",
        "zjScore": 596,
        "zjRank": 58272,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 549,
        "gzPhysicsRank": 31306
      },
      {
        "name": "轨道交通信号与控制",
        "zjScore": 594,
        "zjRank": 60697,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 561,
        "gzPhysicsRank": 25692
      },
      {
        "name": "交通运输",
        "zjScore": 590,
        "zjRank": 65431,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 542,
        "gzPhysicsRank": 34690
      },
      {
        "name": "铁道工程",
        "zjScore": 590,
        "zjRank": 65682,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 537,
        "gzPhysicsRank": 37649
      }
    ]
  },
  {
    "name": "上海师范大学",
    "region": "上海",
    "city": "上海",
    "type": "普通本科",
    "tags": "",
    "zj": 564,
    "zjRank": 97254,
    "gzHistory": null,
    "gzHistoryRank": null,
    "gzPhysics": 460,
    "gzPhysicsRank": 95093,
    "majors": [
      {
        "name": "物理学(师范)",
        "zjScore": 603,
        "zjRank": 50509,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 558,
        "gzPhysicsRank": 27105
      },
      {
        "name": "生物科学",
        "zjScore": 583,
        "zjRank": 73657,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 528,
        "gzPhysicsRank": 42903
      },
      {
        "name": "园艺",
        "zjScore": 572,
        "zjRank": 87947,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 487,
        "gzPhysicsRank": 71058
      },
      {
        "name": "电子信息类",
        "zjScore": 619,
        "zjRank": 34382,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 561,
        "gzPhysicsRank": 25652
      },
      {
        "name": "土木工程(智能建造方向)",
        "zjScore": 577,
        "zjRank": 80931,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 460,
        "gzPhysicsRank": 95093
      },
      {
        "name": "机器人工程(建筑与海洋装备方向)",
        "zjScore": 612,
        "zjRank": 41760,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 553,
        "gzPhysicsRank": 29322
      },
      {
        "name": "金融学",
        "zjScore": 594,
        "zjRank": 60637,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 541,
        "gzPhysicsRank": 35305
      },
      {
        "name": "土木工程(中外合作办学)",
        "zjScore": 564,
        "zjRank": 97254,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 460,
        "gzPhysicsRank": 95093
      }
    ]
  },
  {
    "name": "上海应用技术大学",
    "region": "上海",
    "city": "上海",
    "type": "普通本科",
    "tags": "",
    "zj": 592,
    "zjRank": 63196,
    "gzHistory": 505,
    "gzHistoryRank": 15019,
    "gzPhysics": 509,
    "gzPhysicsRank": 55015,
    "majors": [
      {
        "name": "材料科学与工程(卓越工程师计划试点班)",
        "zjScore": 599,
        "zjRank": 54805,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 532,
        "gzPhysicsRank": 40600
      },
      {
        "name": "复合材料与工程",
        "zjScore": 596,
        "zjRank": 58255,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 519,
        "gzPhysicsRank": 48514
      },
      {
        "name": "机械设计制造及其自动化(卓越工程师计划试点班)",
        "zjScore": 608,
        "zjRank": 45349,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 560,
        "gzPhysicsRank": 26318
      },
      {
        "name": "智能制造工程",
        "zjScore": 604,
        "zjRank": 50098,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 546,
        "gzPhysicsRank": 32785
      },
      {
        "name": "电气工程及其自动化(卓越工程师计划试点班)",
        "zjScore": 617,
        "zjRank": 36138,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 574,
        "gzPhysicsRank": 20280
      },
      {
        "name": "电子信息工程",
        "zjScore": 606,
        "zjRank": 47716,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 565,
        "gzPhysicsRank": 23891
      },
      {
        "name": "集成电路设计与集成系统",
        "zjScore": 605,
        "zjRank": 48455,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 557,
        "gzPhysicsRank": 27563
      },
      {
        "name": "软件工程(卓越工程师计划试点班)",
        "zjScore": 604,
        "zjRank": 49239,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 561,
        "gzPhysicsRank": 25840
      },
      {
        "name": "人工智能",
        "zjScore": 604,
        "zjRank": 49507,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 559,
        "gzPhysicsRank": 26393
      },
      {
        "name": "风景园林",
        "zjScore": 597,
        "zjRank": 57432,
        "gzHistoryScore": 505,
        "gzHistoryRank": 15019,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "应用化学",
        "zjScore": 596,
        "zjRank": 58390,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 509,
        "gzPhysicsRank": 55015
      },
      {
        "name": "制药工程",
        "zjScore": 592,
        "zjRank": 63196,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 515,
        "gzPhysicsRank": 51075
      },
      {
        "name": "香料香精技术与工程",
        "zjScore": 611,
        "zjRank": 42027,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 569,
        "gzPhysicsRank": 22325
      },
      {
        "name": "化妆品技术与工程",
        "zjScore": 605,
        "zjRank": 48509,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 547,
        "gzPhysicsRank": 32414
      },
      {
        "name": "英语",
        "zjScore": 597,
        "zjRank": 57888,
        "gzHistoryScore": 537,
        "gzHistoryRank": 8098,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "数学与应用数学",
        "zjScore": 597,
        "zjRank": 57180,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 533,
        "gzPhysicsRank": 39666
      }
    ]
  },
  {
    "name": "上海政法学院",
    "region": "上海",
    "city": "上海",
    "type": "普通本科",
    "tags": "",
    "zj": 599,
    "zjRank": 55820,
    "gzHistory": 540,
    "gzHistoryRank": 7626,
    "gzPhysics": 518,
    "gzPhysicsRank": 49045,
    "majors": [
      {
        "name": "法学(卓越法律人才培养创新班)",
        "zjScore": 644,
        "zjRank": 15889,
        "gzHistoryScore": 583,
        "gzHistoryRank": 2702,
        "gzPhysicsScore": 583,
        "gzPhysicsRank": 16788
      },
      {
        "name": "法学(涉外卓越法律人才培养创新班)",
        "zjScore": 643,
        "zjRank": 16555,
        "gzHistoryScore": 583,
        "gzHistoryRank": 2702,
        "gzPhysicsScore": 583,
        "gzPhysicsRank": 16788
      },
      {
        "name": "法学(涉外卓越律师人才培养试点班)",
        "zjScore": 641,
        "zjRank": 17363,
        "gzHistoryScore": 583,
        "gzHistoryRank": 2702,
        "gzPhysicsScore": 583,
        "gzPhysicsRank": 16788
      },
      {
        "name": "法学(刑事司法方向)",
        "zjScore": 640,
        "zjRank": 18493,
        "gzHistoryScore": 583,
        "gzHistoryRank": 2702,
        "gzPhysicsScore": 583,
        "gzPhysicsRank": 16788
      },
      {
        "name": "法学(民商法方向)",
        "zjScore": 641,
        "zjRank": 17802,
        "gzHistoryScore": 583,
        "gzHistoryRank": 2702,
        "gzPhysicsScore": 583,
        "gzPhysicsRank": 16788
      },
      {
        "name": "法学(国际经济法方向)",
        "zjScore": 639,
        "zjRank": 19114,
        "gzHistoryScore": 583,
        "gzHistoryRank": 2702,
        "gzPhysicsScore": 583,
        "gzPhysicsRank": 16788
      },
      {
        "name": "法学(人工智能法学方向)",
        "zjScore": 640,
        "zjRank": 18243,
        "gzHistoryScore": 583,
        "gzHistoryRank": 2702,
        "gzPhysicsScore": 583,
        "gzPhysicsRank": 16788
      },
      {
        "name": "法学(金融法方向)",
        "zjScore": 639,
        "zjRank": 19167,
        "gzHistoryScore": 583,
        "gzHistoryRank": 2702,
        "gzPhysicsScore": 583,
        "gzPhysicsRank": 16788
      },
      {
        "name": "知识产权",
        "zjScore": 638,
        "zjRank": 19511,
        "gzHistoryScore": 581,
        "gzHistoryRank": 2832,
        "gzPhysicsScore": 581,
        "gzPhysicsRank": 17551
      },
      {
        "name": "审计学",
        "zjScore": 633,
        "zjRank": 23396,
        "gzHistoryScore": 575,
        "gzHistoryRank": 3279,
        "gzPhysicsScore": 570,
        "gzPhysicsRank": 21999
      },
      {
        "name": "应用心理学",
        "zjScore": 609,
        "zjRank": 44766,
        "gzHistoryScore": 544,
        "gzHistoryRank": 6948,
        "gzPhysicsScore": 518,
        "gzPhysicsRank": 49045
      },
      {
        "name": "英语",
        "zjScore": 617,
        "zjRank": 36170,
        "gzHistoryScore": 559,
        "gzHistoryRank": 4962,
        "gzPhysicsScore": 546,
        "gzPhysicsRank": 32720
      },
      {
        "name": "俄语",
        "zjScore": 599,
        "zjRank": 55820,
        "gzHistoryScore": 540,
        "gzHistoryRank": 7626,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "汉语国际教育",
        "zjScore": 612,
        "zjRank": 41737,
        "gzHistoryScore": 551,
        "gzHistoryRank": 6082,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "网络与新媒体",
        "zjScore": 614,
        "zjRank": 39309,
        "gzHistoryScore": 562,
        "gzHistoryRank": 4641,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      }
    ]
  },
  {
    "name": "上海海事大学",
    "region": "上海",
    "city": "上海",
    "type": "普通本科",
    "tags": "",
    "zj": 607,
    "zjRank": 46228,
    "gzHistory": 556,
    "gzHistoryRank": 5382,
    "gzPhysics": 542,
    "gzPhysicsRank": 34591,
    "majors": [
      {
        "name": "能源与动力工程",
        "zjScore": 624,
        "zjRank": 30252,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 568,
        "gzPhysicsRank": 22836
      },
      {
        "name": "交通运输",
        "zjScore": 617,
        "zjRank": 36386,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 578,
        "gzPhysicsRank": 18857
      },
      {
        "name": "交通工程",
        "zjScore": 611,
        "zjRank": 42073,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 560,
        "gzPhysicsRank": 26225
      },
      {
        "name": "交通管理(国航)",
        "zjScore": 638,
        "zjRank": 19855,
        "gzHistoryScore": 578,
        "gzHistoryRank": 3083,
        "gzPhysicsScore": 585,
        "gzPhysicsRank": 16154
      },
      {
        "name": "会计学",
        "zjScore": 627,
        "zjRank": 27609,
        "gzHistoryScore": 579,
        "gzHistoryRank": 3022,
        "gzPhysicsScore": 566,
        "gzPhysicsRank": 23420
      },
      {
        "name": "大数据管理与应用",
        "zjScore": 612,
        "zjRank": 40887,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 556,
        "gzPhysicsRank": 27840
      },
      {
        "name": "机械设计制造及其自动化",
        "zjScore": 620,
        "zjRank": 33687,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 570,
        "gzPhysicsRank": 21702
      },
      {
        "name": "机械电子工程",
        "zjScore": 619,
        "zjRank": 34297,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 563,
        "gzPhysicsRank": 24869
      },
      {
        "name": "电气工程及其自动化",
        "zjScore": 621,
        "zjRank": 32639,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 578,
        "gzPhysicsRank": 18597
      },
      {
        "name": "自动化",
        "zjScore": 621,
        "zjRank": 32624,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 572,
        "gzPhysicsRank": 21112
      },
      {
        "name": "测控技术与仪器",
        "zjScore": 613,
        "zjRank": 40263,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 566,
        "gzPhysicsRank": 23432
      },
      {
        "name": "计算机科学与技术",
        "zjScore": 626,
        "zjRank": 28506,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 578,
        "gzPhysicsRank": 18654
      },
      {
        "name": "网络工程",
        "zjScore": 622,
        "zjRank": 31651,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 565,
        "gzPhysicsRank": 24125
      },
      {
        "name": "人工智能",
        "zjScore": 622,
        "zjRank": 31660,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 567,
        "gzPhysicsRank": 23010
      },
      {
        "name": "电子信息工程",
        "zjScore": 625,
        "zjRank": 29191,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 574,
        "gzPhysicsRank": 20063
      },
      {
        "name": "通信工程",
        "zjScore": 621,
        "zjRank": 32484,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 565,
        "gzPhysicsRank": 23994
      },
      {
        "name": "数学类",
        "zjScore": 614,
        "zjRank": 38823,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 542,
        "gzPhysicsRank": 34591
      },
      {
        "name": "思想政治教育",
        "zjScore": 615,
        "zjRank": 38743,
        "gzHistoryScore": 556,
        "gzHistoryRank": 5382,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "材料科学与工程",
        "zjScore": 607,
        "zjRank": 46228,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 545,
        "gzPhysicsRank": 33375
      },
      {
        "name": "法学(海商法)",
        "zjScore": 642,
        "zjRank": 17127,
        "gzHistoryScore": 584,
        "gzHistoryRank": 2551,
        "gzPhysicsScore": 587,
        "gzPhysicsRank": 15412
      }
    ]
  },
  {
    "name": "上海海关学院",
    "region": "上海",
    "city": "上海",
    "type": "普通本科",
    "tags": "",
    "zj": 625,
    "zjRank": 29071,
    "gzHistory": null,
    "gzHistoryRank": null,
    "gzPhysics": 570,
    "gzPhysicsRank": 21976,
    "majors": [
      {
        "name": "数据科学与大数据技术",
        "zjScore": 625,
        "zjRank": 29071,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 570,
        "gzPhysicsRank": 21976
      }
    ]
  },
  {
    "name": "上海理工大学",
    "region": "上海",
    "city": "上海",
    "type": "普通本科",
    "tags": "",
    "zj": 621,
    "zjRank": 33183,
    "gzHistory": 542,
    "gzHistoryRank": 7288,
    "gzPhysics": 566,
    "gzPhysicsRank": 23428,
    "majors": [
      {
        "name": "工科试验班(智能化制造类)",
        "zjScore": 626,
        "zjRank": 28359,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 571,
        "gzPhysicsRank": 21565
      },
      {
        "name": "工科试验班(电子与信息类)",
        "zjScore": 636,
        "zjRank": 20936,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 571,
        "gzPhysicsRank": 21565
      },
      {
        "name": "理科试验班",
        "zjScore": 633,
        "zjRank": 23432,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 566,
        "gzPhysicsRank": 23428
      },
      {
        "name": "经济管理试验班",
        "zjScore": 632,
        "zjRank": 23792,
        "gzHistoryScore": 551,
        "gzHistoryRank": 6060,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "新闻传播学类",
        "zjScore": 627,
        "zjRank": 27727,
        "gzHistoryScore": 551,
        "gzHistoryRank": 6026,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "英语",
        "zjScore": 621,
        "zjRank": 33183,
        "gzHistoryScore": 542,
        "gzHistoryRank": 7288,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "机械设计制造及其自动化(中外合作办学)(中德合作)",
        "zjScore": 627,
        "zjRank": 27684,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 571,
        "gzPhysicsRank": 21470
      }
    ]
  },
  {
    "name": "上海电力大学",
    "region": "上海",
    "city": "上海",
    "type": "普通本科",
    "tags": "",
    "zj": 615,
    "zjRank": 38016,
    "gzHistory": null,
    "gzHistoryRank": null,
    "gzPhysics": 564,
    "gzPhysicsRank": 24316,
    "majors": [
      {
        "name": "能源与动力工程",
        "zjScore": 637,
        "zjRank": 20386,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 604,
        "gzPhysicsRank": 10158
      },
      {
        "name": "机械设计制造及其自动化",
        "zjScore": 634,
        "zjRank": 21987,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 597,
        "gzPhysicsRank": 12351
      },
      {
        "name": "新能源科学与工程",
        "zjScore": 636,
        "zjRank": 21122,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 596,
        "gzPhysicsRank": 12477
      },
      {
        "name": "核工程与核技术",
        "zjScore": 632,
        "zjRank": 23895,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 598,
        "gzPhysicsRank": 11999
      },
      {
        "name": "新能源材料与器件",
        "zjScore": 624,
        "zjRank": 29996,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 587,
        "gzPhysicsRank": 15300
      },
      {
        "name": "电气工程及其自动化",
        "zjScore": 650,
        "zjRank": 12455,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 617,
        "gzPhysicsRank": 6818
      },
      {
        "name": "能源互联网工程",
        "zjScore": 642,
        "zjRank": 17095,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 600,
        "gzPhysicsRank": 11309
      },
      {
        "name": "电气工程及其自动化(中外合作办学)",
        "zjScore": 645,
        "zjRank": 15028,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 617,
        "gzPhysicsRank": 6818
      },
      {
        "name": "自动化",
        "zjScore": 638,
        "zjRank": 19460,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 610,
        "gzPhysicsRank": 8619
      },
      {
        "name": "核电技术与控制工程",
        "zjScore": 625,
        "zjRank": 29350,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 593,
        "gzPhysicsRank": 13558
      },
      {
        "name": "计算机科学与技术",
        "zjScore": 631,
        "zjRank": 24694,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 606,
        "gzPhysicsRank": 9573
      },
      {
        "name": "通信工程",
        "zjScore": 631,
        "zjRank": 24395,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 601,
        "gzPhysicsRank": 10908
      },
      {
        "name": "电子信息工程",
        "zjScore": 631,
        "zjRank": 24238,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 605,
        "gzPhysicsRank": 9838
      },
      {
        "name": "集成电路设计与集成系统",
        "zjScore": 628,
        "zjRank": 26917,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 595,
        "gzPhysicsRank": 12726
      },
      {
        "name": "工程管理",
        "zjScore": 615,
        "zjRank": 38016,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 564,
        "gzPhysicsRank": 24316
      },
      {
        "name": "能源服务工程",
        "zjScore": 624,
        "zjRank": 29884,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 584,
        "gzPhysicsRank": 16471
      },
      {
        "name": "数据科学与大数据技术",
        "zjScore": 634,
        "zjRank": 22490,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 596,
        "gzPhysicsRank": 12548
      }
    ]
  },
  {
    "name": "上海电机学院",
    "region": "上海",
    "city": "上海",
    "type": "普通本科",
    "tags": "",
    "zj": 575,
    "zjRank": 83356,
    "gzHistory": null,
    "gzHistoryRank": null,
    "gzPhysics": 502,
    "gzPhysicsRank": 59726,
    "majors": [
      {
        "name": "工业工程",
        "zjScore": 575,
        "zjRank": 83356,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 502,
        "gzPhysicsRank": 59726
      },
      {
        "name": "经济统计学",
        "zjScore": 576,
        "zjRank": 82393,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 503,
        "gzPhysicsRank": 58996
      },
      {
        "name": "电气工程及其自动化(中外合作办学)(中德合作)",
        "zjScore": 581,
        "zjRank": 77046,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 533,
        "gzPhysicsRank": 40059
      }
    ]
  },
  {
    "name": "上海立信会计金融学院",
    "region": "上海",
    "city": "上海",
    "type": "普通本科",
    "tags": "",
    "zj": 584,
    "zjRank": 73207,
    "gzHistory": 526,
    "gzHistoryRank": 10115,
    "gzPhysics": 500,
    "gzPhysicsRank": 61217,
    "majors": [
      {
        "name": "会计学",
        "zjScore": 633,
        "zjRank": 23310,
        "gzHistoryScore": 584,
        "gzHistoryRank": 2621,
        "gzPhysicsScore": 572,
        "gzPhysicsRank": 20971
      },
      {
        "name": "财务管理",
        "zjScore": 618,
        "zjRank": 35153,
        "gzHistoryScore": 565,
        "gzHistoryRank": 4344,
        "gzPhysicsScore": 553,
        "gzPhysicsRank": 29298
      },
      {
        "name": "审计学",
        "zjScore": 621,
        "zjRank": 33146,
        "gzHistoryScore": 580,
        "gzHistoryRank": 2882,
        "gzPhysicsScore": 566,
        "gzPhysicsRank": 23617
      },
      {
        "name": "资产评估",
        "zjScore": 611,
        "zjRank": 42594,
        "gzHistoryScore": 553,
        "gzHistoryRank": 5768,
        "gzPhysicsScore": 542,
        "gzPhysicsRank": 34930
      },
      {
        "name": "金融学",
        "zjScore": 613,
        "zjRank": 40424,
        "gzHistoryScore": 554,
        "gzHistoryRank": 5557,
        "gzPhysicsScore": 537,
        "gzPhysicsRank": 37796
      },
      {
        "name": "投资学",
        "zjScore": 591,
        "zjRank": 64452,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 519,
        "gzPhysicsRank": 48245
      },
      {
        "name": "金融工程",
        "zjScore": 590,
        "zjRank": 65214,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 525,
        "gzPhysicsRank": 44755
      },
      {
        "name": "工商管理",
        "zjScore": 603,
        "zjRank": 50687,
        "gzHistoryScore": 545,
        "gzHistoryRank": 6815,
        "gzPhysicsScore": 525,
        "gzPhysicsRank": 44804
      },
      {
        "name": "人力资源管理",
        "zjScore": 601,
        "zjRank": 53244,
        "gzHistoryScore": 541,
        "gzHistoryRank": 7458,
        "gzPhysicsScore": 517,
        "gzPhysicsRank": 49679
      },
      {
        "name": "市场营销",
        "zjScore": 601,
        "zjRank": 53294,
        "gzHistoryScore": 526,
        "gzHistoryRank": 10115,
        "gzPhysicsScore": 502,
        "gzPhysicsRank": 60068
      },
      {
        "name": "经济学",
        "zjScore": 617,
        "zjRank": 36752,
        "gzHistoryScore": 567,
        "gzHistoryRank": 4101,
        "gzPhysicsScore": 553,
        "gzPhysicsRank": 29135
      },
      {
        "name": "国际经济与贸易",
        "zjScore": 609,
        "zjRank": 44937,
        "gzHistoryScore": 542,
        "gzHistoryRank": 7277,
        "gzPhysicsScore": 525,
        "gzPhysicsRank": 44760
      },
      {
        "name": "数字经济",
        "zjScore": 593,
        "zjRank": 61863,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 526,
        "gzPhysicsRank": 43659
      },
      {
        "name": "国际商务",
        "zjScore": 613,
        "zjRank": 40812,
        "gzHistoryScore": 533,
        "gzHistoryRank": 8842,
        "gzPhysicsScore": 521,
        "gzPhysicsRank": 47104
      },
      {
        "name": "财政学",
        "zjScore": 614,
        "zjRank": 39754,
        "gzHistoryScore": 574,
        "gzHistoryRank": 3375,
        "gzPhysicsScore": 564,
        "gzPhysicsRank": 24315
      },
      {
        "name": "税收学",
        "zjScore": 609,
        "zjRank": 44948,
        "gzHistoryScore": 560,
        "gzHistoryRank": 4939,
        "gzPhysicsScore": 547,
        "gzPhysicsRank": 32319
      },
      {
        "name": "经济统计学",
        "zjScore": 597,
        "zjRank": 57327,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 542,
        "gzPhysicsRank": 34795
      },
      {
        "name": "应用统计学",
        "zjScore": 584,
        "zjRank": 73207,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 516,
        "gzPhysicsRank": 49987
      },
      {
        "name": "数学与应用数学",
        "zjScore": 589,
        "zjRank": 66691,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 512,
        "gzPhysicsRank": 53156
      },
      {
        "name": "金融数学",
        "zjScore": 596,
        "zjRank": 58339,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 526,
        "gzPhysicsRank": 43791
      },
      {
        "name": "计算机科学与技术",
        "zjScore": 596,
        "zjRank": 58160,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 524,
        "gzPhysicsRank": 45013
      },
      {
        "name": "数据科学与大数据技术",
        "zjScore": 596,
        "zjRank": 58622,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 520,
        "gzPhysicsRank": 47657
      },
      {
        "name": "智能科学与技术",
        "zjScore": 592,
        "zjRank": 63829,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 517,
        "gzPhysicsRank": 49467
      },
      {
        "name": "电子商务",
        "zjScore": 586,
        "zjRank": 70563,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 500,
        "gzPhysicsRank": 61217
      },
      {
        "name": "商务英语",
        "zjScore": 597,
        "zjRank": 57919,
        "gzHistoryScore": 529,
        "gzHistoryRank": 9548,
        "gzPhysicsScore": 513,
        "gzPhysicsRank": 52041
      },
      {
        "name": "保险学",
        "zjScore": 605,
        "zjRank": 48998,
        "gzHistoryScore": 532,
        "gzHistoryRank": 8966,
        "gzPhysicsScore": 504,
        "gzPhysicsRank": 58150
      },
      {
        "name": "精算学",
        "zjScore": 591,
        "zjRank": 64126,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 515,
        "gzPhysicsRank": 50532
      },
      {
        "name": "数据计算及应用",
        "zjScore": 588,
        "zjRank": 67712,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 531,
        "gzPhysicsRank": 40928
      },
      {
        "name": "法学",
        "zjScore": 618,
        "zjRank": 35598,
        "gzHistoryScore": 550,
        "gzHistoryRank": 6105,
        "gzPhysicsScore": 539,
        "gzPhysicsRank": 36150
      },
      {
        "name": "金融科技",
        "zjScore": 589,
        "zjRank": 66685,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 520,
        "gzPhysicsRank": 47646
      },
      {
        "name": "汉语言文学",
        "zjScore": 613,
        "zjRank": 40642,
        "gzHistoryScore": 544,
        "gzHistoryRank": 7021,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      }
    ]
  },
  {
    "name": "上海第二工业大学",
    "region": "上海",
    "city": "上海",
    "type": "普通本科",
    "tags": "",
    "zj": 583,
    "zjRank": 74215,
    "gzHistory": 537,
    "gzHistoryRank": 8056,
    "gzPhysics": 517,
    "gzPhysicsRank": 49417,
    "majors": [
      {
        "name": "计算机科学与技术(卓越工程师班)",
        "zjScore": 623,
        "zjRank": 30961,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 556,
        "gzPhysicsRank": 28108
      },
      {
        "name": "智能科学与技术",
        "zjScore": 614,
        "zjRank": 38826,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 540,
        "gzPhysicsRank": 36102
      },
      {
        "name": "数据科学与大数据技术",
        "zjScore": 612,
        "zjRank": 40851,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 555,
        "gzPhysicsRank": 28494
      },
      {
        "name": "新能源科学与工程",
        "zjScore": 605,
        "zjRank": 48399,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 543,
        "gzPhysicsRank": 34285
      },
      {
        "name": "标准化工程",
        "zjScore": 600,
        "zjRank": 54074,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 524,
        "gzPhysicsRank": 44949
      },
      {
        "name": "电子商务",
        "zjScore": 583,
        "zjRank": 74215,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 517,
        "gzPhysicsRank": 49417
      },
      {
        "name": "财务管理",
        "zjScore": 607,
        "zjRank": 46258,
        "gzHistoryScore": 537,
        "gzHistoryRank": 8056,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      }
    ]
  },
  {
    "name": "华东政法大学",
    "region": "上海",
    "city": "上海",
    "type": "普通本科",
    "tags": "",
    "zj": 648,
    "zjRank": 13564,
    "gzHistory": 589,
    "gzHistoryRank": 2239,
    "gzPhysics": 586,
    "gzPhysicsRank": 15969,
    "majors": [
      {
        "name": "法学(卓越涉外法治国际经贸实验班)",
        "zjScore": 661,
        "zjRank": 7568,
        "gzHistoryScore": 609,
        "gzHistoryRank": 1143,
        "gzPhysicsScore": 606,
        "gzPhysicsRank": 9468
      },
      {
        "name": "法学(卓越涉外法治国际航运实验班)",
        "zjScore": 662,
        "zjRank": 6999,
        "gzHistoryScore": 609,
        "gzHistoryRank": 1143,
        "gzPhysicsScore": 606,
        "gzPhysicsRank": 9468
      },
      {
        "name": "法学(卓越涉外法治国际金融实验班)",
        "zjScore": 660,
        "zjRank": 8015,
        "gzHistoryScore": 609,
        "gzHistoryRank": 1143,
        "gzPhysicsScore": 606,
        "gzPhysicsRank": 9468
      },
      {
        "name": "新闻学(卓越人才实验班)",
        "zjScore": 648,
        "zjRank": 13564,
        "gzHistoryScore": 590,
        "gzHistoryRank": 2182,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "网络与新媒体",
        "zjScore": 648,
        "zjRank": 13488,
        "gzHistoryScore": 591,
        "gzHistoryRank": 2080,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "法学",
        "zjScore": 657,
        "zjRank": 9072,
        "gzHistoryScore": 609,
        "gzHistoryRank": 1143,
        "gzPhysicsScore": 606,
        "gzPhysicsRank": 9468
      },
      {
        "name": "法学(卓越涉外法治国际知产实验班)",
        "zjScore": 661,
        "zjRank": 7580,
        "gzHistoryScore": 609,
        "gzHistoryRank": 1143,
        "gzPhysicsScore": 606,
        "gzPhysicsRank": 9468
      },
      {
        "name": "经济学类",
        "zjScore": 649,
        "zjRank": 12864,
        "gzHistoryScore": 589,
        "gzHistoryRank": 2239,
        "gzPhysicsScore": 586,
        "gzPhysicsRank": 15969
      },
      {
        "name": "知识产权",
        "zjScore": 665,
        "zjRank": 6076,
        "gzHistoryScore": 622,
        "gzHistoryRank": 630,
        "gzPhysicsScore": 628,
        "gzPhysicsRank": 4630
      },
      {
        "name": "法学(双学士学位项目)",
        "zjScore": 661,
        "zjRank": 7439,
        "gzHistoryScore": 609,
        "gzHistoryRank": 1143,
        "gzPhysicsScore": 606,
        "gzPhysicsRank": 9468
      },
      {
        "name": "法学(双学士学位项目)",
        "zjScore": 660,
        "zjRank": 7942,
        "gzHistoryScore": 609,
        "gzHistoryRank": 1143,
        "gzPhysicsScore": 606,
        "gzPhysicsRank": 9468
      }
    ]
  },
  {
    "name": "上海中侨职业技术大学",
    "region": "上海",
    "city": "上海",
    "type": "职业本科",
    "tags": "民办/职业本科",
    "zj": 494,
    "zjRank": 183873,
    "gzHistory": 443,
    "gzHistoryRank": 36320,
    "gzPhysics": 393,
    "gzPhysicsRank": 158448,
    "majors": [
      {
        "name": "工程造价",
        "zjScore": 494,
        "zjRank": 183873,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 393,
        "gzPhysicsRank": 158448
      },
      {
        "name": "数字媒体技术",
        "zjScore": 502,
        "zjRank": 175532,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 394,
        "gzPhysicsRank": 157304
      },
      {
        "name": "物联网工程技术",
        "zjScore": 498,
        "zjRank": 179241,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 393,
        "gzPhysicsRank": 158844
      },
      {
        "name": "大数据工程技术",
        "zjScore": 498,
        "zjRank": 179657,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 394,
        "gzPhysicsRank": 157533
      },
      {
        "name": "人工智能工程技术",
        "zjScore": 501,
        "zjRank": 175919,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 393,
        "gzPhysicsRank": 158636
      },
      {
        "name": "机器人技术",
        "zjScore": 503,
        "zjRank": 173839,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 394,
        "gzPhysicsRank": 157735
      },
      {
        "name": "智能制造工程技术",
        "zjScore": 502,
        "zjRank": 174915,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 394,
        "gzPhysicsRank": 158070
      },
      {
        "name": "具身智能工程技术",
        "zjScore": 506,
        "zjRank": 170190,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 397,
        "gzPhysicsRank": 155218
      },
      {
        "name": "新能源汽车工程技术",
        "zjScore": 506,
        "zjRank": 170078,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 395,
        "gzPhysicsRank": 157054
      },
      {
        "name": "食品质量与安全",
        "zjScore": 497,
        "zjRank": 180337,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 393,
        "gzPhysicsRank": 158452
      },
      {
        "name": "护理",
        "zjScore": 542,
        "zjRank": 125944,
        "gzHistoryScore": 443,
        "gzHistoryRank": 36320,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "大数据与会计",
        "zjScore": 531,
        "zjRank": 140119,
        "gzHistoryScore": 446,
        "gzHistoryRank": 35001,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "数字媒体技术(双语班)",
        "zjScore": 499,
        "zjRank": 178429,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 394,
        "gzPhysicsRank": 157304
      }
    ]
  },
  {
    "name": "上海兴伟学院",
    "region": "上海",
    "city": "上海",
    "type": "民办",
    "tags": "民办",
    "zj": 509,
    "zjRank": 167087,
    "gzHistory": 443,
    "gzHistoryRank": 36210,
    "gzPhysics": 399,
    "gzPhysicsRank": 153209,
    "majors": [
      {
        "name": "英语",
        "zjScore": 509,
        "zjRank": 167087,
        "gzHistoryScore": 443,
        "gzHistoryRank": 36210,
        "gzPhysicsScore": 400,
        "gzPhysicsRank": 152624
      },
      {
        "name": "国际商务",
        "zjScore": 510,
        "zjRank": 165645,
        "gzHistoryScore": 444,
        "gzHistoryRank": 35753,
        "gzPhysicsScore": 399,
        "gzPhysicsRank": 153209
      }
    ]
  },
  {
    "name": "上海外国语大学贤达经济人文学院",
    "region": "上海",
    "city": "上海",
    "type": "民办",
    "tags": "民办",
    "zj": 498,
    "zjRank": 179243,
    "gzHistory": 447,
    "gzHistoryRank": 34567,
    "gzPhysics": 393,
    "gzPhysicsRank": 158891,
    "majors": [
      {
        "name": "英语",
        "zjScore": 545,
        "zjRank": 121337,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 393,
        "gzPhysicsRank": 158891
      },
      {
        "name": "日语",
        "zjScore": 538,
        "zjRank": 131128,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 446,
        "gzPhysicsRank": 109226
      },
      {
        "name": "德语(双语班)",
        "zjScore": 538,
        "zjRank": 130833,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 407,
        "gzPhysicsRank": 146813
      },
      {
        "name": "会计学(双语班)",
        "zjScore": 542,
        "zjRank": 125517,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 393,
        "gzPhysicsRank": 158607
      },
      {
        "name": "金融科技",
        "zjScore": 498,
        "zjRank": 179243,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 406,
        "gzPhysicsRank": 147607
      },
      {
        "name": "法学(双语班)",
        "zjScore": 557,
        "zjRank": 106914,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 416,
        "gzPhysicsRank": 138081
      },
      {
        "name": "新闻学(双语班)",
        "zjScore": 531,
        "zjRank": 139955,
        "gzHistoryScore": 447,
        "gzHistoryRank": 34567,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "商务英语",
        "zjScore": 525,
        "zjRank": 147618,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 408,
        "gzPhysicsRank": 145852
      },
      {
        "name": "法语(商务方向)",
        "zjScore": 523,
        "zjRank": 149948,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 412,
        "gzPhysicsRank": 142288
      },
      {
        "name": "国际经济与贸易",
        "zjScore": 531,
        "zjRank": 139659,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 405,
        "gzPhysicsRank": 148114
      },
      {
        "name": "会计学",
        "zjScore": 533,
        "zjRank": 137655,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 393,
        "gzPhysicsRank": 158607
      },
      {
        "name": "金融学",
        "zjScore": 529,
        "zjRank": 142583,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 400,
        "gzPhysicsRank": 152791
      },
      {
        "name": "工商管理",
        "zjScore": 529,
        "zjRank": 142527,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 393,
        "gzPhysicsRank": 158308
      },
      {
        "name": "大数据管理与应用",
        "zjScore": 501,
        "zjRank": 176195,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 393,
        "gzPhysicsRank": 158883
      }
    ]
  },
  {
    "name": "上海师范大学天华学院",
    "region": "上海",
    "city": "上海",
    "type": "民办",
    "tags": "民办",
    "zj": 494,
    "zjRank": null,
    "gzHistory": null,
    "gzHistoryRank": null,
    "gzPhysics": 393,
    "gzPhysicsRank": 158674,
    "majors": [
      {
        "name": "康复治疗学(中外合作办学)",
        "zjScore": 494,
        "zjRank": null,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 394,
        "gzPhysicsRank": 158069
      },
      {
        "name": "应用心理学(中外合作办学)",
        "zjScore": 524,
        "zjRank": 149025,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 395,
        "gzPhysicsRank": 157189
      },
      {
        "name": "财务管理(双语教学，国际注册会计师培养)",
        "zjScore": 543,
        "zjRank": 124609,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 393,
        "gzPhysicsRank": 158674
      },
      {
        "name": "财务管理(双语教学，特许金融分析师方向)",
        "zjScore": 541,
        "zjRank": 127129,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 393,
        "gzPhysicsRank": 158674
      },
      {
        "name": "小学教育(中外合作办学)",
        "zjScore": 522,
        "zjRank": 151415,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 411,
        "gzPhysicsRank": 142436
      }
    ]
  },
  {
    "name": "上海建桥学院",
    "region": "上海",
    "city": "上海",
    "type": "民办",
    "tags": "民办",
    "zj": 494,
    "zjRank": null,
    "gzHistory": 441,
    "gzHistoryRank": 36857,
    "gzPhysics": 393,
    "gzPhysicsRank": 158655,
    "majors": [
      {
        "name": "数字经济",
        "zjScore": 496,
        "zjRank": 181651,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 394,
        "gzPhysicsRank": 157605
      },
      {
        "name": "金融工程",
        "zjScore": 499,
        "zjRank": 178325,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 394,
        "gzPhysicsRank": 157433
      },
      {
        "name": "国际经济与贸易",
        "zjScore": 536,
        "zjRank": 133774,
        "gzHistoryScore": 455,
        "gzHistoryRank": 31620,
        "gzPhysicsScore": 394,
        "gzPhysicsRank": 158068
      },
      {
        "name": "学前教育",
        "zjScore": 525,
        "zjRank": 147235,
        "gzHistoryScore": 452,
        "gzHistoryRank": 32611,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "小学教育",
        "zjScore": 541,
        "zjRank": 127384,
        "gzHistoryScore": 441,
        "gzHistoryRank": 36857,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "英语",
        "zjScore": 533,
        "zjRank": 137637,
        "gzHistoryScore": 445,
        "gzHistoryRank": 35577,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "网络与新媒体",
        "zjScore": 541,
        "zjRank": 127150,
        "gzHistoryScore": 458,
        "gzHistoryRank": 30392,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "网络与新媒体",
        "zjScore": 543,
        "zjRank": 123799,
        "gzHistoryScore": 458,
        "gzHistoryRank": 30392,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "机械设计制造及其自动化",
        "zjScore": 508,
        "zjRank": 167513,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 393,
        "gzPhysicsRank": 158655
      },
      {
        "name": "汽车服务工程",
        "zjScore": 499,
        "zjRank": 178645,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 402,
        "gzPhysicsRank": 150470
      },
      {
        "name": "宝石及材料工艺学",
        "zjScore": 499,
        "zjRank": 178666,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 398,
        "gzPhysicsRank": 153927
      },
      {
        "name": "电子科学与技术",
        "zjScore": 498,
        "zjRank": 179677,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 397,
        "gzPhysicsRank": 155430
      },
      {
        "name": "微电子科学与工程",
        "zjScore": 496,
        "zjRank": 181620,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 393,
        "gzPhysicsRank": 158514
      },
      {
        "name": "电子封装技术",
        "zjScore": 495,
        "zjRank": 182611,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 395,
        "gzPhysicsRank": 156822
      },
      {
        "name": "人工智能",
        "zjScore": 500,
        "zjRank": 177382,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 398,
        "gzPhysicsRank": 154133
      },
      {
        "name": "计算机科学与技术",
        "zjScore": 506,
        "zjRank": 170375,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 393,
        "gzPhysicsRank": 158669
      },
      {
        "name": "软件工程",
        "zjScore": 500,
        "zjRank": 177191,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 398,
        "gzPhysicsRank": 154206
      },
      {
        "name": "网络工程",
        "zjScore": 500,
        "zjRank": 177647,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 402,
        "gzPhysicsRank": 150466
      },
      {
        "name": "数字媒体技术",
        "zjScore": 504,
        "zjRank": 172423,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 394,
        "gzPhysicsRank": 157794
      },
      {
        "name": "计算机科学与技术(双语班)",
        "zjScore": 494,
        "zjRank": null,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 393,
        "gzPhysicsRank": 158669
      },
      {
        "name": "网络工程(双语班)",
        "zjScore": 494,
        "zjRank": null,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 402,
        "gzPhysicsRank": 150466
      },
      {
        "name": "数字媒体技术(双语班)",
        "zjScore": 494,
        "zjRank": null,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 394,
        "gzPhysicsRank": 157794
      },
      {
        "name": "数字媒体技术",
        "zjScore": 494,
        "zjRank": null,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 394,
        "gzPhysicsRank": 157794
      },
      {
        "name": "机械设计制造及其自动化(中外合作办学)",
        "zjScore": 500,
        "zjRank": 177040,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 393,
        "gzPhysicsRank": 158655
      },
      {
        "name": "工程管理",
        "zjScore": 494,
        "zjRank": null,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 396,
        "gzPhysicsRank": 156418
      },
      {
        "name": "工商管理",
        "zjScore": 532,
        "zjRank": 138655,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 394,
        "gzPhysicsRank": 157497
      },
      {
        "name": "会计学",
        "zjScore": 546,
        "zjRank": 119975,
        "gzHistoryScore": 443,
        "gzHistoryRank": 36384,
        "gzPhysicsScore": 396,
        "gzPhysicsRank": 155716
      },
      {
        "name": "健康服务与管理",
        "zjScore": 528,
        "zjRank": 144013,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 393,
        "gzPhysicsRank": 158480
      },
      {
        "name": "工商管理(奢侈品管理)",
        "zjScore": 528,
        "zjRank": 143972,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 394,
        "gzPhysicsRank": 157497
      }
    ]
  },
  {
    "name": "上海杉达学院",
    "region": "上海",
    "city": "上海",
    "type": "民办",
    "tags": "民办",
    "zj": 498,
    "zjRank": 179446,
    "gzHistory": 439,
    "gzHistoryRank": 37696,
    "gzPhysics": 393,
    "gzPhysicsRank": 158769,
    "majors": [
      {
        "name": "数字经济",
        "zjScore": 508,
        "zjRank": 168091,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 416,
        "gzPhysicsRank": 137786
      },
      {
        "name": "金融学",
        "zjScore": 559,
        "zjRank": 103865,
        "gzHistoryScore": 439,
        "gzHistoryRank": 37696,
        "gzPhysicsScore": 421,
        "gzPhysicsRank": 133758
      },
      {
        "name": "金融学(CFA方向)",
        "zjScore": 553,
        "zjRank": 111030,
        "gzHistoryScore": 439,
        "gzHistoryRank": 37696,
        "gzPhysicsScore": 421,
        "gzPhysicsRank": 133758
      },
      {
        "name": "金融学(双语教学)",
        "zjScore": 546,
        "zjRank": 120603,
        "gzHistoryScore": 439,
        "gzHistoryRank": 37696,
        "gzPhysicsScore": 421,
        "gzPhysicsRank": 133758
      },
      {
        "name": "国际经济与贸易",
        "zjScore": 558,
        "zjRank": 105155,
        "gzHistoryScore": 449,
        "gzHistoryRank": 33887,
        "gzPhysicsScore": 412,
        "gzPhysicsRank": 141780
      },
      {
        "name": "法学",
        "zjScore": 569,
        "zjRank": 92126,
        "gzHistoryScore": 463,
        "gzHistoryRank": 28614,
        "gzPhysicsScore": 440,
        "gzPhysicsRank": 114962
      },
      {
        "name": "会计学",
        "zjScore": 563,
        "zjRank": 99064,
        "gzHistoryScore": 445,
        "gzHistoryRank": 35512,
        "gzPhysicsScore": 422,
        "gzPhysicsRank": 132254
      },
      {
        "name": "会计学(双语教学)",
        "zjScore": 549,
        "zjRank": 116790,
        "gzHistoryScore": 445,
        "gzHistoryRank": 35512,
        "gzPhysicsScore": 422,
        "gzPhysicsRank": 132254
      },
      {
        "name": "财务管理",
        "zjScore": 562,
        "zjRank": 100802,
        "gzHistoryScore": 439,
        "gzHistoryRank": 37684,
        "gzPhysicsScore": 401,
        "gzPhysicsRank": 152002
      },
      {
        "name": "财务管理(CIMA方向)",
        "zjScore": 552,
        "zjRank": 112839,
        "gzHistoryScore": 439,
        "gzHistoryRank": 37684,
        "gzPhysicsScore": 401,
        "gzPhysicsRank": 152002
      },
      {
        "name": "市场营销",
        "zjScore": 543,
        "zjRank": 124493,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 429,
        "gzPhysicsRank": 126076
      },
      {
        "name": "人力资源管理",
        "zjScore": 545,
        "zjRank": 122318,
        "gzHistoryScore": 443,
        "gzHistoryRank": 36228,
        "gzPhysicsScore": 396,
        "gzPhysicsRank": 155993
      },
      {
        "name": "酒店管理",
        "zjScore": 540,
        "zjRank": 128767,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 415,
        "gzPhysicsRank": 139529
      },
      {
        "name": "酒店管理(双语教学)",
        "zjScore": 525,
        "zjRank": 147706,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 415,
        "gzPhysicsRank": 139529
      },
      {
        "name": "英语",
        "zjScore": 546,
        "zjRank": 121045,
        "gzHistoryScore": 466,
        "gzHistoryRank": 27413,
        "gzPhysicsScore": 395,
        "gzPhysicsRank": 157272
      },
      {
        "name": "护理学",
        "zjScore": 508,
        "zjRank": 168213,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 393,
        "gzPhysicsRank": 158769
      },
      {
        "name": "康复治疗学",
        "zjScore": 513,
        "zjRank": 161902,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 393,
        "gzPhysicsRank": 158580
      },
      {
        "name": "医学检验技术",
        "zjScore": 504,
        "zjRank": 172403,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 400,
        "gzPhysicsRank": 152336
      },
      {
        "name": "计算机科学与技术",
        "zjScore": 506,
        "zjRank": 169864,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 393,
        "gzPhysicsRank": 158539
      },
      {
        "name": "软件工程",
        "zjScore": 514,
        "zjRank": 160360,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 393,
        "gzPhysicsRank": 158861
      },
      {
        "name": "数据科学与大数据技术",
        "zjScore": 507,
        "zjRank": 169466,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 393,
        "gzPhysicsRank": 158713
      },
      {
        "name": "电子商务",
        "zjScore": 548,
        "zjRank": 117695,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 400,
        "gzPhysicsRank": 152198
      },
      {
        "name": "智能科学与技术",
        "zjScore": 507,
        "zjRank": 169330,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 402,
        "gzPhysicsRank": 151068
      },
      {
        "name": "小学教育",
        "zjScore": 552,
        "zjRank": 113418,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 405,
        "gzPhysicsRank": 148380
      },
      {
        "name": "汉语国际教育",
        "zjScore": 544,
        "zjRank": 123421,
        "gzHistoryScore": 443,
        "gzHistoryRank": 36327,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "新闻学",
        "zjScore": 559,
        "zjRank": 104006,
        "gzHistoryScore": 443,
        "gzHistoryRank": 36233,
        "gzPhysicsScore": 395,
        "gzPhysicsRank": 157215
      },
      {
        "name": "新闻学(传媒经营方向)",
        "zjScore": 557,
        "zjRank": 106458,
        "gzHistoryScore": 443,
        "gzHistoryRank": 36233,
        "gzPhysicsScore": 395,
        "gzPhysicsRank": 157215
      },
      {
        "name": "网络与新媒体",
        "zjScore": 566,
        "zjRank": 95718,
        "gzHistoryScore": 442,
        "gzHistoryRank": 36515,
        "gzPhysicsScore": 393,
        "gzPhysicsRank": 158177
      },
      {
        "name": "机械电子工程",
        "zjScore": 510,
        "zjRank": 165939,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 402,
        "gzPhysicsRank": 150679
      },
      {
        "name": "建筑电气与智能化",
        "zjScore": 503,
        "zjRank": 173730,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 397,
        "gzPhysicsRank": 155455
      },
      {
        "name": "工程管理",
        "zjScore": 498,
        "zjRank": 179446,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 397,
        "gzPhysicsRank": 154924
      },
      {
        "name": "电气工程与智能控制",
        "zjScore": 516,
        "zjRank": 158049,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 412,
        "gzPhysicsRank": 141446
      },
      {
        "name": "机器人工程",
        "zjScore": 511,
        "zjRank": 164401,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 407,
        "gzPhysicsRank": 146445
      }
    ]
  },
  {
    "name": "上海视觉艺术学院",
    "region": "上海",
    "city": "上海",
    "type": "民办",
    "tags": "民办",
    "zj": 537,
    "zjRank": 132344,
    "gzHistory": null,
    "gzHistoryRank": null,
    "gzPhysics": 415,
    "gzPhysicsRank": 139248,
    "majors": [
      {
        "name": "戏剧影视文学",
        "zjScore": 537,
        "zjRank": 132344,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 415,
        "gzPhysicsRank": 139248
      }
    ]
  },
  {
    "name": "宁波大学",
    "region": "浙江",
    "city": "宁波",
    "type": "双一流",
    "tags": "双一流",
    "zj": 601,
    "zjRank": 53524,
    "gzHistory": 517,
    "gzHistoryRank": 11975,
    "gzPhysics": 523,
    "gzPhysicsRank": 45581,
    "majors": [
      {
        "name": "工程力学(拔尖人才创新班)",
        "zjScore": 640,
        "zjRank": 17997,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 594,
        "gzPhysicsRank": 13045
      },
      {
        "name": "水产养殖学(拔尖人才创新班)",
        "zjScore": 616,
        "zjRank": 37004,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 555,
        "gzPhysicsRank": 28317
      },
      {
        "name": "物理学(拔尖人才创新班)",
        "zjScore": 624,
        "zjRank": 29855,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 575,
        "gzPhysicsRank": 19749
      },
      {
        "name": "临床医学(拔尖人才创新班)",
        "zjScore": 630,
        "zjRank": 24966,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 595,
        "gzPhysicsRank": 12813
      },
      {
        "name": "法学(涉外法治拔尖人才创新班)",
        "zjScore": 641,
        "zjRank": 17599,
        "gzHistoryScore": 592,
        "gzHistoryRank": 1999,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "经济学类",
        "zjScore": 614,
        "zjRank": 39730,
        "gzHistoryScore": 581,
        "gzHistoryRank": 2799,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "法学",
        "zjScore": 634,
        "zjRank": 22330,
        "gzHistoryScore": 592,
        "gzHistoryRank": 1999,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "小学教育(师范)",
        "zjScore": 615,
        "zjRank": 38482,
        "gzHistoryScore": 570,
        "gzHistoryRank": 3802,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "学前教育(师范)",
        "zjScore": 611,
        "zjRank": 42524,
        "gzHistoryScore": 565,
        "gzHistoryRank": 4289,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "英语",
        "zjScore": 613,
        "zjRank": 40716,
        "gzHistoryScore": 577,
        "gzHistoryRank": 3114,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "日语",
        "zjScore": 610,
        "zjRank": 43759,
        "gzHistoryScore": 558,
        "gzHistoryRank": 5107,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "英语(师范)",
        "zjScore": 624,
        "zjRank": 30231,
        "gzHistoryScore": 577,
        "gzHistoryRank": 3114,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "工业设计",
        "zjScore": 617,
        "zjRank": 36024,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 579,
        "gzPhysicsRank": 18350
      },
      {
        "name": "物理学",
        "zjScore": 618,
        "zjRank": 35106,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 575,
        "gzPhysicsRank": 19749
      },
      {
        "name": "物理学(师范)",
        "zjScore": 612,
        "zjRank": 41190,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 575,
        "gzPhysicsRank": 19749
      },
      {
        "name": "金融工程",
        "zjScore": 610,
        "zjRank": 43074,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 575,
        "gzPhysicsRank": 19715
      },
      {
        "name": "化学",
        "zjScore": 613,
        "zjRank": 39853,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 567,
        "gzPhysicsRank": 22979
      },
      {
        "name": "化学工程与工艺",
        "zjScore": 612,
        "zjRank": 40869,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 578,
        "gzPhysicsRank": 18852
      },
      {
        "name": "机械设计制造及其自动化",
        "zjScore": 621,
        "zjRank": 32650,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 597,
        "gzPhysicsRank": 12149
      },
      {
        "name": "工程力学",
        "zjScore": 624,
        "zjRank": 29978,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 594,
        "gzPhysicsRank": 13045
      },
      {
        "name": "机械设计制造及其自动化(国际贸易班)",
        "zjScore": 621,
        "zjRank": 32862,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 597,
        "gzPhysicsRank": 12149
      },
      {
        "name": "电子信息科学与技术",
        "zjScore": 622,
        "zjRank": 31518,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 606,
        "gzPhysicsRank": 9647
      },
      {
        "name": "光电信息科学与工程",
        "zjScore": 621,
        "zjRank": 32540,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 602,
        "gzPhysicsRank": 10705
      },
      {
        "name": "计算机科学与技术",
        "zjScore": 625,
        "zjRank": 29156,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 608,
        "gzPhysicsRank": 9103
      },
      {
        "name": "土木工程(未来城市)",
        "zjScore": 605,
        "zjRank": 48289,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 523,
        "gzPhysicsRank": 45581
      },
      {
        "name": "船舶与海洋工程",
        "zjScore": 616,
        "zjRank": 37554,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 580,
        "gzPhysicsRank": 17952
      },
      {
        "name": "物流管理(智慧港航)",
        "zjScore": 611,
        "zjRank": 42326,
        "gzHistoryScore": 570,
        "gzHistoryRank": 3708,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "生物科学类",
        "zjScore": 609,
        "zjRank": 44171,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 549,
        "gzPhysicsRank": 31108
      },
      {
        "name": "智慧渔业",
        "zjScore": 608,
        "zjRank": 45508,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 553,
        "gzPhysicsRank": 29326
      },
      {
        "name": "食品科学与工程",
        "zjScore": 612,
        "zjRank": 41009,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 567,
        "gzPhysicsRank": 23197
      },
      {
        "name": "临床医学",
        "zjScore": 609,
        "zjRank": 44458,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 595,
        "gzPhysicsRank": 12813
      },
      {
        "name": "药学",
        "zjScore": 612,
        "zjRank": 41595,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 570,
        "gzPhysicsRank": 21852
      },
      {
        "name": "旅游管理(中外合作办学)(中法合作)",
        "zjScore": 601,
        "zjRank": 53524,
        "gzHistoryScore": 517,
        "gzHistoryRank": 11975,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      }
    ]
  },
  {
    "name": "中国美术学院",
    "region": "浙江",
    "city": "杭州",
    "type": "双一流",
    "tags": "双一流",
    "zj": 595,
    "zjRank": 60477,
    "gzHistory": 554,
    "gzHistoryRank": 5651,
    "gzPhysics": null,
    "gzPhysicsRank": null,
    "majors": [
      {
        "name": "艺术学理论类",
        "zjScore": 598,
        "zjRank": 56407,
        "gzHistoryScore": 554,
        "gzHistoryRank": 5651,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "建筑学",
        "zjScore": 595,
        "zjRank": 60477,
        "gzHistoryScore": 562,
        "gzHistoryRank": 4598,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "艺术设计学",
        "zjScore": 610,
        "zjRank": 43583,
        "gzHistoryScore": 554,
        "gzHistoryRank": 5617,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      }
    ]
  },
  {
    "name": "浙江大学",
    "region": "浙江",
    "city": "杭州",
    "type": "双一流",
    "tags": "985/211",
    "zj": 665,
    "zjRank": 6043,
    "gzHistory": 650,
    "gzHistoryRank": 86,
    "gzPhysics": 654,
    "gzPhysicsRank": 1284,
    "majors": [
      {
        "name": "社会科学试验班(竺可桢学院人文社科实验班)",
        "zjScore": 687,
        "zjRank": 920,
        "gzHistoryScore": 650,
        "gzHistoryRank": 86,
        "gzPhysicsScore": 656,
        "gzPhysicsRank": 1135
      },
      {
        "name": "社会科学试验班(经管类，含双学士学位项目)",
        "zjScore": 674,
        "zjRank": 3282,
        "gzHistoryScore": 650,
        "gzHistoryRank": 86,
        "gzPhysicsScore": 656,
        "gzPhysicsRank": 1135
      },
      {
        "name": "社会科学试验班(经济学拔尖班)",
        "zjScore": 682,
        "zjRank": 1638,
        "gzHistoryScore": 650,
        "gzHistoryRank": 86,
        "gzPhysicsScore": 656,
        "gzPhysicsRank": 1135
      },
      {
        "name": "社会科学试验班(智能财务创新班)",
        "zjScore": 682,
        "zjRank": 1632,
        "gzHistoryScore": 650,
        "gzHistoryRank": 86,
        "gzPhysicsScore": 656,
        "gzPhysicsRank": 1135
      },
      {
        "name": "社会科学试验班(公共管理)",
        "zjScore": 668,
        "zjRank": 4956,
        "gzHistoryScore": 650,
        "gzHistoryRank": 86,
        "gzPhysicsScore": 656,
        "gzPhysicsRank": 1135
      },
      {
        "name": "法学",
        "zjScore": 679,
        "zjRank": 2195,
        "gzHistoryScore": 650,
        "gzHistoryRank": 91,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "工科试验班(竺可桢学院图灵班)",
        "zjScore": 698,
        "zjRank": 145,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 654,
        "gzPhysicsRank": 1284
      },
      {
        "name": "工科试验班(竺可桢学院卓越工程师班)",
        "zjScore": 695,
        "zjRank": 273,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 654,
        "gzPhysicsRank": 1284
      },
      {
        "name": "理科试验班(数学类)",
        "zjScore": 678,
        "zjRank": 2467,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 656,
        "gzPhysicsRank": 1121
      },
      {
        "name": "理科试验班(未来理工)",
        "zjScore": 677,
        "zjRank": 2529,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 656,
        "gzPhysicsRank": 1121
      },
      {
        "name": "理科试验班(商务大数据分析双学士学位项目)",
        "zjScore": 679,
        "zjRank": 2201,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 656,
        "gzPhysicsRank": 1121
      },
      {
        "name": "理科试验班(自然科学)",
        "zjScore": 670,
        "zjRank": 4381,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 656,
        "gzPhysicsRank": 1121
      },
      {
        "name": "工科试验班(计算机)",
        "zjScore": 689,
        "zjRank": 692,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 654,
        "gzPhysicsRank": 1284
      },
      {
        "name": "工科试验班(电子信息)",
        "zjScore": 684,
        "zjRank": 1230,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 654,
        "gzPhysicsRank": 1284
      },
      {
        "name": "工科试验班(自动化与光电)",
        "zjScore": 683,
        "zjRank": 1379,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 654,
        "gzPhysicsRank": 1284
      },
      {
        "name": "工科试验班(智能科学与创新)",
        "zjScore": 689,
        "zjRank": 649,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 654,
        "gzPhysicsRank": 1284
      },
      {
        "name": "工科试验班(智能制造与机器人创新班)",
        "zjScore": 688,
        "zjRank": 800,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 654,
        "gzPhysicsRank": 1284
      },
      {
        "name": "工科试验班(EE类)",
        "zjScore": 692,
        "zjRank": 419,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 654,
        "gzPhysicsRank": 1284
      },
      {
        "name": "工科试验班(智能光电芯片及系统创新班)",
        "zjScore": 689,
        "zjRank": 630,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 654,
        "gzPhysicsRank": 1284
      },
      {
        "name": "工科试验班(低空科技创新班)",
        "zjScore": 681,
        "zjRank": 1739,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 654,
        "gzPhysicsRank": 1284
      },
      {
        "name": "工科试验班(未来汽车创新班)",
        "zjScore": 680,
        "zjRank": 2018,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 654,
        "gzPhysicsRank": 1284
      },
      {
        "name": "工科试验班(脑机智能创新班)",
        "zjScore": 683,
        "zjRank": 1349,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 654,
        "gzPhysicsRank": 1284
      },
      {
        "name": "工科试验班(新质工程)",
        "zjScore": 671,
        "zjRank": 4177,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 654,
        "gzPhysicsRank": 1284
      },
      {
        "name": "工科试验班(先进新材料)",
        "zjScore": 674,
        "zjRank": 3267,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 654,
        "gzPhysicsRank": 1284
      },
      {
        "name": "工科试验班(智慧能源)",
        "zjScore": 675,
        "zjRank": 2952,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 654,
        "gzPhysicsRank": 1284
      },
      {
        "name": "工科试验班(智慧城市与建筑工程)",
        "zjScore": 665,
        "zjRank": 6043,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 654,
        "gzPhysicsRank": 1284
      },
      {
        "name": "工科试验班(智慧城市卓越班)",
        "zjScore": 674,
        "zjRank": 3284,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 654,
        "gzPhysicsRank": 1284
      },
      {
        "name": "机械工程",
        "zjScore": 678,
        "zjRank": 2332,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 669,
        "gzPhysicsRank": 446
      },
      {
        "name": "工科试验班(海洋，含智慧海洋卓越班)",
        "zjScore": 669,
        "zjRank": 4537,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 654,
        "gzPhysicsRank": 1284
      }
    ]
  },
  {
    "name": "丽水学院",
    "region": "浙江",
    "city": "丽水",
    "type": "普通本科",
    "tags": "",
    "zj": 516,
    "zjRank": 158394,
    "gzHistory": 491,
    "gzHistoryRank": 18992,
    "gzPhysics": 467,
    "gzPhysicsRank": 89117,
    "majors": [
      {
        "name": "数字经济",
        "zjScore": 542,
        "zjRank": 125415,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 493,
        "gzPhysicsRank": 66500
      },
      {
        "name": "人工智能",
        "zjScore": 551,
        "zjRank": 114074,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 509,
        "gzPhysicsRank": 54750
      },
      {
        "name": "护理学(中外合作办学)",
        "zjScore": 516,
        "zjRank": 158394,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 475,
        "gzPhysicsRank": 81164
      },
      {
        "name": "英语",
        "zjScore": 573,
        "zjRank": 87074,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 514,
        "gzPhysicsRank": 51387
      },
      {
        "name": "汉语言文学(师范)",
        "zjScore": 581,
        "zjRank": 76738,
        "gzHistoryScore": 524,
        "gzHistoryRank": 10669,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "思想政治教育(师范)",
        "zjScore": 577,
        "zjRank": 81148,
        "gzHistoryScore": 522,
        "gzHistoryRank": 11056,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "新能源材料与器件",
        "zjScore": 547,
        "zjRank": 118820,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 506,
        "gzPhysicsRank": 57183
      },
      {
        "name": "电气工程及其自动化",
        "zjScore": 555,
        "zjRank": 109060,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 530,
        "gzPhysicsRank": 41473
      },
      {
        "name": "环境工程",
        "zjScore": 542,
        "zjRank": 125090,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 469,
        "gzPhysicsRank": 86602
      },
      {
        "name": "生物制药",
        "zjScore": 540,
        "zjRank": 128084,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 479,
        "gzPhysicsRank": 78011
      },
      {
        "name": "园艺",
        "zjScore": 536,
        "zjRank": 133213,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 473,
        "gzPhysicsRank": 83534
      },
      {
        "name": "园林",
        "zjScore": 565,
        "zjRank": 97045,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 467,
        "gzPhysicsRank": 89117
      },
      {
        "name": "数学与应用数学(师范)",
        "zjScore": 546,
        "zjRank": 120034,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 494,
        "gzPhysicsRank": 65529
      },
      {
        "name": "机械设计制造及其自动化",
        "zjScore": 552,
        "zjRank": 112565,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 519,
        "gzPhysicsRank": 48020
      },
      {
        "name": "电子信息工程",
        "zjScore": 551,
        "zjRank": 113878,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 515,
        "gzPhysicsRank": 50546
      },
      {
        "name": "智能建造",
        "zjScore": 542,
        "zjRank": 125402,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 485,
        "gzPhysicsRank": 72983
      },
      {
        "name": "计算机科学与技术",
        "zjScore": 554,
        "zjRank": 110027,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 518,
        "gzPhysicsRank": 49129
      },
      {
        "name": "数字媒体技术",
        "zjScore": 552,
        "zjRank": 112468,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 519,
        "gzPhysicsRank": 48508
      },
      {
        "name": "口腔医学",
        "zjScore": 573,
        "zjRank": 85860,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 552,
        "gzPhysicsRank": 29598
      },
      {
        "name": "护理学",
        "zjScore": 536,
        "zjRank": 132609,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 475,
        "gzPhysicsRank": 81164
      },
      {
        "name": "临床医学",
        "zjScore": 543,
        "zjRank": 124689,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 532,
        "gzPhysicsRank": 40088
      },
      {
        "name": "数据科学与大数据技术",
        "zjScore": 551,
        "zjRank": 113710,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 512,
        "gzPhysicsRank": 53198
      },
      {
        "name": "财务管理",
        "zjScore": 577,
        "zjRank": 81669,
        "gzHistoryScore": 522,
        "gzHistoryRank": 11031,
        "gzPhysicsScore": 504,
        "gzPhysicsRank": 58479
      },
      {
        "name": "电子商务",
        "zjScore": 569,
        "zjRank": 91002,
        "gzHistoryScore": 500,
        "gzHistoryRank": 16435,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "旅游管理",
        "zjScore": 570,
        "zjRank": 90037,
        "gzHistoryScore": 491,
        "gzHistoryRank": 18992,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "工业设计",
        "zjScore": 547,
        "zjRank": 119349,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 494,
        "gzPhysicsRank": 65559
      },
      {
        "name": "智能制造工程",
        "zjScore": 549,
        "zjRank": 116179,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 509,
        "gzPhysicsRank": 55095
      },
      {
        "name": "微电子科学与工程",
        "zjScore": 548,
        "zjRank": 117407,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 509,
        "gzPhysicsRank": 55039
      },
      {
        "name": "汉语言文学",
        "zjScore": 580,
        "zjRank": 78096,
        "gzHistoryScore": 524,
        "gzHistoryRank": 10669,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "英语(少数民族班)",
        "zjScore": 569,
        "zjRank": 91832,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 514,
        "gzPhysicsRank": 51387
      },
      {
        "name": "汉语言文学(少数民族班)(师范)",
        "zjScore": 571,
        "zjRank": 89271,
        "gzHistoryScore": 524,
        "gzHistoryRank": 10669,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "思想政治教育(少数民族班)(师范)",
        "zjScore": 568,
        "zjRank": 93206,
        "gzHistoryScore": 522,
        "gzHistoryRank": 11056,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "护理学(少数民族班)",
        "zjScore": 534,
        "zjRank": 135311,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 475,
        "gzPhysicsRank": 81164
      },
      {
        "name": "财务管理(少数民族班)",
        "zjScore": 571,
        "zjRank": 89338,
        "gzHistoryScore": 522,
        "gzHistoryRank": 11031,
        "gzPhysicsScore": 504,
        "gzPhysicsRank": 58479
      },
      {
        "name": "电子商务(少数民族班)",
        "zjScore": 567,
        "zjRank": 94443,
        "gzHistoryScore": 500,
        "gzHistoryRank": 16435,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "旅游管理(少数民族班)",
        "zjScore": 564,
        "zjRank": 97813,
        "gzHistoryScore": 491,
        "gzHistoryRank": 18992,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "汉语言文学(少数民族班)",
        "zjScore": 570,
        "zjRank": 90877,
        "gzHistoryScore": 524,
        "gzHistoryRank": 10669,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      }
    ]
  },
  {
    "name": "台州学院",
    "region": "浙江",
    "city": "台州",
    "type": "普通本科",
    "tags": "",
    "zj": 494,
    "zjRank": null,
    "gzHistory": 495,
    "gzHistoryRank": 17716,
    "gzPhysics": 465,
    "gzPhysicsRank": 90448,
    "majors": [
      {
        "name": "汉语言文学",
        "zjScore": 581,
        "zjRank": 75984,
        "gzHistoryScore": 529,
        "gzHistoryRank": 9481,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "汉语言文学(师范)",
        "zjScore": 583,
        "zjRank": 74402,
        "gzHistoryScore": 529,
        "gzHistoryRank": 9481,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "历史学(师范)",
        "zjScore": 577,
        "zjRank": 81067,
        "gzHistoryScore": 516,
        "gzHistoryRank": 12339,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "网络与新媒体",
        "zjScore": 575,
        "zjRank": 84294,
        "gzHistoryScore": 517,
        "gzHistoryRank": 12077,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "国际经济与贸易",
        "zjScore": 573,
        "zjRank": 86788,
        "gzHistoryScore": 512,
        "gzHistoryRank": 13328,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "计算机科学与技术",
        "zjScore": 558,
        "zjRank": 105235,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 528,
        "gzPhysicsRank": 42438
      },
      {
        "name": "数学与应用数学(师范)",
        "zjScore": 548,
        "zjRank": 118219,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 502,
        "gzPhysicsRank": 59906
      },
      {
        "name": "电子信息工程",
        "zjScore": 555,
        "zjRank": 108600,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 523,
        "gzPhysicsRank": 45683
      },
      {
        "name": "数据科学与大数据技术",
        "zjScore": 556,
        "zjRank": 107809,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 516,
        "gzPhysicsRank": 50406
      },
      {
        "name": "网络空间安全",
        "zjScore": 555,
        "zjRank": 109384,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 516,
        "gzPhysicsRank": 50511
      },
      {
        "name": "生物科学",
        "zjScore": 544,
        "zjRank": 122906,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 475,
        "gzPhysicsRank": 81206
      },
      {
        "name": "环境工程",
        "zjScore": 545,
        "zjRank": 121639,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 476,
        "gzPhysicsRank": 80795
      },
      {
        "name": "制药工程",
        "zjScore": 547,
        "zjRank": 119502,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 482,
        "gzPhysicsRank": 75168
      },
      {
        "name": "高分子材料与工程",
        "zjScore": 549,
        "zjRank": 116495,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 498,
        "gzPhysicsRank": 62827
      },
      {
        "name": "学前教育(师范)",
        "zjScore": 569,
        "zjRank": 92066,
        "gzHistoryScore": 495,
        "gzHistoryRank": 17716,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "机械设计制造及其自动化",
        "zjScore": 559,
        "zjRank": 103948,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 523,
        "gzPhysicsRank": 45785
      },
      {
        "name": "无人驾驶航空器系统工程",
        "zjScore": 560,
        "zjRank": 103143,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 514,
        "gzPhysicsRank": 51732
      },
      {
        "name": "智能制造工程",
        "zjScore": 556,
        "zjRank": 107659,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 516,
        "gzPhysicsRank": 50196
      },
      {
        "name": "给排水科学与工程",
        "zjScore": 545,
        "zjRank": 121370,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 465,
        "gzPhysicsRank": 90448
      },
      {
        "name": "智能建造",
        "zjScore": 544,
        "zjRank": 122641,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 481,
        "gzPhysicsRank": 76278
      },
      {
        "name": "康复治疗学",
        "zjScore": 542,
        "zjRank": 125230,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 495,
        "gzPhysicsRank": 65104
      },
      {
        "name": "口腔医学",
        "zjScore": 562,
        "zjRank": 99706,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 538,
        "gzPhysicsRank": 37056
      },
      {
        "name": "材料科学与工程",
        "zjScore": 550,
        "zjRank": 115272,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 502,
        "gzPhysicsRank": 59531
      },
      {
        "name": "材料物理",
        "zjScore": 549,
        "zjRank": 116677,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 497,
        "gzPhysicsRank": 63842
      },
      {
        "name": "生物制药",
        "zjScore": 547,
        "zjRank": 119723,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 476,
        "gzPhysicsRank": 80159
      },
      {
        "name": "药学",
        "zjScore": 549,
        "zjRank": 116342,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 487,
        "gzPhysicsRank": 71409
      },
      {
        "name": "环境生态工程(中外合作办学)",
        "zjScore": 494,
        "zjRank": null,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 472,
        "gzPhysicsRank": 84342
      },
      {
        "name": "生物科学(中外合作办学)",
        "zjScore": 494,
        "zjRank": null,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 475,
        "gzPhysicsRank": 81206
      },
      {
        "name": "应用化学(中外合作办学)",
        "zjScore": 494,
        "zjRank": null,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 481,
        "gzPhysicsRank": 76397
      }
    ]
  },
  {
    "name": "嘉兴南湖学院",
    "region": "浙江",
    "city": "嘉兴",
    "type": "普通本科",
    "tags": "",
    "zj": 550,
    "zjRank": 115406,
    "gzHistory": 507,
    "gzHistoryRank": 14319,
    "gzPhysics": 489,
    "gzPhysicsRank": 69692,
    "majors": [
      {
        "name": "法学",
        "zjScore": 585,
        "zjRank": 72159,
        "gzHistoryScore": 542,
        "gzHistoryRank": 7271,
        "gzPhysicsScore": 557,
        "gzPhysicsRank": 27311
      },
      {
        "name": "汉语言文学",
        "zjScore": 579,
        "zjRank": 79523,
        "gzHistoryScore": 558,
        "gzHistoryRank": 5084,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "经济学",
        "zjScore": 575,
        "zjRank": 83922,
        "gzHistoryScore": 523,
        "gzHistoryRank": 10749,
        "gzPhysicsScore": 508,
        "gzPhysicsRank": 55635
      },
      {
        "name": "金融学",
        "zjScore": 574,
        "zjRank": 85472,
        "gzHistoryScore": 517,
        "gzHistoryRank": 12132,
        "gzPhysicsScore": 508,
        "gzPhysicsRank": 55413
      },
      {
        "name": "工商管理(数智化管理方向)",
        "zjScore": 575,
        "zjRank": 84372,
        "gzHistoryScore": 510,
        "gzHistoryRank": 13782,
        "gzPhysicsScore": 504,
        "gzPhysicsRank": 58377
      },
      {
        "name": "会计学",
        "zjScore": 579,
        "zjRank": 79351,
        "gzHistoryScore": 531,
        "gzHistoryRank": 9228,
        "gzPhysicsScore": 533,
        "gzPhysicsRank": 39880
      },
      {
        "name": "人力资源管理",
        "zjScore": 573,
        "zjRank": 86297,
        "gzHistoryScore": 517,
        "gzHistoryRank": 12091,
        "gzPhysicsScore": 508,
        "gzPhysicsRank": 55839
      },
      {
        "name": "跨境电子商务",
        "zjScore": 574,
        "zjRank": 84692,
        "gzHistoryScore": 507,
        "gzHistoryRank": 14319,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "智能制造工程",
        "zjScore": 555,
        "zjRank": 109065,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 530,
        "gzPhysicsRank": 41775
      },
      {
        "name": "电气工程及其自动化",
        "zjScore": 564,
        "zjRank": 97639,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 541,
        "gzPhysicsRank": 35254
      },
      {
        "name": "自动化",
        "zjScore": 558,
        "zjRank": 105679,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 531,
        "gzPhysicsRank": 41151
      },
      {
        "name": "人工智能",
        "zjScore": 554,
        "zjRank": 109994,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 524,
        "gzPhysicsRank": 45260
      },
      {
        "name": "计算机科学与技术",
        "zjScore": 555,
        "zjRank": 109127,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 526,
        "gzPhysicsRank": 43761
      },
      {
        "name": "大数据管理与应用",
        "zjScore": 552,
        "zjRank": 112344,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 522,
        "gzPhysicsRank": 46512
      },
      {
        "name": "工业设计",
        "zjScore": 558,
        "zjRank": 104685,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 507,
        "gzPhysicsRank": 56115
      },
      {
        "name": "服装设计与工程",
        "zjScore": 575,
        "zjRank": 84374,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 498,
        "gzPhysicsRank": 62872
      },
      {
        "name": "工程造价",
        "zjScore": 550,
        "zjRank": 115406,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 489,
        "gzPhysicsRank": 69692
      },
      {
        "name": "新能源材料与器件",
        "zjScore": 556,
        "zjRank": 107933,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 518,
        "gzPhysicsRank": 48958
      },
      {
        "name": "化学工程与工艺",
        "zjScore": 553,
        "zjRank": 111143,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 506,
        "gzPhysicsRank": 57236
      },
      {
        "name": "环境工程",
        "zjScore": 551,
        "zjRank": 114134,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 494,
        "gzPhysicsRank": 65943
      },
      {
        "name": "生物工程",
        "zjScore": 550,
        "zjRank": 114976,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 496,
        "gzPhysicsRank": 64406
      }
    ]
  },
  {
    "name": "嘉兴大学",
    "region": "浙江",
    "city": "嘉兴",
    "type": "普通本科",
    "tags": "",
    "zj": 562,
    "zjRank": 99830,
    "gzHistory": 521,
    "gzHistoryRank": 11072,
    "gzPhysics": 499,
    "gzPhysicsRank": 62005,
    "majors": [
      {
        "name": "经济学",
        "zjScore": 585,
        "zjRank": 72071,
        "gzHistoryScore": 535,
        "gzHistoryRank": 8375,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "数字经济",
        "zjScore": 578,
        "zjRank": 79826,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 532,
        "gzPhysicsRank": 40288
      },
      {
        "name": "跨境电子商务",
        "zjScore": 580,
        "zjRank": 77478,
        "gzHistoryScore": 534,
        "gzHistoryRank": 8612,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "会计学",
        "zjScore": 592,
        "zjRank": 63256,
        "gzHistoryScore": 552,
        "gzHistoryRank": 5883,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "工商管理",
        "zjScore": 582,
        "zjRank": 75730,
        "gzHistoryScore": 538,
        "gzHistoryRank": 7878,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "中国共产党历史",
        "zjScore": 593,
        "zjRank": 62581,
        "gzHistoryScore": 521,
        "gzHistoryRank": 11072,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "机器人工程",
        "zjScore": 581,
        "zjRank": 76426,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 552,
        "gzPhysicsRank": 29868
      },
      {
        "name": "电气工程及其自动化",
        "zjScore": 584,
        "zjRank": 72635,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 576,
        "gzPhysicsRank": 19545
      },
      {
        "name": "智能制造工程",
        "zjScore": 582,
        "zjRank": 74857,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 554,
        "gzPhysicsRank": 28946
      },
      {
        "name": "电子信息工程",
        "zjScore": 581,
        "zjRank": 77156,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 566,
        "gzPhysicsRank": 23307
      },
      {
        "name": "通信工程",
        "zjScore": 580,
        "zjRank": 77597,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 555,
        "gzPhysicsRank": 28581
      },
      {
        "name": "计算机科学与技术",
        "zjScore": 579,
        "zjRank": 78632,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 563,
        "gzPhysicsRank": 24849
      },
      {
        "name": "应用统计学",
        "zjScore": 578,
        "zjRank": 80827,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 547,
        "gzPhysicsRank": 32402
      },
      {
        "name": "金融数学",
        "zjScore": 575,
        "zjRank": 83896,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 527,
        "gzPhysicsRank": 43154
      },
      {
        "name": "数据科学与大数据技术",
        "zjScore": 580,
        "zjRank": 77498,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 567,
        "gzPhysicsRank": 22890
      },
      {
        "name": "临床医学",
        "zjScore": 562,
        "zjRank": 99830,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 550,
        "gzPhysicsRank": 30944
      },
      {
        "name": "护理学",
        "zjScore": 584,
        "zjRank": 73261,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 499,
        "gzPhysicsRank": 62005
      },
      {
        "name": "麻醉学",
        "zjScore": 570,
        "zjRank": 89704,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 543,
        "gzPhysicsRank": 34412
      },
      {
        "name": "新能源材料与器件",
        "zjScore": 580,
        "zjRank": 77410,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 547,
        "gzPhysicsRank": 32314
      },
      {
        "name": "汉语言文学",
        "zjScore": 587,
        "zjRank": 69512,
        "gzHistoryScore": 540,
        "gzHistoryRank": 7663,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "知识产权",
        "zjScore": 588,
        "zjRank": 68169,
        "gzHistoryScore": 545,
        "gzHistoryRank": 6917,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "英语",
        "zjScore": 580,
        "zjRank": 78022,
        "gzHistoryScore": 536,
        "gzHistoryRank": 8334,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "小学教育(师范)",
        "zjScore": 582,
        "zjRank": 75429,
        "gzHistoryScore": 525,
        "gzHistoryRank": 10370,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "经济学(省身实验班)",
        "zjScore": 592,
        "zjRank": 63574,
        "gzHistoryScore": 535,
        "gzHistoryRank": 8375,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "会计学(省身实验班)",
        "zjScore": 601,
        "zjRank": 53372,
        "gzHistoryScore": 552,
        "gzHistoryRank": 5883,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "电子信息工程(省身实验班)",
        "zjScore": 586,
        "zjRank": 70687,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 566,
        "gzPhysicsRank": 23307
      },
      {
        "name": "计算机科学与技术(省身实验班)",
        "zjScore": 586,
        "zjRank": 70606,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 563,
        "gzPhysicsRank": 24849
      },
      {
        "name": "临床医学(省身实验班)",
        "zjScore": 577,
        "zjRank": 81287,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 550,
        "gzPhysicsRank": 30944
      }
    ]
  },
  {
    "name": "宁波工程学院",
    "region": "浙江",
    "city": "宁波",
    "type": "普通本科",
    "tags": "",
    "zj": 548,
    "zjRank": 118023,
    "gzHistory": null,
    "gzHistoryRank": null,
    "gzPhysics": 485,
    "gzPhysicsRank": 72885,
    "majors": [
      {
        "name": "电子信息工程",
        "zjScore": 565,
        "zjRank": 95909,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 532,
        "gzPhysicsRank": 40627
      },
      {
        "name": "电气工程及其自动化",
        "zjScore": 571,
        "zjRank": 88910,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 544,
        "gzPhysicsRank": 33811
      },
      {
        "name": "工业智能",
        "zjScore": 559,
        "zjRank": 103611,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 509,
        "gzPhysicsRank": 54823
      },
      {
        "name": "交通工程",
        "zjScore": 555,
        "zjRank": 109118,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 497,
        "gzPhysicsRank": 63300
      },
      {
        "name": "工程管理",
        "zjScore": 551,
        "zjRank": 113873,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 485,
        "gzPhysicsRank": 72885
      },
      {
        "name": "智能建造",
        "zjScore": 554,
        "zjRank": 110185,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 500,
        "gzPhysicsRank": 61538
      },
      {
        "name": "建筑环境与能源应用工程",
        "zjScore": 555,
        "zjRank": 109055,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 486,
        "gzPhysicsRank": 72218
      },
      {
        "name": "机械设计制造及其自动化",
        "zjScore": 566,
        "zjRank": 94700,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 529,
        "gzPhysicsRank": 42287
      },
      {
        "name": "机械设计制造及其自动化(中外合作办学)",
        "zjScore": 553,
        "zjRank": 111119,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 529,
        "gzPhysicsRank": 42287
      },
      {
        "name": "智能制造工程",
        "zjScore": 565,
        "zjRank": 96211,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 526,
        "gzPhysicsRank": 43787
      },
      {
        "name": "汽车服务工程",
        "zjScore": 556,
        "zjRank": 107479,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 505,
        "gzPhysicsRank": 57514
      },
      {
        "name": "车辆工程",
        "zjScore": 561,
        "zjRank": 101150,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 519,
        "gzPhysicsRank": 48184
      },
      {
        "name": "化学工程与工艺",
        "zjScore": 560,
        "zjRank": 102529,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 493,
        "gzPhysicsRank": 66662
      },
      {
        "name": "油气储运工程",
        "zjScore": 558,
        "zjRank": 104875,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 514,
        "gzPhysicsRank": 51678
      },
      {
        "name": "应用化学",
        "zjScore": 558,
        "zjRank": 105425,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 499,
        "gzPhysicsRank": 62190
      },
      {
        "name": "安全工程",
        "zjScore": 556,
        "zjRank": 107595,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 493,
        "gzPhysicsRank": 66697
      },
      {
        "name": "材料科学与工程",
        "zjScore": 561,
        "zjRank": 101981,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 502,
        "gzPhysicsRank": 60027
      },
      {
        "name": "金融工程",
        "zjScore": 549,
        "zjRank": 116439,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 497,
        "gzPhysicsRank": 63784
      },
      {
        "name": "信息与计算科学",
        "zjScore": 561,
        "zjRank": 100962,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 515,
        "gzPhysicsRank": 50740
      },
      {
        "name": "信息与计算科学(中外合作办学)",
        "zjScore": 548,
        "zjRank": 118023,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 515,
        "gzPhysicsRank": 50740
      },
      {
        "name": "应用统计学",
        "zjScore": 559,
        "zjRank": 103995,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 503,
        "gzPhysicsRank": 59381
      },
      {
        "name": "金融科技",
        "zjScore": 553,
        "zjRank": 111276,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 488,
        "gzPhysicsRank": 70741
      },
      {
        "name": "机器人工程",
        "zjScore": 562,
        "zjRank": 100088,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 522,
        "gzPhysicsRank": 46205
      },
      {
        "name": "智能交互设计",
        "zjScore": 559,
        "zjRank": 103464,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 514,
        "gzPhysicsRank": 51803
      },
      {
        "name": "新能源科学与工程",
        "zjScore": 560,
        "zjRank": 102200,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 530,
        "gzPhysicsRank": 41751
      },
      {
        "name": "储能科学与工程",
        "zjScore": 559,
        "zjRank": 103827,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 528,
        "gzPhysicsRank": 42640
      },
      {
        "name": "新能源材料与器件",
        "zjScore": 559,
        "zjRank": 104092,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 514,
        "gzPhysicsRank": 51385
      },
      {
        "name": "人工智能",
        "zjScore": 566,
        "zjRank": 95379,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 530,
        "gzPhysicsRank": 41553
      }
    ]
  },
  {
    "name": "浙大宁波理工学院",
    "region": "浙江",
    "city": "宁波",
    "type": "普通本科",
    "tags": "",
    "zj": 563,
    "zjRank": 98600,
    "gzHistory": null,
    "gzHistoryRank": null,
    "gzPhysics": 482,
    "gzPhysicsRank": 75576,
    "majors": [
      {
        "name": "材料科学与工程",
        "zjScore": 572,
        "zjRank": 87680,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 530,
        "gzPhysicsRank": 41345
      },
      {
        "name": "高分子材料与工程",
        "zjScore": 570,
        "zjRank": 89688,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 523,
        "gzPhysicsRank": 45798
      },
      {
        "name": "机械设计制造及其自动化",
        "zjScore": 578,
        "zjRank": 79882,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 544,
        "gzPhysicsRank": 33661
      },
      {
        "name": "智能制造工程",
        "zjScore": 576,
        "zjRank": 82860,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 538,
        "gzPhysicsRank": 36810
      },
      {
        "name": "能源与环境系统工程",
        "zjScore": 569,
        "zjRank": 91560,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 525,
        "gzPhysicsRank": 44552
      },
      {
        "name": "电气工程及其自动化",
        "zjScore": 580,
        "zjRank": 77608,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 562,
        "gzPhysicsRank": 25431
      },
      {
        "name": "电子信息工程",
        "zjScore": 575,
        "zjRank": 83448,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 542,
        "gzPhysicsRank": 34784
      },
      {
        "name": "自动化",
        "zjScore": 578,
        "zjRank": 80518,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 549,
        "gzPhysicsRank": 31330
      },
      {
        "name": "信息与计算科学",
        "zjScore": 572,
        "zjRank": 87717,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 531,
        "gzPhysicsRank": 40818
      },
      {
        "name": "计算机科学与技术",
        "zjScore": 576,
        "zjRank": 82796,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 547,
        "gzPhysicsRank": 32365
      },
      {
        "name": "数据科学与大数据技术",
        "zjScore": 574,
        "zjRank": 84599,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 552,
        "gzPhysicsRank": 29947
      },
      {
        "name": "智能科学与技术",
        "zjScore": 576,
        "zjRank": 82661,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 542,
        "gzPhysicsRank": 34733
      },
      {
        "name": "土木工程",
        "zjScore": 563,
        "zjRank": 98600,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 482,
        "gzPhysicsRank": 75576
      },
      {
        "name": "智能建造",
        "zjScore": 566,
        "zjRank": 94853,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 506,
        "gzPhysicsRank": 57272
      },
      {
        "name": "化学工程与工艺",
        "zjScore": 567,
        "zjRank": 94358,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 513,
        "gzPhysicsRank": 52501
      },
      {
        "name": "生物工程",
        "zjScore": 565,
        "zjRank": 96009,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 503,
        "gzPhysicsRank": 59296
      },
      {
        "name": "工业设计",
        "zjScore": 570,
        "zjRank": 90023,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 519,
        "gzPhysicsRank": 48319
      },
      {
        "name": "智能交互设计",
        "zjScore": 572,
        "zjRank": 87120,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 523,
        "gzPhysicsRank": 45772
      }
    ]
  },
  {
    "name": "浙江万里学院",
    "region": "浙江",
    "city": "宁波",
    "type": "普通本科",
    "tags": "",
    "zj": 535,
    "zjRank": 134026,
    "gzHistory": 468,
    "gzHistoryRank": 26765,
    "gzPhysics": 437,
    "gzPhysicsRank": 117445,
    "majors": [
      {
        "name": "电气工程及其自动化",
        "zjScore": 557,
        "zjRank": 106252,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 519,
        "gzPhysicsRank": 48553
      },
      {
        "name": "新能源材料与器件",
        "zjScore": 545,
        "zjRank": 121249,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 459,
        "gzPhysicsRank": 96343
      },
      {
        "name": "物联网工程",
        "zjScore": 544,
        "zjRank": 123107,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 465,
        "gzPhysicsRank": 90375
      },
      {
        "name": "电子信息工程",
        "zjScore": 550,
        "zjRank": 115392,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 491,
        "gzPhysicsRank": 68309
      },
      {
        "name": "网络空间安全",
        "zjScore": 544,
        "zjRank": 122478,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 462,
        "gzPhysicsRank": 93604
      },
      {
        "name": "人工智能",
        "zjScore": 546,
        "zjRank": 119960,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 464,
        "gzPhysicsRank": 91299
      },
      {
        "name": "计算机科学与技术",
        "zjScore": 547,
        "zjRank": 118786,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 474,
        "gzPhysicsRank": 82251
      },
      {
        "name": "软件工程",
        "zjScore": 545,
        "zjRank": 121294,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 494,
        "gzPhysicsRank": 65593
      },
      {
        "name": "数据科学与大数据技术",
        "zjScore": 545,
        "zjRank": 121186,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 474,
        "gzPhysicsRank": 82478
      },
      {
        "name": "统计学",
        "zjScore": 541,
        "zjRank": 127189,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 453,
        "gzPhysicsRank": 101825
      },
      {
        "name": "法学",
        "zjScore": 574,
        "zjRank": 84798,
        "gzHistoryScore": 523,
        "gzHistoryRank": 10698,
        "gzPhysicsScore": 492,
        "gzPhysicsRank": 67158
      },
      {
        "name": "国际经济与贸易",
        "zjScore": 565,
        "zjRank": 96361,
        "gzHistoryScore": 479,
        "gzHistoryRank": 23025,
        "gzPhysicsScore": 469,
        "gzPhysicsRank": 87262
      },
      {
        "name": "会计学",
        "zjScore": 573,
        "zjRank": 87070,
        "gzHistoryScore": 491,
        "gzHistoryRank": 18859,
        "gzPhysicsScore": 479,
        "gzPhysicsRank": 77696
      },
      {
        "name": "金融学",
        "zjScore": 566,
        "zjRank": 95278,
        "gzHistoryScore": 473,
        "gzHistoryRank": 24818,
        "gzPhysicsScore": 462,
        "gzPhysicsRank": 93128
      },
      {
        "name": "生物工程类",
        "zjScore": 535,
        "zjRank": 134026,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 437,
        "gzPhysicsRank": 117445
      },
      {
        "name": "生物技术",
        "zjScore": 537,
        "zjRank": 131864,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 452,
        "gzPhysicsRank": 102803
      },
      {
        "name": "环境科学与工程类",
        "zjScore": 535,
        "zjRank": 134129,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 444,
        "gzPhysicsRank": 110273
      },
      {
        "name": "食品质量与安全",
        "zjScore": 540,
        "zjRank": 128266,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 458,
        "gzPhysicsRank": 96623
      },
      {
        "name": "商务英语",
        "zjScore": 563,
        "zjRank": 99541,
        "gzHistoryScore": 468,
        "gzHistoryRank": 26765,
        "gzPhysicsScore": 456,
        "gzPhysicsRank": 99277
      },
      {
        "name": "英语",
        "zjScore": 563,
        "zjRank": 99157,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 455,
        "gzPhysicsRank": 99667
      },
      {
        "name": "新闻学",
        "zjScore": 563,
        "zjRank": 99426,
        "gzHistoryScore": 482,
        "gzHistoryRank": 21907,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "网络与新媒体",
        "zjScore": 565,
        "zjRank": 96752,
        "gzHistoryScore": 500,
        "gzHistoryRank": 16330,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "电子商务",
        "zjScore": 563,
        "zjRank": 99434,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 453,
        "gzPhysicsRank": 102242
      },
      {
        "name": "数字经济",
        "zjScore": 539,
        "zjRank": 128987,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 458,
        "gzPhysicsRank": 97544
      },
      {
        "name": "工商管理",
        "zjScore": 568,
        "zjRank": 93164,
        "gzHistoryScore": 478,
        "gzHistoryRank": 23158,
        "gzPhysicsScore": 449,
        "gzPhysicsRank": 105984
      },
      {
        "name": "智能影像工程",
        "zjScore": 538,
        "zjRank": 130274,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 453,
        "gzPhysicsRank": 102092
      }
    ]
  },
  {
    "name": "中国计量大学",
    "region": "浙江",
    "city": "杭州",
    "type": "普通本科",
    "tags": "",
    "zj": 584,
    "zjRank": 72802,
    "gzHistory": null,
    "gzHistoryRank": null,
    "gzPhysics": 549,
    "gzPhysicsRank": 31182,
    "majors": [
      {
        "name": "测控技术与仪器(量新拔尖人才创新班)",
        "zjScore": 626,
        "zjRank": 28797,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 590,
        "gzPhysicsRank": 14439
      },
      {
        "name": "自动化(量新拔尖人才创新班)",
        "zjScore": 622,
        "zjRank": 31756,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 585,
        "gzPhysicsRank": 16301
      },
      {
        "name": "光电信息科学与工程(量新拔尖人才创新班)",
        "zjScore": 623,
        "zjRank": 30823,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 582,
        "gzPhysicsRank": 17177
      },
      {
        "name": "自动化",
        "zjScore": 610,
        "zjRank": 43329,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 585,
        "gzPhysicsRank": 16301
      },
      {
        "name": "电气工程及其自动化",
        "zjScore": 610,
        "zjRank": 42838,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 594,
        "gzPhysicsRank": 13213
      },
      {
        "name": "机械设计制造及其自动化",
        "zjScore": 609,
        "zjRank": 44464,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 586,
        "gzPhysicsRank": 15746
      },
      {
        "name": "机器人工程",
        "zjScore": 610,
        "zjRank": 43414,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 582,
        "gzPhysicsRank": 17346
      },
      {
        "name": "测控技术与仪器",
        "zjScore": 612,
        "zjRank": 41461,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 590,
        "gzPhysicsRank": 14439
      },
      {
        "name": "智能感知工程",
        "zjScore": 607,
        "zjRank": 46157,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 579,
        "gzPhysicsRank": 18482
      },
      {
        "name": "电子信息工程",
        "zjScore": 607,
        "zjRank": 46112,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 587,
        "gzPhysicsRank": 15454
      },
      {
        "name": "通信工程",
        "zjScore": 605,
        "zjRank": 48569,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 586,
        "gzPhysicsRank": 15993
      },
      {
        "name": "计算机科学与技术",
        "zjScore": 604,
        "zjRank": 49370,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 598,
        "gzPhysicsRank": 11834
      },
      {
        "name": "人工智能",
        "zjScore": 604,
        "zjRank": 49796,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 580,
        "gzPhysicsRank": 17779
      },
      {
        "name": "光电信息科学与工程",
        "zjScore": 608,
        "zjRank": 45093,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 582,
        "gzPhysicsRank": 17177
      },
      {
        "name": "电子科学与技术",
        "zjScore": 606,
        "zjRank": 47718,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 581,
        "gzPhysicsRank": 17591
      },
      {
        "name": "微电子科学与工程",
        "zjScore": 608,
        "zjRank": 45404,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 585,
        "gzPhysicsRank": 16013
      },
      {
        "name": "光电信息材料与器件",
        "zjScore": 608,
        "zjRank": 45745,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 576,
        "gzPhysicsRank": 19286
      },
      {
        "name": "材料科学与工程",
        "zjScore": 602,
        "zjRank": 51677,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 563,
        "gzPhysicsRank": 24867
      },
      {
        "name": "应用化学",
        "zjScore": 600,
        "zjRank": 54221,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 557,
        "gzPhysicsRank": 27581
      },
      {
        "name": "能源与动力工程",
        "zjScore": 607,
        "zjRank": 46130,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 579,
        "gzPhysicsRank": 18193
      },
      {
        "name": "环境工程",
        "zjScore": 600,
        "zjRank": 54339,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 551,
        "gzPhysicsRank": 30445
      },
      {
        "name": "安全工程",
        "zjScore": 600,
        "zjRank": 54245,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 561,
        "gzPhysicsRank": 25707
      },
      {
        "name": "数学与应用数学",
        "zjScore": 603,
        "zjRank": 50486,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 562,
        "gzPhysicsRank": 25132
      },
      {
        "name": "应用物理学(含声学方向)",
        "zjScore": 603,
        "zjRank": 50387,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 568,
        "gzPhysicsRank": 22536
      },
      {
        "name": "数据科学与大数据技术",
        "zjScore": 603,
        "zjRank": 50331,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 582,
        "gzPhysicsRank": 17307
      },
      {
        "name": "食品质量与安全",
        "zjScore": 601,
        "zjRank": 52635,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 564,
        "gzPhysicsRank": 24358
      },
      {
        "name": "生物工程",
        "zjScore": 598,
        "zjRank": 56054,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 557,
        "gzPhysicsRank": 27470
      },
      {
        "name": "药学",
        "zjScore": 598,
        "zjRank": 56232,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 549,
        "gzPhysicsRank": 31182
      },
      {
        "name": "卫生检验与检疫",
        "zjScore": 598,
        "zjRank": 56155,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 569,
        "gzPhysicsRank": 22242
      },
      {
        "name": "工业设计",
        "zjScore": 602,
        "zjRank": 51596,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 558,
        "gzPhysicsRank": 26902
      },
      {
        "name": "质量管理工程",
        "zjScore": 606,
        "zjRank": 47519,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 581,
        "gzPhysicsRank": 17459
      },
      {
        "name": "工业工程",
        "zjScore": 602,
        "zjRank": 52221,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 563,
        "gzPhysicsRank": 24750
      },
      {
        "name": "标准化工程",
        "zjScore": 602,
        "zjRank": 51534,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 570,
        "gzPhysicsRank": 21840
      },
      {
        "name": "信息管理与信息系统",
        "zjScore": 603,
        "zjRank": 50429,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 568,
        "gzPhysicsRank": 22465
      },
      {
        "name": "自动化(中外合作办学)",
        "zjScore": 588,
        "zjRank": 67836,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 585,
        "gzPhysicsRank": 16301
      },
      {
        "name": "机械设计制造及其自动化(中外合作办学)",
        "zjScore": 585,
        "zjRank": 71728,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 586,
        "gzPhysicsRank": 15746
      },
      {
        "name": "人工智能(中外合作办学)",
        "zjScore": 584,
        "zjRank": 72802,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 580,
        "gzPhysicsRank": 17779
      }
    ]
  },
  {
    "name": "杭州医学院",
    "region": "浙江",
    "city": "杭州",
    "type": "普通本科",
    "tags": "",
    "zj": 539,
    "zjRank": 129165,
    "gzHistory": null,
    "gzHistoryRank": null,
    "gzPhysics": 470,
    "gzPhysicsRank": 86029,
    "majors": [
      {
        "name": "精神医学",
        "zjScore": 560,
        "zjRank": 102709,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 510,
        "gzPhysicsRank": 54424
      },
      {
        "name": "医学影像学",
        "zjScore": 558,
        "zjRank": 104871,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 540,
        "gzPhysicsRank": 35649
      },
      {
        "name": "医学影像技术",
        "zjScore": 548,
        "zjRank": 118077,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 516,
        "gzPhysicsRank": 50458
      },
      {
        "name": "生物医药数据科学",
        "zjScore": 551,
        "zjRank": 113750,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 506,
        "gzPhysicsRank": 57019
      },
      {
        "name": "口腔医学",
        "zjScore": 586,
        "zjRank": 70940,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 564,
        "gzPhysicsRank": 24298
      },
      {
        "name": "预防医学",
        "zjScore": 543,
        "zjRank": 124565,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 495,
        "gzPhysicsRank": 65244
      },
      {
        "name": "卫生检验与检疫",
        "zjScore": 545,
        "zjRank": 121591,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 492,
        "gzPhysicsRank": 67222
      },
      {
        "name": "生物技术",
        "zjScore": 549,
        "zjRank": 116247,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 499,
        "gzPhysicsRank": 62097
      },
      {
        "name": "药学",
        "zjScore": 550,
        "zjRank": 115256,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 526,
        "gzPhysicsRank": 43997
      },
      {
        "name": "护理学",
        "zjScore": 540,
        "zjRank": 127976,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 505,
        "gzPhysicsRank": 57842
      },
      {
        "name": "助产学",
        "zjScore": 539,
        "zjRank": 129165,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 495,
        "gzPhysicsRank": 65352
      },
      {
        "name": "康复治疗学",
        "zjScore": 547,
        "zjRank": 119610,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 505,
        "gzPhysicsRank": 57873
      },
      {
        "name": "智能医学工程",
        "zjScore": 557,
        "zjRank": 105971,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 508,
        "gzPhysicsRank": 55353
      },
      {
        "name": "生物医学工程",
        "zjScore": 557,
        "zjRank": 106359,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 510,
        "gzPhysicsRank": 54224
      },
      {
        "name": "生物统计学",
        "zjScore": 545,
        "zjRank": 121217,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 470,
        "gzPhysicsRank": 86029
      }
    ]
  },
  {
    "name": "杭州师范大学",
    "region": "浙江",
    "city": "杭州",
    "type": "普通本科",
    "tags": "",
    "zj": 585,
    "zjRank": 71374,
    "gzHistory": 531,
    "gzHistoryRank": 9245,
    "gzPhysics": 521,
    "gzPhysicsRank": 47050,
    "majors": [
      {
        "name": "金融工程",
        "zjScore": 598,
        "zjRank": 56330,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 534,
        "gzPhysicsRank": 39170
      },
      {
        "name": "数字经济",
        "zjScore": 600,
        "zjRank": 53783,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 538,
        "gzPhysicsRank": 37098
      },
      {
        "name": "电子商务(数字商务创新实验班)",
        "zjScore": 599,
        "zjRank": 55647,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 545,
        "gzPhysicsRank": 33470
      },
      {
        "name": "大数据管理与应用",
        "zjScore": 605,
        "zjRank": 49077,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 561,
        "gzPhysicsRank": 25709
      },
      {
        "name": "小学教育(师范)",
        "zjScore": 611,
        "zjRank": 42506,
        "gzHistoryScore": 572,
        "gzHistoryRank": 3616,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "应用心理学",
        "zjScore": 592,
        "zjRank": 63038,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 545,
        "gzPhysicsRank": 33251
      },
      {
        "name": "教育技术学(师范)",
        "zjScore": 596,
        "zjRank": 58237,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 533,
        "gzPhysicsRank": 39898
      },
      {
        "name": "数学与应用数学(师范)",
        "zjScore": 596,
        "zjRank": 58163,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 576,
        "gzPhysicsRank": 19295
      },
      {
        "name": "数据科学与大数据技术",
        "zjScore": 608,
        "zjRank": 45444,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 571,
        "gzPhysicsRank": 21556
      },
      {
        "name": "物理学(师范)",
        "zjScore": 593,
        "zjRank": 61891,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 551,
        "gzPhysicsRank": 30280
      },
      {
        "name": "科学教育(师范)",
        "zjScore": 593,
        "zjRank": 62041,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 532,
        "gzPhysicsRank": 40595
      },
      {
        "name": "化学类",
        "zjScore": 591,
        "zjRank": 65088,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 553,
        "gzPhysicsRank": 29413
      },
      {
        "name": "制药工程",
        "zjScore": 600,
        "zjRank": 53744,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 542,
        "gzPhysicsRank": 34965
      },
      {
        "name": "高分子材料与工程",
        "zjScore": 607,
        "zjRank": 46610,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 546,
        "gzPhysicsRank": 32895
      },
      {
        "name": "生物科学类",
        "zjScore": 585,
        "zjRank": 71374,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 528,
        "gzPhysicsRank": 42644
      },
      {
        "name": "计算机科学与技术(师范)",
        "zjScore": 602,
        "zjRank": 51784,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 573,
        "gzPhysicsRank": 20735
      },
      {
        "name": "计算机科学与技术",
        "zjScore": 608,
        "zjRank": 45012,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 573,
        "gzPhysicsRank": 20735
      },
      {
        "name": "软件工程",
        "zjScore": 608,
        "zjRank": 45650,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 577,
        "gzPhysicsRank": 19191
      },
      {
        "name": "电子信息工程",
        "zjScore": 610,
        "zjRank": 43113,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 572,
        "gzPhysicsRank": 20967
      },
      {
        "name": "地理信息科学",
        "zjScore": 598,
        "zjRank": 56176,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 539,
        "gzPhysicsRank": 36453
      },
      {
        "name": "机械设计制造及其自动化",
        "zjScore": 609,
        "zjRank": 44222,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 566,
        "gzPhysicsRank": 23459
      },
      {
        "name": "工业设计",
        "zjScore": 605,
        "zjRank": 48643,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 538,
        "gzPhysicsRank": 36751
      },
      {
        "name": "环境工程",
        "zjScore": 599,
        "zjRank": 54869,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 521,
        "gzPhysicsRank": 47050
      },
      {
        "name": "护理学",
        "zjScore": 591,
        "zjRank": 64121,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 521,
        "gzPhysicsRank": 46791
      },
      {
        "name": "药学",
        "zjScore": 595,
        "zjRank": 60111,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 528,
        "gzPhysicsRank": 42544
      },
      {
        "name": "临床医学",
        "zjScore": 588,
        "zjRank": 68440,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 560,
        "gzPhysicsRank": 26268
      },
      {
        "name": "广播电视编导",
        "zjScore": 598,
        "zjRank": 56751,
        "gzHistoryScore": 531,
        "gzHistoryRank": 9245,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      }
    ]
  },
  {
    "name": "杭州电子科技大学",
    "region": "浙江",
    "city": "杭州",
    "type": "普通本科",
    "tags": "",
    "zj": 617,
    "zjRank": 36394,
    "gzHistory": 555,
    "gzHistoryRank": 5475,
    "gzPhysics": 570,
    "gzPhysicsRank": 21775,
    "majors": [
      {
        "name": "计算机科学与技术(卓越学院)",
        "zjScore": 651,
        "zjRank": 11813,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 604,
        "gzPhysicsRank": 10031
      },
      {
        "name": "电子信息类(电子信息学院)",
        "zjScore": 631,
        "zjRank": 24234,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 613,
        "gzPhysicsRank": 7748
      },
      {
        "name": "信息安全",
        "zjScore": 633,
        "zjRank": 22929,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 614,
        "gzPhysicsRank": 7587
      },
      {
        "name": "电子信息类(通信学院)",
        "zjScore": 628,
        "zjRank": 26712,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 613,
        "gzPhysicsRank": 7748
      },
      {
        "name": "电气工程及其自动化",
        "zjScore": 630,
        "zjRank": 25051,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 613,
        "gzPhysicsRank": 7956
      },
      {
        "name": "自动化",
        "zjScore": 629,
        "zjRank": 26288,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 600,
        "gzPhysicsRank": 11268
      },
      {
        "name": "管理科学与工程类",
        "zjScore": 623,
        "zjRank": 31306,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 581,
        "gzPhysicsRank": 17500
      },
      {
        "name": "金融学",
        "zjScore": 617,
        "zjRank": 36394,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 598,
        "gzPhysicsRank": 11953
      },
      {
        "name": "计算机科学与技术",
        "zjScore": 639,
        "zjRank": 18684,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 604,
        "gzPhysicsRank": 10031
      },
      {
        "name": "工商管理",
        "zjScore": 617,
        "zjRank": 36445,
        "gzHistoryScore": 555,
        "gzHistoryRank": 5475,
        "gzPhysicsScore": 570,
        "gzPhysicsRank": 21775
      },
      {
        "name": "自动化(中外合作办学)",
        "zjScore": 621,
        "zjRank": 32387,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 600,
        "gzPhysicsRank": 11268
      },
      {
        "name": "计算机科学与技术(中外合作办学)",
        "zjScore": 622,
        "zjRank": 31953,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 604,
        "gzPhysicsRank": 10031
      }
    ]
  },
  {
    "name": "浙大城市学院",
    "region": "浙江",
    "city": "杭州",
    "type": "普通本科",
    "tags": "",
    "zj": 579,
    "zjRank": 79056,
    "gzHistory": 528,
    "gzHistoryRank": 9655,
    "gzPhysics": 519,
    "gzPhysicsRank": 48166,
    "majors": [
      {
        "name": "计算机科学与技术(拔尖创新班)",
        "zjScore": 605,
        "zjRank": 48393,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 553,
        "gzPhysicsRank": 29126
      },
      {
        "name": "计算机科学与技术",
        "zjScore": 594,
        "zjRank": 60991,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 553,
        "gzPhysicsRank": 29126
      },
      {
        "name": "应用统计学",
        "zjScore": 587,
        "zjRank": 69091,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 531,
        "gzPhysicsRank": 40803
      },
      {
        "name": "电子科学与技术",
        "zjScore": 592,
        "zjRank": 63533,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 550,
        "gzPhysicsRank": 30709
      },
      {
        "name": "电子信息工程",
        "zjScore": 590,
        "zjRank": 65321,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 552,
        "gzPhysicsRank": 29735
      },
      {
        "name": "自动化",
        "zjScore": 593,
        "zjRank": 62136,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 551,
        "gzPhysicsRank": 30362
      },
      {
        "name": "智能建造",
        "zjScore": 584,
        "zjRank": 72422,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 534,
        "gzPhysicsRank": 39286
      },
      {
        "name": "能源与环境系统工程",
        "zjScore": 588,
        "zjRank": 67657,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 531,
        "gzPhysicsRank": 40910
      },
      {
        "name": "临床医学",
        "zjScore": 580,
        "zjRank": 78095,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 542,
        "gzPhysicsRank": 34659
      },
      {
        "name": "药学",
        "zjScore": 579,
        "zjRank": 79056,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 519,
        "gzPhysicsRank": 48166
      },
      {
        "name": "数字经济",
        "zjScore": 584,
        "zjRank": 72908,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 523,
        "gzPhysicsRank": 45919
      },
      {
        "name": "财务管理",
        "zjScore": 598,
        "zjRank": 56609,
        "gzHistoryScore": 542,
        "gzHistoryRank": 7315,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "新闻学",
        "zjScore": 591,
        "zjRank": 65117,
        "gzHistoryScore": 532,
        "gzHistoryRank": 8924,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "广告学",
        "zjScore": 590,
        "zjRank": 66137,
        "gzHistoryScore": 528,
        "gzHistoryRank": 9655,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      }
    ]
  },
  {
    "name": "浙江中医药大学",
    "region": "浙江",
    "city": "杭州",
    "type": "普通本科",
    "tags": "",
    "zj": 552,
    "zjRank": 112981,
    "gzHistory": 532,
    "gzHistoryRank": 8941,
    "gzPhysics": 498,
    "gzPhysicsRank": 62832,
    "majors": [
      {
        "name": "中医学(5+3一体化，国医丹溪传承创新班)",
        "zjScore": 654,
        "zjRank": 10336,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 580,
        "gzPhysicsRank": 17902
      },
      {
        "name": "中医学(5+3一体化)",
        "zjScore": 632,
        "zjRank": 23459,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 580,
        "gzPhysicsRank": 17902
      },
      {
        "name": "中医学(5+3一体化，针灸推拿方向，继洲传承创新班)",
        "zjScore": 629,
        "zjRank": 25688,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 580,
        "gzPhysicsRank": 17902
      },
      {
        "name": "中西医临床医学(锡纯传承创新班)",
        "zjScore": 625,
        "zjRank": 29258,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 568,
        "gzPhysicsRank": 22615
      },
      {
        "name": "中药学(时珍传承创新班)",
        "zjScore": 599,
        "zjRank": 54936,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 524,
        "gzPhysicsRank": 44971
      },
      {
        "name": "护理学(卓越班)",
        "zjScore": 580,
        "zjRank": 77497,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 509,
        "gzPhysicsRank": 55104
      },
      {
        "name": "中医学",
        "zjScore": 596,
        "zjRank": 58851,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 580,
        "gzPhysicsRank": 17902
      },
      {
        "name": "中医骨伤科学",
        "zjScore": 592,
        "zjRank": 63636,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 573,
        "gzPhysicsRank": 20597
      },
      {
        "name": "医学影像学",
        "zjScore": 601,
        "zjRank": 53124,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 579,
        "gzPhysicsRank": 18179
      },
      {
        "name": "临床医学",
        "zjScore": 592,
        "zjRank": 63371,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 585,
        "gzPhysicsRank": 16071
      },
      {
        "name": "中西医临床医学",
        "zjScore": 593,
        "zjRank": 62237,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 568,
        "gzPhysicsRank": 22615
      },
      {
        "name": "针灸推拿学",
        "zjScore": 589,
        "zjRank": 66774,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 576,
        "gzPhysicsRank": 19404
      },
      {
        "name": "中医康复学",
        "zjScore": 584,
        "zjRank": 72534,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 543,
        "gzPhysicsRank": 34326
      },
      {
        "name": "康复治疗学",
        "zjScore": 577,
        "zjRank": 81807,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 529,
        "gzPhysicsRank": 41900
      },
      {
        "name": "儿科学",
        "zjScore": 586,
        "zjRank": 70046,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 580,
        "gzPhysicsRank": 17895
      },
      {
        "name": "预防医学",
        "zjScore": 563,
        "zjRank": 98801,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 523,
        "gzPhysicsRank": 45951
      },
      {
        "name": "中药学",
        "zjScore": 576,
        "zjRank": 82093,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 524,
        "gzPhysicsRank": 44971
      },
      {
        "name": "药学",
        "zjScore": 572,
        "zjRank": 87779,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 529,
        "gzPhysicsRank": 42002
      },
      {
        "name": "中草药栽培与鉴定",
        "zjScore": 566,
        "zjRank": 95112,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 502,
        "gzPhysicsRank": 59841
      },
      {
        "name": "护理学",
        "zjScore": 553,
        "zjRank": 111459,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 509,
        "gzPhysicsRank": 55104
      },
      {
        "name": "助产学",
        "zjScore": 552,
        "zjRank": 112981,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 499,
        "gzPhysicsRank": 61857
      },
      {
        "name": "听力与言语康复学",
        "zjScore": 563,
        "zjRank": 99050,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 520,
        "gzPhysicsRank": 47797
      },
      {
        "name": "医学检验技术",
        "zjScore": 571,
        "zjRank": 89559,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 539,
        "gzPhysicsRank": 36221
      },
      {
        "name": "卫生检验与检疫",
        "zjScore": 562,
        "zjRank": 99916,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 505,
        "gzPhysicsRank": 57691
      },
      {
        "name": "计算机科学与技术",
        "zjScore": 593,
        "zjRank": 61752,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 541,
        "gzPhysicsRank": 35115
      },
      {
        "name": "人工智能",
        "zjScore": 592,
        "zjRank": 63341,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 532,
        "gzPhysicsRank": 40412
      },
      {
        "name": "生物科学",
        "zjScore": 560,
        "zjRank": 103018,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 498,
        "gzPhysicsRank": 62832
      },
      {
        "name": "医学实验技术",
        "zjScore": 558,
        "zjRank": 104807,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 506,
        "gzPhysicsRank": 56888
      },
      {
        "name": "生物科学(中外合作办学)",
        "zjScore": 552,
        "zjRank": 112796,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 498,
        "gzPhysicsRank": 62832
      },
      {
        "name": "健康服务与管理",
        "zjScore": 593,
        "zjRank": 62786,
        "gzHistoryScore": 532,
        "gzHistoryRank": 8941,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "国际商务",
        "zjScore": 592,
        "zjRank": 63229,
        "gzHistoryScore": 532,
        "gzHistoryRank": 8999,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      }
    ]
  },
  {
    "name": "浙江传媒学院",
    "region": "浙江",
    "city": "杭州",
    "type": "普通本科",
    "tags": "",
    "zj": 570,
    "zjRank": 90120,
    "gzHistory": 441,
    "gzHistoryRank": 37093,
    "gzPhysics": 489,
    "gzPhysicsRank": 69997,
    "majors": [
      {
        "name": "广播电视编导",
        "zjScore": 592,
        "zjRank": 63235,
        "gzHistoryScore": 544,
        "gzHistoryRank": 7068,
        "gzPhysicsScore": 529,
        "gzPhysicsRank": 42106
      },
      {
        "name": "数字媒体艺术",
        "zjScore": 593,
        "zjRank": 62851,
        "gzHistoryScore": 551,
        "gzHistoryRank": 6049,
        "gzPhysicsScore": 557,
        "gzPhysicsRank": 27469
      },
      {
        "name": "摄影",
        "zjScore": 579,
        "zjRank": 79183,
        "gzHistoryScore": 512,
        "gzHistoryRank": 13109,
        "gzPhysicsScore": 489,
        "gzPhysicsRank": 69997
      },
      {
        "name": "戏剧影视文学(视听创写卓越人才班)",
        "zjScore": 586,
        "zjRank": 70958,
        "gzHistoryScore": 525,
        "gzHistoryRank": 10262,
        "gzPhysicsScore": 507,
        "gzPhysicsRank": 56343
      },
      {
        "name": "编辑出版学(国际版权运营卓越人才班)",
        "zjScore": 591,
        "zjRank": 64416,
        "gzHistoryScore": 551,
        "gzHistoryRank": 6055,
        "gzPhysicsScore": 525,
        "gzPhysicsRank": 44239
      },
      {
        "name": "虚拟现实技术",
        "zjScore": 574,
        "zjRank": 84975,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 538,
        "gzPhysicsRank": 36739
      },
      {
        "name": "传播学(中外合作办学)",
        "zjScore": 581,
        "zjRank": 77115,
        "gzHistoryScore": 441,
        "gzHistoryRank": 37093,
        "gzPhysicsScore": 555,
        "gzPhysicsRank": 28367
      },
      {
        "name": "国际新闻与传播",
        "zjScore": 594,
        "zjRank": 61256,
        "gzHistoryScore": 548,
        "gzHistoryRank": 6476,
        "gzPhysicsScore": 535,
        "gzPhysicsRank": 38640
      },
      {
        "name": "智能视听工程(视听技术卓越人才班)",
        "zjScore": 576,
        "zjRank": 82858,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 528,
        "gzPhysicsRank": 42447
      },
      {
        "name": "数字媒体技术",
        "zjScore": 588,
        "zjRank": 67932,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 571,
        "gzPhysicsRank": 21464
      },
      {
        "name": "数字媒体技术(中外合作办学)",
        "zjScore": 570,
        "zjRank": 90120,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 571,
        "gzPhysicsRank": 21464
      },
      {
        "name": "软件工程",
        "zjScore": 580,
        "zjRank": 78340,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 555,
        "gzPhysicsRank": 28424
      },
      {
        "name": "电子科学与技术(演艺工程与舞台技术)",
        "zjScore": 571,
        "zjRank": 89007,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 531,
        "gzPhysicsRank": 40780
      },
      {
        "name": "网络工程",
        "zjScore": 577,
        "zjRank": 81544,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 534,
        "gzPhysicsRank": 39059
      },
      {
        "name": "人工智能",
        "zjScore": 577,
        "zjRank": 81295,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 539,
        "gzPhysicsRank": 36576
      },
      {
        "name": "文化产业管理",
        "zjScore": 581,
        "zjRank": 76597,
        "gzHistoryScore": 521,
        "gzHistoryRank": 11227,
        "gzPhysicsScore": 500,
        "gzPhysicsRank": 61474
      },
      {
        "name": "网络与新媒体",
        "zjScore": 593,
        "zjRank": 62767,
        "gzHistoryScore": 554,
        "gzHistoryRank": 5676,
        "gzPhysicsScore": 556,
        "gzPhysicsRank": 28052
      },
      {
        "name": "广告学",
        "zjScore": 588,
        "zjRank": 68160,
        "gzHistoryScore": 537,
        "gzHistoryRank": 8045,
        "gzPhysicsScore": 528,
        "gzPhysicsRank": 42536
      },
      {
        "name": "会展经济与管理",
        "zjScore": 580,
        "zjRank": 77926,
        "gzHistoryScore": 521,
        "gzHistoryRank": 11109,
        "gzPhysicsScore": 512,
        "gzPhysicsRank": 53141
      },
      {
        "name": "公共关系学",
        "zjScore": 584,
        "zjRank": 72626,
        "gzHistoryScore": 523,
        "gzHistoryRank": 10814,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "汉语言文学(网络文学与创意写作)",
        "zjScore": 596,
        "zjRank": 59284,
        "gzHistoryScore": 539,
        "gzHistoryRank": 7813,
        "gzPhysicsScore": 545,
        "gzPhysicsRank": 33000
      },
      {
        "name": "汉语言文学",
        "zjScore": 591,
        "zjRank": 64533,
        "gzHistoryScore": 539,
        "gzHistoryRank": 7813,
        "gzPhysicsScore": 545,
        "gzPhysicsRank": 33000
      },
      {
        "name": "数字人文",
        "zjScore": 588,
        "zjRank": 68385,
        "gzHistoryScore": 533,
        "gzHistoryRank": 8856,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "广播电视学(视听传播卓越人才班)",
        "zjScore": 598,
        "zjRank": 56856,
        "gzHistoryScore": 563,
        "gzHistoryRank": 4585,
        "gzPhysicsScore": 538,
        "gzPhysicsRank": 37188
      },
      {
        "name": "新闻学",
        "zjScore": 596,
        "zjRank": 58589,
        "gzHistoryScore": 558,
        "gzHistoryRank": 5097,
        "gzPhysicsScore": 533,
        "gzPhysicsRank": 40043
      },
      {
        "name": "传播学",
        "zjScore": 596,
        "zjRank": 59128,
        "gzHistoryScore": 441,
        "gzHistoryRank": 37093,
        "gzPhysicsScore": 555,
        "gzPhysicsRank": 28367
      }
    ]
  },
  {
    "name": "浙江农林大学",
    "region": "浙江",
    "city": "杭州",
    "type": "普通本科",
    "tags": "",
    "zj": 566,
    "zjRank": 94924,
    "gzHistory": 532,
    "gzHistoryRank": 9052,
    "gzPhysics": 490,
    "gzPhysicsRank": 68584,
    "majors": [
      {
        "name": "农学",
        "zjScore": 585,
        "zjRank": 71778,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 531,
        "gzPhysicsRank": 41203
      },
      {
        "name": "植物保护",
        "zjScore": 572,
        "zjRank": 87374,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 517,
        "gzPhysicsRank": 49387
      },
      {
        "name": "林学",
        "zjScore": 574,
        "zjRank": 84774,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 526,
        "gzPhysicsRank": 44181
      },
      {
        "name": "动物医学",
        "zjScore": 583,
        "zjRank": 73695,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 547,
        "gzPhysicsRank": 32428
      },
      {
        "name": "园艺",
        "zjScore": 569,
        "zjRank": 90951,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 503,
        "gzPhysicsRank": 59241
      },
      {
        "name": "茶学",
        "zjScore": 573,
        "zjRank": 86077,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 510,
        "gzPhysicsRank": 54060
      },
      {
        "name": "智慧农业",
        "zjScore": 584,
        "zjRank": 72693,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 522,
        "gzPhysicsRank": 46499
      },
      {
        "name": "生物育种科学",
        "zjScore": 572,
        "zjRank": 87177,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 517,
        "gzPhysicsRank": 49429
      },
      {
        "name": "生物技术",
        "zjScore": 580,
        "zjRank": 77661,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 514,
        "gzPhysicsRank": 51626
      },
      {
        "name": "生态学",
        "zjScore": 578,
        "zjRank": 80005,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 509,
        "gzPhysicsRank": 55119
      },
      {
        "name": "农业资源与环境",
        "zjScore": 573,
        "zjRank": 85920,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 503,
        "gzPhysicsRank": 59198
      },
      {
        "name": "环境科学与工程",
        "zjScore": 581,
        "zjRank": 76115,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 510,
        "gzPhysicsRank": 53925
      },
      {
        "name": "地理信息科学",
        "zjScore": 599,
        "zjRank": 55204,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 538,
        "gzPhysicsRank": 36841
      },
      {
        "name": "测绘工程",
        "zjScore": 585,
        "zjRank": 71338,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 530,
        "gzPhysicsRank": 41625
      },
      {
        "name": "木材科学与工程",
        "zjScore": 578,
        "zjRank": 79735,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 494,
        "gzPhysicsRank": 66033
      },
      {
        "name": "家具设计与工程",
        "zjScore": 573,
        "zjRank": 86159,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 493,
        "gzPhysicsRank": 66740
      },
      {
        "name": "应用化学",
        "zjScore": 580,
        "zjRank": 77721,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 518,
        "gzPhysicsRank": 48634
      },
      {
        "name": "高分子材料与工程",
        "zjScore": 592,
        "zjRank": 63912,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 527,
        "gzPhysicsRank": 43377
      },
      {
        "name": "园林",
        "zjScore": 592,
        "zjRank": 63802,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 504,
        "gzPhysicsRank": 58289
      },
      {
        "name": "风景园林",
        "zjScore": 594,
        "zjRank": 61657,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 508,
        "gzPhysicsRank": 55936
      },
      {
        "name": "城乡规划",
        "zjScore": 594,
        "zjRank": 61197,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 509,
        "gzPhysicsRank": 54900
      },
      {
        "name": "土木工程",
        "zjScore": 573,
        "zjRank": 86397,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 490,
        "gzPhysicsRank": 68584
      },
      {
        "name": "农林经济管理",
        "zjScore": 596,
        "zjRank": 58993,
        "gzHistoryScore": 534,
        "gzHistoryRank": 8554,
        "gzPhysicsScore": 547,
        "gzPhysicsRank": 32464
      },
      {
        "name": "国际经济与贸易",
        "zjScore": 598,
        "zjRank": 56477,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 526,
        "gzPhysicsRank": 44025
      },
      {
        "name": "工商管理",
        "zjScore": 598,
        "zjRank": 56941,
        "gzHistoryScore": 537,
        "gzHistoryRank": 8019,
        "gzPhysicsScore": 526,
        "gzPhysicsRank": 43801
      },
      {
        "name": "金融工程",
        "zjScore": 586,
        "zjRank": 69997,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 529,
        "gzPhysicsRank": 41928
      },
      {
        "name": "法学",
        "zjScore": 608,
        "zjRank": 45770,
        "gzHistoryScore": 572,
        "gzHistoryRank": 3594,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "城市管理",
        "zjScore": 594,
        "zjRank": 61238,
        "gzHistoryScore": 532,
        "gzHistoryRank": 9052,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "广告学",
        "zjScore": 595,
        "zjRank": 60064,
        "gzHistoryScore": 539,
        "gzHistoryRank": 7839,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "汉语言文学",
        "zjScore": 602,
        "zjRank": 52185,
        "gzHistoryScore": 558,
        "gzHistoryRank": 5079,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "兽医公共卫生",
        "zjScore": 571,
        "zjRank": 88885,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 516,
        "gzPhysicsRank": 50359
      },
      {
        "name": "工业设计",
        "zjScore": 595,
        "zjRank": 59680,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 522,
        "gzPhysicsRank": 46208
      },
      {
        "name": "应用统计学",
        "zjScore": 596,
        "zjRank": 58853,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 549,
        "gzPhysicsRank": 31367
      },
      {
        "name": "数据科学与大数据技术",
        "zjScore": 599,
        "zjRank": 54872,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 556,
        "gzPhysicsRank": 27759
      },
      {
        "name": "计算机科学与技术",
        "zjScore": 600,
        "zjRank": 54000,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 571,
        "gzPhysicsRank": 21425
      },
      {
        "name": "智能科学与技术",
        "zjScore": 599,
        "zjRank": 55549,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 557,
        "gzPhysicsRank": 27389
      },
      {
        "name": "物联网工程",
        "zjScore": 598,
        "zjRank": 56556,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 556,
        "gzPhysicsRank": 27870
      },
      {
        "name": "机械设计制造及其自动化",
        "zjScore": 599,
        "zjRank": 55442,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 560,
        "gzPhysicsRank": 26277
      },
      {
        "name": "电子信息工程",
        "zjScore": 599,
        "zjRank": 55183,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 559,
        "gzPhysicsRank": 26386
      },
      {
        "name": "智能装备与系统",
        "zjScore": 596,
        "zjRank": 58151,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 552,
        "gzPhysicsRank": 29660
      },
      {
        "name": "食品科学与工程",
        "zjScore": 581,
        "zjRank": 76072,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 522,
        "gzPhysicsRank": 46275
      },
      {
        "name": "食品质量与安全",
        "zjScore": 580,
        "zjRank": 77376,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 520,
        "gzPhysicsRank": 47549
      },
      {
        "name": "中药学",
        "zjScore": 572,
        "zjRank": 87605,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 512,
        "gzPhysicsRank": 53130
      },
      {
        "name": "生物制药",
        "zjScore": 581,
        "zjRank": 76514,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 517,
        "gzPhysicsRank": 49618
      },
      {
        "name": "设施农业科学与工程",
        "zjScore": 576,
        "zjRank": 82974,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 507,
        "gzPhysicsRank": 56617
      },
      {
        "name": "文化产业管理(茶文化)",
        "zjScore": 594,
        "zjRank": 61388,
        "gzHistoryScore": 549,
        "gzHistoryRank": 6323,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "林学(中外合作办学)(中加合作办学项目)",
        "zjScore": 566,
        "zjRank": 94924,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 526,
        "gzPhysicsRank": 44181
      }
    ]
  },
  {
    "name": "浙江外国语学院",
    "region": "浙江",
    "city": "杭州",
    "type": "普通本科",
    "tags": "",
    "zj": 551,
    "zjRank": 113691,
    "gzHistory": 507,
    "gzHistoryRank": 14419,
    "gzPhysics": 485,
    "gzPhysicsRank": 72690,
    "majors": [
      {
        "name": "英语(师范)",
        "zjScore": 586,
        "zjRank": 70663,
        "gzHistoryScore": 539,
        "gzHistoryRank": 7862,
        "gzPhysicsScore": 544,
        "gzPhysicsRank": 33937
      },
      {
        "name": "英语",
        "zjScore": 586,
        "zjRank": 70972,
        "gzHistoryScore": 539,
        "gzHistoryRank": 7862,
        "gzPhysicsScore": 544,
        "gzPhysicsRank": 33937
      },
      {
        "name": "商务英语",
        "zjScore": 585,
        "zjRank": 72041,
        "gzHistoryScore": 533,
        "gzHistoryRank": 8714,
        "gzPhysicsScore": 532,
        "gzPhysicsRank": 40671
      },
      {
        "name": "翻译",
        "zjScore": 580,
        "zjRank": 78393,
        "gzHistoryScore": 527,
        "gzHistoryRank": 9917,
        "gzPhysicsScore": 513,
        "gzPhysicsRank": 52167
      },
      {
        "name": "日语",
        "zjScore": 578,
        "zjRank": 80271,
        "gzHistoryScore": 524,
        "gzHistoryRank": 10658,
        "gzPhysicsScore": 501,
        "gzPhysicsRank": 60892
      },
      {
        "name": "朝鲜语",
        "zjScore": 580,
        "zjRank": 77878,
        "gzHistoryScore": 512,
        "gzHistoryRank": 13343,
        "gzPhysicsScore": 485,
        "gzPhysicsRank": 72690
      },
      {
        "name": "法语",
        "zjScore": 583,
        "zjRank": 74712,
        "gzHistoryScore": 527,
        "gzHistoryRank": 10023,
        "gzPhysicsScore": 512,
        "gzPhysicsRank": 53177
      },
      {
        "name": "西班牙语",
        "zjScore": 590,
        "zjRank": 66328,
        "gzHistoryScore": 552,
        "gzHistoryRank": 5879,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "西班牙语(中外合作办学)(旅游方向)",
        "zjScore": 578,
        "zjRank": 80661,
        "gzHistoryScore": 552,
        "gzHistoryRank": 5879,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "意大利语",
        "zjScore": 581,
        "zjRank": 76077,
        "gzHistoryScore": 544,
        "gzHistoryRank": 7041,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "意大利语(中外合作办学)",
        "zjScore": 577,
        "zjRank": 81959,
        "gzHistoryScore": 544,
        "gzHistoryRank": 7041,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "葡萄牙语",
        "zjScore": 588,
        "zjRank": 68579,
        "gzHistoryScore": 522,
        "gzHistoryRank": 11057,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "俄语",
        "zjScore": 585,
        "zjRank": 72232,
        "gzHistoryScore": 518,
        "gzHistoryRank": 11873,
        "gzPhysicsScore": 504,
        "gzPhysicsRank": 58773
      },
      {
        "name": "德语",
        "zjScore": 579,
        "zjRank": 79371,
        "gzHistoryScore": 521,
        "gzHistoryRank": 11213,
        "gzPhysicsScore": 509,
        "gzPhysicsRank": 55116
      },
      {
        "name": "汉语言文学(师范)",
        "zjScore": 594,
        "zjRank": 61188,
        "gzHistoryScore": 539,
        "gzHistoryRank": 7798,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "网络与新媒体",
        "zjScore": 590,
        "zjRank": 65609,
        "gzHistoryScore": 537,
        "gzHistoryRank": 8049,
        "gzPhysicsScore": 517,
        "gzPhysicsRank": 49607
      },
      {
        "name": "旅游管理(全英教学)",
        "zjScore": 579,
        "zjRank": 79449,
        "gzHistoryScore": 507,
        "gzHistoryRank": 14419,
        "gzPhysicsScore": 486,
        "gzPhysicsRank": 72269
      },
      {
        "name": "旅游管理",
        "zjScore": 580,
        "zjRank": 77836,
        "gzHistoryScore": 507,
        "gzHistoryRank": 14419,
        "gzPhysicsScore": 486,
        "gzPhysicsRank": 72269
      },
      {
        "name": "会展经济与管理",
        "zjScore": 581,
        "zjRank": 76719,
        "gzHistoryScore": 525,
        "gzHistoryRank": 10265,
        "gzPhysicsScore": 497,
        "gzPhysicsRank": 63591
      },
      {
        "name": "小学教育(师范)",
        "zjScore": 581,
        "zjRank": 76399,
        "gzHistoryScore": 522,
        "gzHistoryRank": 11040,
        "gzPhysicsScore": 509,
        "gzPhysicsRank": 54752
      },
      {
        "name": "科学教育(师范)",
        "zjScore": 551,
        "zjRank": 113691,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 495,
        "gzPhysicsRank": 65207
      },
      {
        "name": "数学与应用数学(师范)",
        "zjScore": 559,
        "zjRank": 103377,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 517,
        "gzPhysicsRank": 49646
      },
      {
        "name": "计算机科学与技术",
        "zjScore": 576,
        "zjRank": 82435,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 525,
        "gzPhysicsRank": 44448
      },
      {
        "name": "跨境电子商务",
        "zjScore": 581,
        "zjRank": 76756,
        "gzHistoryScore": 531,
        "gzHistoryRank": 9182,
        "gzPhysicsScore": 515,
        "gzPhysicsRank": 51151
      },
      {
        "name": "国际经济与贸易",
        "zjScore": 587,
        "zjRank": 69275,
        "gzHistoryScore": 532,
        "gzHistoryRank": 9019,
        "gzPhysicsScore": 515,
        "gzPhysicsRank": 50777
      },
      {
        "name": "国际经济与贸易(全英教学)",
        "zjScore": 584,
        "zjRank": 72824,
        "gzHistoryScore": 532,
        "gzHistoryRank": 9019,
        "gzPhysicsScore": 515,
        "gzPhysicsRank": 50777
      },
      {
        "name": "英语(语言数据智能)",
        "zjScore": 588,
        "zjRank": 68019,
        "gzHistoryScore": 539,
        "gzHistoryRank": 7862,
        "gzPhysicsScore": 544,
        "gzPhysicsRank": 33937
      }
    ]
  },
  {
    "name": "浙江工业大学",
    "region": "浙江",
    "city": "杭州",
    "type": "普通本科",
    "tags": "",
    "zj": 612,
    "zjRank": 40972,
    "gzHistory": 560,
    "gzHistoryRank": 4839,
    "gzPhysics": 521,
    "gzPhysicsRank": 46714,
    "majors": [
      {
        "name": "化工与制药类(化学工程类)",
        "zjScore": 619,
        "zjRank": 34601,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 586,
        "gzPhysicsRank": 15805
      },
      {
        "name": "安全工程",
        "zjScore": 622,
        "zjRank": 31754,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 577,
        "gzPhysicsRank": 19005
      },
      {
        "name": "生物工程类",
        "zjScore": 617,
        "zjRank": 36111,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 568,
        "gzPhysicsRank": 22560
      },
      {
        "name": "药学类(“2011计划”创新实验区)",
        "zjScore": 616,
        "zjRank": 37223,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 571,
        "gzPhysicsRank": 21380
      },
      {
        "name": "环境科学与工程类",
        "zjScore": 617,
        "zjRank": 36329,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 561,
        "gzPhysicsRank": 25855
      },
      {
        "name": "材料类",
        "zjScore": 622,
        "zjRank": 31553,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 584,
        "gzPhysicsRank": 16434
      },
      {
        "name": "食品科学与工程类",
        "zjScore": 618,
        "zjRank": 35513,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 575,
        "gzPhysicsRank": 19677
      },
      {
        "name": "机械类",
        "zjScore": 627,
        "zjRank": 27718,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 601,
        "gzPhysicsRank": 10926
      },
      {
        "name": "机器人工程",
        "zjScore": 631,
        "zjRank": 24492,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 604,
        "gzPhysicsRank": 10224
      },
      {
        "name": "电子信息类",
        "zjScore": 633,
        "zjRank": 23294,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 606,
        "gzPhysicsRank": 9467
      },
      {
        "name": "计算机类",
        "zjScore": 633,
        "zjRank": 23219,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 609,
        "gzPhysicsRank": 8769
      },
      {
        "name": "数据科学与大数据技术",
        "zjScore": 638,
        "zjRank": 19738,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 603,
        "gzPhysicsRank": 10355
      },
      {
        "name": "人工智能",
        "zjScore": 638,
        "zjRank": 19750,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 603,
        "gzPhysicsRank": 10349
      },
      {
        "name": "物理学类(物理与光电信息类)",
        "zjScore": 626,
        "zjRank": 28795,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 588,
        "gzPhysicsRank": 15066
      },
      {
        "name": "数学类",
        "zjScore": 626,
        "zjRank": 28551,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 582,
        "gzPhysicsRank": 17076
      },
      {
        "name": "工商管理类",
        "zjScore": 624,
        "zjRank": 30407,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 563,
        "gzPhysicsRank": 24773
      },
      {
        "name": "英语",
        "zjScore": 615,
        "zjRank": 38750,
        "gzHistoryScore": 560,
        "gzHistoryRank": 4839,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "汉语言文学",
        "zjScore": 631,
        "zjRank": 24900,
        "gzHistoryScore": 574,
        "gzHistoryRank": 3448,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "建筑学",
        "zjScore": 612,
        "zjRank": 40972,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 521,
        "gzPhysicsRank": 46714
      },
      {
        "name": "城乡规划",
        "zjScore": 614,
        "zjRank": 39099,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 544,
        "gzPhysicsRank": 33725
      },
      {
        "name": "法学",
        "zjScore": 636,
        "zjRank": 21113,
        "gzHistoryScore": 583,
        "gzHistoryRank": 2642,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "公共管理类",
        "zjScore": 617,
        "zjRank": 36190,
        "gzHistoryScore": 562,
        "gzHistoryRank": 4691,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "数据科学与大数据技术(中外合作办学)",
        "zjScore": 622,
        "zjRank": 31850,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 603,
        "gzPhysicsRank": 10355
      }
    ]
  },
  {
    "name": "浙江工商大学",
    "region": "浙江",
    "city": "杭州",
    "type": "普通本科",
    "tags": "",
    "zj": 604,
    "zjRank": 49416,
    "gzHistory": 569,
    "gzHistoryRank": 3921,
    "gzPhysics": 503,
    "gzPhysicsRank": 58925,
    "majors": [
      {
        "name": "法学类",
        "zjScore": 638,
        "zjRank": 19656,
        "gzHistoryScore": 585,
        "gzHistoryRank": 2549,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "计算机类",
        "zjScore": 612,
        "zjRank": 41006,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 584,
        "gzPhysicsRank": 16676
      },
      {
        "name": "工商管理类(含营销、智能双学士学位项目)",
        "zjScore": 608,
        "zjRank": 45604,
        "gzHistoryScore": 569,
        "gzHistoryRank": 3921,
        "gzPhysicsScore": 560,
        "gzPhysicsRank": 26081
      },
      {
        "name": "会计学",
        "zjScore": 629,
        "zjRank": 26067,
        "gzHistoryScore": 588,
        "gzHistoryRank": 2330,
        "gzPhysicsScore": 593,
        "gzPhysicsRank": 13538
      },
      {
        "name": "电子商务类",
        "zjScore": 606,
        "zjRank": 47421,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 532,
        "gzPhysicsRank": 40273
      },
      {
        "name": "数字经济",
        "zjScore": 618,
        "zjRank": 35019,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 563,
        "gzPhysicsRank": 24777
      },
      {
        "name": "数学与应用数学",
        "zjScore": 608,
        "zjRank": 44976,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 556,
        "gzPhysicsRank": 27952
      },
      {
        "name": "城乡规划",
        "zjScore": 604,
        "zjRank": 49416,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 503,
        "gzPhysicsRank": 58925
      }
    ]
  },
  {
    "name": "浙江水利水电学院",
    "region": "浙江",
    "city": "杭州",
    "type": "普通本科",
    "tags": "",
    "zj": 505,
    "zjRank": 171153,
    "gzHistory": null,
    "gzHistoryRank": null,
    "gzPhysics": 482,
    "gzPhysicsRank": 75824,
    "majors": [
      {
        "name": "水利水电工程",
        "zjScore": 568,
        "zjRank": 92268,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 536,
        "gzPhysicsRank": 37927
      },
      {
        "name": "农业水利工程",
        "zjScore": 556,
        "zjRank": 107777,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 505,
        "gzPhysicsRank": 57907
      },
      {
        "name": "水文与水资源工程",
        "zjScore": 560,
        "zjRank": 102720,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 504,
        "gzPhysicsRank": 58587
      },
      {
        "name": "港口航道与海岸工程",
        "zjScore": 556,
        "zjRank": 107321,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 501,
        "gzPhysicsRank": 60647
      },
      {
        "name": "环境生态工程",
        "zjScore": 554,
        "zjRank": 110285,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 494,
        "gzPhysicsRank": 65582
      },
      {
        "name": "智慧水利",
        "zjScore": 557,
        "zjRank": 106408,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 520,
        "gzPhysicsRank": 47476
      },
      {
        "name": "测绘工程",
        "zjScore": 556,
        "zjRank": 108105,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 500,
        "gzPhysicsRank": 60899
      },
      {
        "name": "给排水科学与工程",
        "zjScore": 557,
        "zjRank": 106837,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 503,
        "gzPhysicsRank": 58890
      },
      {
        "name": "道路桥梁与渡河工程",
        "zjScore": 554,
        "zjRank": 110184,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 493,
        "gzPhysicsRank": 66386
      },
      {
        "name": "地理信息科学",
        "zjScore": 582,
        "zjRank": 75932,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 513,
        "gzPhysicsRank": 51984
      },
      {
        "name": "遥感科学与技术",
        "zjScore": 559,
        "zjRank": 103664,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 514,
        "gzPhysicsRank": 51747
      },
      {
        "name": "土木工程",
        "zjScore": 553,
        "zjRank": 111366,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 482,
        "gzPhysicsRank": 75824
      },
      {
        "name": "工程造价",
        "zjScore": 551,
        "zjRank": 113751,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 495,
        "gzPhysicsRank": 64828
      },
      {
        "name": "工程管理",
        "zjScore": 555,
        "zjRank": 109741,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 491,
        "gzPhysicsRank": 67708
      },
      {
        "name": "建筑环境与能源应用工程",
        "zjScore": 552,
        "zjRank": 112373,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 495,
        "gzPhysicsRank": 64913
      },
      {
        "name": "电气工程及其自动化",
        "zjScore": 580,
        "zjRank": 77469,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 551,
        "gzPhysicsRank": 30154
      },
      {
        "name": "新能源科学与工程",
        "zjScore": 567,
        "zjRank": 93752,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 527,
        "gzPhysicsRank": 43055
      },
      {
        "name": "自动化",
        "zjScore": 571,
        "zjRank": 88496,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 534,
        "gzPhysicsRank": 39338
      },
      {
        "name": "智能电网信息工程",
        "zjScore": 567,
        "zjRank": 94032,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 532,
        "gzPhysicsRank": 40129
      },
      {
        "name": "智能感知工程",
        "zjScore": 559,
        "zjRank": 103615,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 515,
        "gzPhysicsRank": 51077
      },
      {
        "name": "机械设计制造及其自动化",
        "zjScore": 569,
        "zjRank": 90987,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 538,
        "gzPhysicsRank": 37191
      },
      {
        "name": "机械设计制造及其自动化(中外合作办学)",
        "zjScore": 550,
        "zjRank": 115917,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 538,
        "gzPhysicsRank": 37191
      },
      {
        "name": "材料成型及控制工程",
        "zjScore": 562,
        "zjRank": 100290,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 512,
        "gzPhysicsRank": 52611
      },
      {
        "name": "车辆工程",
        "zjScore": 566,
        "zjRank": 94918,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 532,
        "gzPhysicsRank": 40304
      },
      {
        "name": "机器人工程",
        "zjScore": 565,
        "zjRank": 96346,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 525,
        "gzPhysicsRank": 44527
      },
      {
        "name": "人力资源管理",
        "zjScore": 579,
        "zjRank": 79410,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 496,
        "gzPhysicsRank": 64326
      },
      {
        "name": "物流工程",
        "zjScore": 558,
        "zjRank": 105438,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 494,
        "gzPhysicsRank": 65932
      },
      {
        "name": "金融工程",
        "zjScore": 564,
        "zjRank": 98232,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 503,
        "gzPhysicsRank": 59360
      },
      {
        "name": "软件工程",
        "zjScore": 567,
        "zjRank": 93421,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 531,
        "gzPhysicsRank": 41121
      },
      {
        "name": "物联网工程",
        "zjScore": 563,
        "zjRank": 98417,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 522,
        "gzPhysicsRank": 46492
      },
      {
        "name": "数字媒体技术",
        "zjScore": 565,
        "zjRank": 96664,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 530,
        "gzPhysicsRank": 41357
      },
      {
        "name": "人工智能",
        "zjScore": 563,
        "zjRank": 98394,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 524,
        "gzPhysicsRank": 44913
      },
      {
        "name": "智能建造",
        "zjScore": 551,
        "zjRank": 114242,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 506,
        "gzPhysicsRank": 57173
      },
      {
        "name": "智能制造工程",
        "zjScore": 566,
        "zjRank": 95222,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 523,
        "gzPhysicsRank": 45745
      },
      {
        "name": "网络空间安全",
        "zjScore": 559,
        "zjRank": 103375,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 521,
        "gzPhysicsRank": 47160
      },
      {
        "name": "农林经济管理",
        "zjScore": 578,
        "zjRank": 80368,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 489,
        "gzPhysicsRank": 69568
      },
      {
        "name": "物联网工程(中外合作办学)",
        "zjScore": 534,
        "zjRank": 135412,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 522,
        "gzPhysicsRank": 46492
      },
      {
        "name": "数字媒体技术(中外合作办学)",
        "zjScore": 532,
        "zjRank": 138462,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 530,
        "gzPhysicsRank": 41357
      },
      {
        "name": "土木工程(中外合作办学)",
        "zjScore": 505,
        "zjRank": 171153,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 482,
        "gzPhysicsRank": 75824
      }
    ]
  },
  {
    "name": "浙江理工大学",
    "region": "浙江",
    "city": "杭州",
    "type": "普通本科",
    "tags": "",
    "zj": 603,
    "zjRank": 51220,
    "gzHistory": 543,
    "gzHistoryRank": 7186,
    "gzPhysics": 528,
    "gzPhysicsRank": 42549,
    "majors": [
      {
        "name": "数学类",
        "zjScore": 610,
        "zjRank": 43372,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 579,
        "gzPhysicsRank": 18346
      },
      {
        "name": "材料类",
        "zjScore": 612,
        "zjRank": 41145,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 564,
        "gzPhysicsRank": 24260
      },
      {
        "name": "自动化",
        "zjScore": 615,
        "zjRank": 38234,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 596,
        "gzPhysicsRank": 12400
      },
      {
        "name": "建筑学",
        "zjScore": 603,
        "zjRank": 51220,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 528,
        "gzPhysicsRank": 42549
      },
      {
        "name": "应用化学",
        "zjScore": 611,
        "zjRank": 42430,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 548,
        "gzPhysicsRank": 31600
      },
      {
        "name": "经济与贸易类",
        "zjScore": 603,
        "zjRank": 51078,
        "gzHistoryScore": 547,
        "gzHistoryRank": 6605,
        "gzPhysicsScore": 567,
        "gzPhysicsRank": 23248
      },
      {
        "name": "工商管理类",
        "zjScore": 606,
        "zjRank": 47828,
        "gzHistoryScore": 553,
        "gzHistoryRank": 5747,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "行政管理",
        "zjScore": 604,
        "zjRank": 49716,
        "gzHistoryScore": 545,
        "gzHistoryRank": 6771,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "新能源材料与器件",
        "zjScore": 613,
        "zjRank": 40037,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 588,
        "gzPhysicsRank": 15018
      },
      {
        "name": "能源与动力工程",
        "zjScore": 613,
        "zjRank": 39987,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 592,
        "gzPhysicsRank": 13905
      },
      {
        "name": "电子信息类",
        "zjScore": 615,
        "zjRank": 37990,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 603,
        "gzPhysicsRank": 10377
      },
      {
        "name": "测控技术与仪器",
        "zjScore": 613,
        "zjRank": 39872,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 586,
        "gzPhysicsRank": 15962
      },
      {
        "name": "网络空间安全",
        "zjScore": 615,
        "zjRank": 37846,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 599,
        "gzPhysicsRank": 11711
      },
      {
        "name": "信息管理与信息系统",
        "zjScore": 611,
        "zjRank": 42238,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 580,
        "gzPhysicsRank": 17976
      },
      {
        "name": "计算机科学与技术",
        "zjScore": 616,
        "zjRank": 37309,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 605,
        "gzPhysicsRank": 9846
      },
      {
        "name": "机械设计制造及其自动化",
        "zjScore": 614,
        "zjRank": 38950,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 594,
        "gzPhysicsRank": 13171
      },
      {
        "name": "机械电子工程",
        "zjScore": 613,
        "zjRank": 39818,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 593,
        "gzPhysicsRank": 13433
      },
      {
        "name": "英语",
        "zjScore": 603,
        "zjRank": 51433,
        "gzHistoryScore": 543,
        "gzHistoryRank": 7186,
        "gzPhysicsScore": 552,
        "gzPhysicsRank": 29626
      }
    ]
  },
  {
    "name": "浙江科技大学",
    "region": "浙江",
    "city": "杭州",
    "type": "普通本科",
    "tags": "",
    "zj": 575,
    "zjRank": 84105,
    "gzHistory": 498,
    "gzHistoryRank": 16930,
    "gzPhysics": 513,
    "gzPhysicsRank": 52208,
    "majors": [
      {
        "name": "车辆工程",
        "zjScore": 581,
        "zjRank": 75976,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 557,
        "gzPhysicsRank": 27424
      },
      {
        "name": "能源与环境系统工程",
        "zjScore": 579,
        "zjRank": 78732,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 557,
        "gzPhysicsRank": 27533
      },
      {
        "name": "智能制造工程",
        "zjScore": 583,
        "zjRank": 74189,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 572,
        "gzPhysicsRank": 20788
      },
      {
        "name": "数字媒体技术",
        "zjScore": 579,
        "zjRank": 79204,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 566,
        "gzPhysicsRank": 23345
      },
      {
        "name": "数据科学与大数据技术",
        "zjScore": 581,
        "zjRank": 76409,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 513,
        "gzPhysicsRank": 52208
      },
      {
        "name": "城乡规划",
        "zjScore": 582,
        "zjRank": 75727,
        "gzHistoryScore": 531,
        "gzHistoryRank": 9142,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "建筑学",
        "zjScore": 580,
        "zjRank": 78145,
        "gzHistoryScore": 498,
        "gzHistoryRank": 16930,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "化学工程与工艺",
        "zjScore": 579,
        "zjRank": 79343,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 522,
        "gzPhysicsRank": 46549
      },
      {
        "name": "材料科学与工程",
        "zjScore": 584,
        "zjRank": 72812,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 532,
        "gzPhysicsRank": 40125
      },
      {
        "name": "食品科学与工程",
        "zjScore": 578,
        "zjRank": 79834,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 517,
        "gzPhysicsRank": 49421
      },
      {
        "name": "经济学",
        "zjScore": 584,
        "zjRank": 73395,
        "gzHistoryScore": 534,
        "gzHistoryRank": 8663,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "国际经济与贸易",
        "zjScore": 583,
        "zjRank": 74620,
        "gzHistoryScore": 531,
        "gzHistoryRank": 9072,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "国际经济与贸易(全英文授课班)",
        "zjScore": 586,
        "zjRank": 70883,
        "gzHistoryScore": 531,
        "gzHistoryRank": 9072,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "市场营销",
        "zjScore": 581,
        "zjRank": 76771,
        "gzHistoryScore": 526,
        "gzHistoryRank": 10094,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "国际商务",
        "zjScore": 581,
        "zjRank": 76479,
        "gzHistoryScore": 529,
        "gzHistoryRank": 9564,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "国际商务(全英文授课班)",
        "zjScore": 582,
        "zjRank": 75601,
        "gzHistoryScore": 529,
        "gzHistoryRank": 9564,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "工业工程",
        "zjScore": 584,
        "zjRank": 72992,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 530,
        "gzPhysicsRank": 41462
      },
      {
        "name": "信息与计算科学",
        "zjScore": 579,
        "zjRank": 78540,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 556,
        "gzPhysicsRank": 28142
      },
      {
        "name": "应用物理学",
        "zjScore": 581,
        "zjRank": 76574,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 526,
        "gzPhysicsRank": 43672
      },
      {
        "name": "经济学(中外合作办学)(中美合作)",
        "zjScore": 580,
        "zjRank": 77807,
        "gzHistoryScore": 534,
        "gzHistoryRank": 8663,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "数据科学与大数据技术(中外合作办学)(中法合作)",
        "zjScore": 575,
        "zjRank": 84105,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 513,
        "gzPhysicsRank": 52208
      }
    ]
  },
  {
    "name": "浙江财经大学",
    "region": "浙江",
    "city": "杭州",
    "type": "普通本科",
    "tags": "",
    "zj": 598,
    "zjRank": 56266,
    "gzHistory": 528,
    "gzHistoryRank": 9805,
    "gzPhysics": 527,
    "gzPhysicsRank": 43241,
    "majors": [
      {
        "name": "会计学(数智会计拔尖班)",
        "zjScore": 644,
        "zjRank": 15672,
        "gzHistoryScore": 591,
        "gzHistoryRank": 2075,
        "gzPhysicsScore": 589,
        "gzPhysicsRank": 14832
      },
      {
        "name": "法学(数智法学拔尖班)",
        "zjScore": 637,
        "zjRank": 20144,
        "gzHistoryScore": 581,
        "gzHistoryRank": 2829,
        "gzPhysicsScore": 585,
        "gzPhysicsRank": 16079
      },
      {
        "name": "金融学(智能金融强基班)",
        "zjScore": 632,
        "zjRank": 23501,
        "gzHistoryScore": 551,
        "gzHistoryRank": 6004,
        "gzPhysicsScore": 545,
        "gzPhysicsRank": 33199
      },
      {
        "name": "经济学(拔尖人才创新班)",
        "zjScore": 631,
        "zjRank": 24684,
        "gzHistoryScore": 572,
        "gzHistoryRank": 3539,
        "gzPhysicsScore": 571,
        "gzPhysicsRank": 21402
      },
      {
        "name": "财政学",
        "zjScore": 616,
        "zjRank": 37008,
        "gzHistoryScore": 579,
        "gzHistoryRank": 2930,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "税收学",
        "zjScore": 615,
        "zjRank": 38557,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 581,
        "gzPhysicsRank": 17560
      },
      {
        "name": "公共管理类",
        "zjScore": 604,
        "zjRank": 49653,
        "gzHistoryScore": 550,
        "gzHistoryRank": 6114,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "城乡规划",
        "zjScore": 602,
        "zjRank": 52181,
        "gzHistoryScore": 539,
        "gzHistoryRank": 7836,
        "gzPhysicsScore": 527,
        "gzPhysicsRank": 43241
      },
      {
        "name": "会计学",
        "zjScore": 624,
        "zjRank": 30583,
        "gzHistoryScore": 591,
        "gzHistoryRank": 2075,
        "gzPhysicsScore": 589,
        "gzPhysicsRank": 14832
      },
      {
        "name": "财务管理",
        "zjScore": 618,
        "zjRank": 35656,
        "gzHistoryScore": 584,
        "gzHistoryRank": 2563,
        "gzPhysicsScore": 586,
        "gzPhysicsRank": 15699
      },
      {
        "name": "审计学",
        "zjScore": 620,
        "zjRank": 33284,
        "gzHistoryScore": 592,
        "gzHistoryRank": 2029,
        "gzPhysicsScore": 591,
        "gzPhysicsRank": 14047
      },
      {
        "name": "金融学",
        "zjScore": 608,
        "zjRank": 45624,
        "gzHistoryScore": 551,
        "gzHistoryRank": 6004,
        "gzPhysicsScore": 545,
        "gzPhysicsRank": 33199
      },
      {
        "name": "金融工程",
        "zjScore": 601,
        "zjRank": 52757,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 558,
        "gzPhysicsRank": 26798
      },
      {
        "name": "投资学",
        "zjScore": 607,
        "zjRank": 46411,
        "gzHistoryScore": 570,
        "gzHistoryRank": 3707,
        "gzPhysicsScore": 557,
        "gzPhysicsRank": 27341
      },
      {
        "name": "金融学(中外合作办学)",
        "zjScore": 602,
        "zjRank": 52149,
        "gzHistoryScore": 551,
        "gzHistoryRank": 6004,
        "gzPhysicsScore": 545,
        "gzPhysicsRank": 33199
      },
      {
        "name": "工商管理类",
        "zjScore": 603,
        "zjRank": 50915,
        "gzHistoryScore": 572,
        "gzHistoryRank": 3541,
        "gzPhysicsScore": 578,
        "gzPhysicsRank": 18689
      },
      {
        "name": "大数据管理与应用",
        "zjScore": 601,
        "zjRank": 52755,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 549,
        "gzPhysicsRank": 31376
      },
      {
        "name": "市场营销(中外合作办学)",
        "zjScore": 598,
        "zjRank": 56266,
        "gzHistoryScore": 528,
        "gzHistoryRank": 9805,
        "gzPhysicsScore": 531,
        "gzPhysicsRank": 40946
      },
      {
        "name": "人工智能",
        "zjScore": 602,
        "zjRank": 51523,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 579,
        "gzPhysicsRank": 18237
      },
      {
        "name": "软件工程",
        "zjScore": 602,
        "zjRank": 52006,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 579,
        "gzPhysicsRank": 18444
      },
      {
        "name": "计算机科学与技术",
        "zjScore": 603,
        "zjRank": 50645,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 582,
        "gzPhysicsRank": 17356
      },
      {
        "name": "经济学",
        "zjScore": 608,
        "zjRank": 45851,
        "gzHistoryScore": 572,
        "gzHistoryRank": 3539,
        "gzPhysicsScore": 571,
        "gzPhysicsRank": 21402
      },
      {
        "name": "国际经济与贸易",
        "zjScore": 606,
        "zjRank": 48124,
        "gzHistoryScore": 567,
        "gzHistoryRank": 4127,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "数字经济",
        "zjScore": 601,
        "zjRank": 53359,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 558,
        "gzPhysicsRank": 27014
      },
      {
        "name": "法学",
        "zjScore": 624,
        "zjRank": 30596,
        "gzHistoryScore": 581,
        "gzHistoryRank": 2829,
        "gzPhysicsScore": 585,
        "gzPhysicsRank": 16079
      },
      {
        "name": "社会工作",
        "zjScore": 604,
        "zjRank": 50205,
        "gzHistoryScore": 542,
        "gzHistoryRank": 7255,
        "gzPhysicsScore": 529,
        "gzPhysicsRank": 42315
      },
      {
        "name": "外国语言文学类",
        "zjScore": 602,
        "zjRank": 52510,
        "gzHistoryScore": 547,
        "gzHistoryRank": 6619,
        "gzPhysicsScore": 547,
        "gzPhysicsRank": 32336
      },
      {
        "name": "经济统计学",
        "zjScore": 603,
        "zjRank": 50396,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 568,
        "gzPhysicsRank": 22585
      },
      {
        "name": "应用统计学",
        "zjScore": 607,
        "zjRank": 46245,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 576,
        "gzPhysicsRank": 19567
      },
      {
        "name": "金融数学",
        "zjScore": 599,
        "zjRank": 54931,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 561,
        "gzPhysicsRank": 25810
      },
      {
        "name": "数据科学与大数据技术",
        "zjScore": 606,
        "zjRank": 47206,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 578,
        "gzPhysicsRank": 18761
      },
      {
        "name": "汉语言文学",
        "zjScore": 614,
        "zjRank": 39061,
        "gzHistoryScore": 579,
        "gzHistoryRank": 2966,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "新闻传播学类",
        "zjScore": 605,
        "zjRank": 49115,
        "gzHistoryScore": 575,
        "gzHistoryRank": 3310,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "金融科技",
        "zjScore": 599,
        "zjRank": 55036,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 564,
        "gzPhysicsRank": 24519
      },
      {
        "name": "金融工程(金融科创)",
        "zjScore": 602,
        "zjRank": 51656,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 558,
        "gzPhysicsRank": 26798
      }
    ]
  },
  {
    "name": "温州医科大学",
    "region": "浙江",
    "city": "温州",
    "type": "普通本科",
    "tags": "",
    "zj": 544,
    "zjRank": 123190,
    "gzHistory": null,
    "gzHistoryRank": null,
    "gzPhysics": 486,
    "gzPhysicsRank": 72387,
    "majors": [
      {
        "name": "眼视光医学(5+3一体化)",
        "zjScore": 662,
        "zjRank": 7017,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 615,
        "gzPhysicsRank": 7377
      },
      {
        "name": "临床医学(5+3一体化)",
        "zjScore": 653,
        "zjRank": 10808,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 607,
        "gzPhysicsRank": 9416
      },
      {
        "name": "临床医学(5+3一体化，儿科学方向)",
        "zjScore": 642,
        "zjRank": 16670,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 607,
        "gzPhysicsRank": 9416
      },
      {
        "name": "临床医学(5+3一体化，麻醉学方向)",
        "zjScore": 651,
        "zjRank": 11658,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 607,
        "gzPhysicsRank": 9416
      },
      {
        "name": "临床医学(5+3一体化，放射医学方向)",
        "zjScore": 648,
        "zjRank": 13262,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 607,
        "gzPhysicsRank": 9416
      },
      {
        "name": "临床医学(5+3一体化，精神医学方向)",
        "zjScore": 649,
        "zjRank": 12869,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 607,
        "gzPhysicsRank": 9416
      },
      {
        "name": "临床医学(5+3一体化，老年医学方向)",
        "zjScore": 649,
        "zjRank": 12894,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 607,
        "gzPhysicsRank": 9416
      },
      {
        "name": "临床医学(5+3一体化，医学影像学方向)",
        "zjScore": 651,
        "zjRank": 11942,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 607,
        "gzPhysicsRank": 9416
      },
      {
        "name": "眼视光医学(新医科班)",
        "zjScore": 654,
        "zjRank": 10499,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 615,
        "gzPhysicsRank": 7377
      },
      {
        "name": "临床医学(新医科交大医学班)",
        "zjScore": 649,
        "zjRank": 13052,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 607,
        "gzPhysicsRank": 9416
      },
      {
        "name": "临床医学(检验医师培养试验班)",
        "zjScore": 637,
        "zjRank": 19905,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 607,
        "gzPhysicsRank": 9416
      },
      {
        "name": "眼视光医学",
        "zjScore": 644,
        "zjRank": 15485,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 615,
        "gzPhysicsRank": 7377
      },
      {
        "name": "临床医学",
        "zjScore": 624,
        "zjRank": 30442,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 607,
        "gzPhysicsRank": 9416
      },
      {
        "name": "儿科学",
        "zjScore": 603,
        "zjRank": 50567,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 584,
        "gzPhysicsRank": 16505
      },
      {
        "name": "医学影像学",
        "zjScore": 610,
        "zjRank": 42960,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 594,
        "gzPhysicsRank": 13247
      },
      {
        "name": "麻醉学",
        "zjScore": 621,
        "zjRank": 32593,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 607,
        "gzPhysicsRank": 9267
      },
      {
        "name": "精神医学",
        "zjScore": 600,
        "zjRank": 54024,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 572,
        "gzPhysicsRank": 20946
      },
      {
        "name": "基础医学(周健创新班)",
        "zjScore": 592,
        "zjRank": 63273,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 544,
        "gzPhysicsRank": 33759
      },
      {
        "name": "临床医学(中外合作办学)",
        "zjScore": 603,
        "zjRank": 50386,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 607,
        "gzPhysicsRank": 9416
      },
      {
        "name": "放射医学",
        "zjScore": 606,
        "zjRank": 47741,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 557,
        "gzPhysicsRank": 27616
      },
      {
        "name": "临床药学",
        "zjScore": 592,
        "zjRank": 63060,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 559,
        "gzPhysicsRank": 26581
      },
      {
        "name": "口腔医学",
        "zjScore": 641,
        "zjRank": 17366,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 607,
        "gzPhysicsRank": 9404
      },
      {
        "name": "预防医学",
        "zjScore": 568,
        "zjRank": 92861,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 528,
        "gzPhysicsRank": 42484
      },
      {
        "name": "中医学",
        "zjScore": 605,
        "zjRank": 48238,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 565,
        "gzPhysicsRank": 23949
      },
      {
        "name": "医学检验技术",
        "zjScore": 586,
        "zjRank": 70936,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 553,
        "gzPhysicsRank": 29523
      },
      {
        "name": "卫生检验与检疫",
        "zjScore": 578,
        "zjRank": 79771,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 519,
        "gzPhysicsRank": 48262
      },
      {
        "name": "康复治疗学",
        "zjScore": 575,
        "zjRank": 83407,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 554,
        "gzPhysicsRank": 28648
      },
      {
        "name": "药学(生物药学创新实验班)",
        "zjScore": 609,
        "zjRank": 44494,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 556,
        "gzPhysicsRank": 28085
      },
      {
        "name": "生物技术",
        "zjScore": 571,
        "zjRank": 88913,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 526,
        "gzPhysicsRank": 43717
      },
      {
        "name": "生物医学工程(眼视光工程新工科班)",
        "zjScore": 632,
        "zjRank": 24056,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 571,
        "gzPhysicsRank": 21462
      },
      {
        "name": "生物医学工程",
        "zjScore": 586,
        "zjRank": 70938,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 571,
        "gzPhysicsRank": 21462
      },
      {
        "name": "听力与言语康复学",
        "zjScore": 567,
        "zjRank": 93477,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 523,
        "gzPhysicsRank": 45518
      },
      {
        "name": "信息管理与信息系统",
        "zjScore": 573,
        "zjRank": 86561,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 522,
        "gzPhysicsRank": 46246
      },
      {
        "name": "运动康复",
        "zjScore": 599,
        "zjRank": 55326,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 527,
        "gzPhysicsRank": 43558
      },
      {
        "name": "应用心理学",
        "zjScore": 599,
        "zjRank": 55481,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 550,
        "gzPhysicsRank": 30934
      },
      {
        "name": "护理学(卓越班)",
        "zjScore": 580,
        "zjRank": 77395,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 519,
        "gzPhysicsRank": 48285
      },
      {
        "name": "护理学",
        "zjScore": 544,
        "zjRank": 123190,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 519,
        "gzPhysicsRank": 48285
      },
      {
        "name": "助产学",
        "zjScore": 559,
        "zjRank": 103627,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 517,
        "gzPhysicsRank": 49721
      },
      {
        "name": "药学",
        "zjScore": 578,
        "zjRank": 79916,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 556,
        "gzPhysicsRank": 28085
      },
      {
        "name": "中药学",
        "zjScore": 577,
        "zjRank": 81019,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 526,
        "gzPhysicsRank": 43880
      },
      {
        "name": "生物制药",
        "zjScore": 588,
        "zjRank": 67631,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 553,
        "gzPhysicsRank": 29508
      },
      {
        "name": "公共事业管理",
        "zjScore": 586,
        "zjRank": 70134,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 501,
        "gzPhysicsRank": 60896
      },
      {
        "name": "健康服务与管理",
        "zjScore": 591,
        "zjRank": 64201,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 515,
        "gzPhysicsRank": 50854
      },
      {
        "name": "法医学",
        "zjScore": 596,
        "zjRank": 58452,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 526,
        "gzPhysicsRank": 43835
      },
      {
        "name": "健康与医疗保障",
        "zjScore": 573,
        "zjRank": 86367,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 486,
        "gzPhysicsRank": 72387
      },
      {
        "name": "老年医学与健康",
        "zjScore": 574,
        "zjRank": 85213,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 517,
        "gzPhysicsRank": 49334
      },
      {
        "name": "智能医学工程",
        "zjScore": 594,
        "zjRank": 61050,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 517,
        "gzPhysicsRank": 49787
      }
    ]
  },
  {
    "name": "温州大学",
    "region": "浙江",
    "city": "温州",
    "type": "普通本科",
    "tags": "",
    "zj": 560,
    "zjRank": 102175,
    "gzHistory": 533,
    "gzHistoryRank": 8750,
    "gzPhysics": 493,
    "gzPhysicsRank": 66807,
    "majors": [
      {
        "name": "数学与应用数学(步青科学实验班)",
        "zjScore": 594,
        "zjRank": 60824,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 563,
        "gzPhysicsRank": 24958
      },
      {
        "name": "化学(步青科学实验班)",
        "zjScore": 585,
        "zjRank": 71171,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 539,
        "gzPhysicsRank": 36447
      },
      {
        "name": "生物科学(步青科学实验班)",
        "zjScore": 573,
        "zjRank": 85851,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 533,
        "gzPhysicsRank": 39958
      },
      {
        "name": "汉语言文学(步青科学实验班)",
        "zjScore": 609,
        "zjRank": 44880,
        "gzHistoryScore": 573,
        "gzHistoryRank": 3474,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "财务管理",
        "zjScore": 601,
        "zjRank": 53506,
        "gzHistoryScore": 557,
        "gzHistoryRank": 5238,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "国际经济与贸易",
        "zjScore": 595,
        "zjRank": 59927,
        "gzHistoryScore": 545,
        "gzHistoryRank": 6793,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "工商管理",
        "zjScore": 596,
        "zjRank": 59200,
        "gzHistoryScore": 544,
        "gzHistoryRank": 7013,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "金融工程",
        "zjScore": 575,
        "zjRank": 83430,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 533,
        "gzPhysicsRank": 39790
      },
      {
        "name": "法学",
        "zjScore": 608,
        "zjRank": 45710,
        "gzHistoryScore": 576,
        "gzHistoryRank": 3239,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "行政管理",
        "zjScore": 596,
        "zjRank": 59007,
        "gzHistoryScore": 541,
        "gzHistoryRank": 7402,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "国际经贸规则",
        "zjScore": 600,
        "zjRank": 54486,
        "gzHistoryScore": 568,
        "gzHistoryRank": 3964,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "思想政治教育(师范)",
        "zjScore": 606,
        "zjRank": 47625,
        "gzHistoryScore": 566,
        "gzHistoryRank": 4197,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "教育技术学(师范)",
        "zjScore": 574,
        "zjRank": 84734,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 531,
        "gzPhysicsRank": 41038
      },
      {
        "name": "小学教育(师范)",
        "zjScore": 599,
        "zjRank": 55719,
        "gzHistoryScore": 540,
        "gzHistoryRank": 7532,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "学前教育(师范)",
        "zjScore": 590,
        "zjRank": 66272,
        "gzHistoryScore": 533,
        "gzHistoryRank": 8750,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "应用心理学(师范)",
        "zjScore": 597,
        "zjRank": 57106,
        "gzHistoryScore": 545,
        "gzHistoryRank": 6779,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "广告学",
        "zjScore": 593,
        "zjRank": 61857,
        "gzHistoryScore": 541,
        "gzHistoryRank": 7510,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "汉语言文学(师范)",
        "zjScore": 609,
        "zjRank": 44867,
        "gzHistoryScore": 573,
        "gzHistoryRank": 3474,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "汉语言文学(创意中文实验班)",
        "zjScore": 607,
        "zjRank": 46254,
        "gzHistoryScore": 573,
        "gzHistoryRank": 3474,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "历史学(师范)",
        "zjScore": 605,
        "zjRank": 48894,
        "gzHistoryScore": 558,
        "gzHistoryRank": 5104,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "英语(师范)",
        "zjScore": 599,
        "zjRank": 55704,
        "gzHistoryScore": 560,
        "gzHistoryRank": 4879,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "翻译",
        "zjScore": 592,
        "zjRank": 63662,
        "gzHistoryScore": 541,
        "gzHistoryRank": 7460,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "数学与应用数学(师范)",
        "zjScore": 585,
        "zjRank": 71559,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 563,
        "gzPhysicsRank": 24958
      },
      {
        "name": "应用统计学",
        "zjScore": 586,
        "zjRank": 70334,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 548,
        "gzPhysicsRank": 31558
      },
      {
        "name": "物理学(师范)",
        "zjScore": 579,
        "zjRank": 78854,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 546,
        "gzPhysicsRank": 32721
      },
      {
        "name": "信息与计算科学",
        "zjScore": 594,
        "zjRank": 60860,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 557,
        "gzPhysicsRank": 27680
      },
      {
        "name": "电气工程及其自动化(卓工超豪示范班)",
        "zjScore": 602,
        "zjRank": 51572,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 591,
        "gzPhysicsRank": 14107
      },
      {
        "name": "电子信息科学与技术",
        "zjScore": 593,
        "zjRank": 62036,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 569,
        "gzPhysicsRank": 22277
      },
      {
        "name": "集成电路设计与集成系统",
        "zjScore": 592,
        "zjRank": 63383,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 572,
        "gzPhysicsRank": 21139
      },
      {
        "name": "计算机科学与技术",
        "zjScore": 599,
        "zjRank": 55103,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 502,
        "gzPhysicsRank": 60053
      },
      {
        "name": "网络工程(卓工超豪示范班)",
        "zjScore": 598,
        "zjRank": 56693,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 568,
        "gzPhysicsRank": 22735
      },
      {
        "name": "数据科学与大数据技术",
        "zjScore": 594,
        "zjRank": 60537,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 575,
        "gzPhysicsRank": 19962
      },
      {
        "name": "人工智能",
        "zjScore": 594,
        "zjRank": 60907,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 567,
        "gzPhysicsRank": 22918
      },
      {
        "name": "化学(师范)",
        "zjScore": 577,
        "zjRank": 82051,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 539,
        "gzPhysicsRank": 36447
      },
      {
        "name": "材料科学与工程",
        "zjScore": 584,
        "zjRank": 72841,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 549,
        "gzPhysicsRank": 31167
      },
      {
        "name": "应用化学",
        "zjScore": 575,
        "zjRank": 83654,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 534,
        "gzPhysicsRank": 39361
      },
      {
        "name": "能源化学",
        "zjScore": 581,
        "zjRank": 76136,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 548,
        "gzPhysicsRank": 31877
      },
      {
        "name": "环境工程",
        "zjScore": 577,
        "zjRank": 80922,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 515,
        "gzPhysicsRank": 50660
      },
      {
        "name": "生物技术",
        "zjScore": 571,
        "zjRank": 89102,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 523,
        "gzPhysicsRank": 45930
      },
      {
        "name": "生物科学(师范)",
        "zjScore": 570,
        "zjRank": 90521,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 533,
        "gzPhysicsRank": 39958
      },
      {
        "name": "生物科学(创新班)",
        "zjScore": 573,
        "zjRank": 85944,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 533,
        "gzPhysicsRank": 39958
      },
      {
        "name": "生态学",
        "zjScore": 571,
        "zjRank": 89217,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 510,
        "gzPhysicsRank": 53926
      },
      {
        "name": "工业工程",
        "zjScore": 586,
        "zjRank": 70908,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 557,
        "gzPhysicsRank": 27476
      },
      {
        "name": "车辆工程",
        "zjScore": 590,
        "zjRank": 65494,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 569,
        "gzPhysicsRank": 22371
      },
      {
        "name": "机械工程(卓工超豪示范班)",
        "zjScore": 597,
        "zjRank": 57616,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 515,
        "gzPhysicsRank": 51158
      },
      {
        "name": "机械工程(中外合作办学)",
        "zjScore": 579,
        "zjRank": 79365,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 515,
        "gzPhysicsRank": 51158
      },
      {
        "name": "智能制造工程",
        "zjScore": 594,
        "zjRank": 61195,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 573,
        "gzPhysicsRank": 20489
      },
      {
        "name": "建筑学",
        "zjScore": 588,
        "zjRank": 68555,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 502,
        "gzPhysicsRank": 60024
      },
      {
        "name": "土木工程",
        "zjScore": 573,
        "zjRank": 85960,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 493,
        "gzPhysicsRank": 66807
      },
      {
        "name": "城市地下空间工程",
        "zjScore": 574,
        "zjRank": 84652,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 511,
        "gzPhysicsRank": 53836
      },
      {
        "name": "计算机科学与技术(中外合作办学)",
        "zjScore": 574,
        "zjRank": 85247,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 502,
        "gzPhysicsRank": 60053
      },
      {
        "name": "应用化学(中外合作办学)",
        "zjScore": 560,
        "zjRank": 102175,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 534,
        "gzPhysicsRank": 39361
      }
    ]
  },
  {
    "name": "温州理工学院",
    "region": "浙江",
    "city": "温州",
    "type": "普通本科",
    "tags": "",
    "zj": 553,
    "zjRank": 111649,
    "gzHistory": 491,
    "gzHistoryRank": 18948,
    "gzPhysics": 491,
    "gzPhysicsRank": 67942,
    "majors": [
      {
        "name": "金融科技",
        "zjScore": 553,
        "zjRank": 111649,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 499,
        "gzPhysicsRank": 62318
      },
      {
        "name": "国际经济与贸易",
        "zjScore": 575,
        "zjRank": 84276,
        "gzHistoryScore": 519,
        "gzHistoryRank": 11654,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "工商管理",
        "zjScore": 577,
        "zjRank": 82037,
        "gzHistoryScore": 511,
        "gzHistoryRank": 13485,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "跨境电子商务",
        "zjScore": 574,
        "zjRank": 85690,
        "gzHistoryScore": 514,
        "gzHistoryRank": 12747,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "法学",
        "zjScore": 582,
        "zjRank": 75090,
        "gzHistoryScore": 539,
        "gzHistoryRank": 7703,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "汉语言文学",
        "zjScore": 578,
        "zjRank": 80484,
        "gzHistoryScore": 532,
        "gzHistoryRank": 8946,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "网络与新媒体",
        "zjScore": 575,
        "zjRank": 83570,
        "gzHistoryScore": 528,
        "gzHistoryRank": 9759,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "计算机科学与技术",
        "zjScore": 560,
        "zjRank": 102507,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 549,
        "gzPhysicsRank": 31406
      },
      {
        "name": "数据科学与大数据技术",
        "zjScore": 558,
        "zjRank": 104773,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 541,
        "gzPhysicsRank": 35314
      },
      {
        "name": "人工智能",
        "zjScore": 560,
        "zjRank": 102170,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 541,
        "gzPhysicsRank": 35555
      },
      {
        "name": "机械工程",
        "zjScore": 571,
        "zjRank": 89507,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 524,
        "gzPhysicsRank": 45194
      },
      {
        "name": "机器人工程",
        "zjScore": 560,
        "zjRank": 102702,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 525,
        "gzPhysicsRank": 44451
      },
      {
        "name": "新能源汽车工程",
        "zjScore": 567,
        "zjRank": 93575,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 537,
        "gzPhysicsRank": 37411
      },
      {
        "name": "物联网工程",
        "zjScore": 559,
        "zjRank": 103665,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 524,
        "gzPhysicsRank": 45437
      },
      {
        "name": "建筑环境与能源应用工程",
        "zjScore": 556,
        "zjRank": 107279,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 491,
        "gzPhysicsRank": 67942
      },
      {
        "name": "建筑学",
        "zjScore": 571,
        "zjRank": 89050,
        "gzHistoryScore": 491,
        "gzHistoryRank": 18948,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "智能建造",
        "zjScore": 560,
        "zjRank": 102446,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 505,
        "gzPhysicsRank": 57522
      },
      {
        "name": "创业管理",
        "zjScore": 574,
        "zjRank": 84728,
        "gzHistoryScore": 503,
        "gzHistoryRank": 15644,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      }
    ]
  },
  {
    "name": "湖州学院",
    "region": "浙江",
    "city": "湖州",
    "type": "普通本科",
    "tags": "",
    "zj": 557,
    "zjRank": 106069,
    "gzHistory": 508,
    "gzHistoryRank": 14280,
    "gzPhysics": 520,
    "gzPhysicsRank": 47366,
    "majors": [
      {
        "name": "电气工程及其自动化",
        "zjScore": 563,
        "zjRank": 98879,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 538,
        "gzPhysicsRank": 37066
      },
      {
        "name": "软件工程",
        "zjScore": 557,
        "zjRank": 106069,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 525,
        "gzPhysicsRank": 44711
      },
      {
        "name": "电子信息工程",
        "zjScore": 559,
        "zjRank": 103644,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 520,
        "gzPhysicsRank": 47366
      },
      {
        "name": "国际经济与贸易",
        "zjScore": 571,
        "zjRank": 89046,
        "gzHistoryScore": 513,
        "gzHistoryRank": 12951,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "跨境电子商务",
        "zjScore": 571,
        "zjRank": 89283,
        "gzHistoryScore": 508,
        "gzHistoryRank": 14280,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "供应链管理",
        "zjScore": 573,
        "zjRank": 86723,
        "gzHistoryScore": 509,
        "gzHistoryRank": 14008,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      }
    ]
  },
  {
    "name": "浙江海洋大学",
    "region": "浙江",
    "city": "舟山",
    "type": "普通本科",
    "tags": "",
    "zj": 565,
    "zjRank": 96140,
    "gzHistory": 514,
    "gzHistoryRank": 12818,
    "gzPhysics": 495,
    "gzPhysicsRank": 65176,
    "majors": [
      {
        "name": "海洋科学(星颉实验班)",
        "zjScore": 589,
        "zjRank": 66759,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 529,
        "gzPhysicsRank": 41954
      },
      {
        "name": "海洋科学",
        "zjScore": 573,
        "zjRank": 86964,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 529,
        "gzPhysicsRank": 41954
      },
      {
        "name": "智慧海洋技术",
        "zjScore": 574,
        "zjRank": 85497,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 527,
        "gzPhysicsRank": 43479
      },
      {
        "name": "生物科学",
        "zjScore": 567,
        "zjRank": 93700,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 513,
        "gzPhysicsRank": 52053
      },
      {
        "name": "水产养殖学",
        "zjScore": 568,
        "zjRank": 92283,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 502,
        "gzPhysicsRank": 59887
      },
      {
        "name": "海洋资源与环境",
        "zjScore": 568,
        "zjRank": 93381,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 516,
        "gzPhysicsRank": 50017
      },
      {
        "name": "海洋渔业科学与技术",
        "zjScore": 571,
        "zjRank": 88408,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 524,
        "gzPhysicsRank": 45166
      },
      {
        "name": "水族科学与技术",
        "zjScore": 567,
        "zjRank": 94086,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 503,
        "gzPhysicsRank": 59409
      },
      {
        "name": "食品科学与工程",
        "zjScore": 568,
        "zjRank": 92585,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 516,
        "gzPhysicsRank": 49966
      },
      {
        "name": "食品质量与安全",
        "zjScore": 568,
        "zjRank": 92170,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 518,
        "gzPhysicsRank": 49015
      },
      {
        "name": "药学",
        "zjScore": 566,
        "zjRank": 94809,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 514,
        "gzPhysicsRank": 51670
      },
      {
        "name": "船舶与海洋工程",
        "zjScore": 582,
        "zjRank": 75483,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 557,
        "gzPhysicsRank": 27471
      },
      {
        "name": "海洋工程与技术",
        "zjScore": 578,
        "zjRank": 79776,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 553,
        "gzPhysicsRank": 29448
      },
      {
        "name": "轮机工程(船机修造方向)",
        "zjScore": 578,
        "zjRank": 80380,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 545,
        "gzPhysicsRank": 33280
      },
      {
        "name": "能源与动力工程",
        "zjScore": 581,
        "zjRank": 76680,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 554,
        "gzPhysicsRank": 28812
      },
      {
        "name": "机械设计制造及其自动化",
        "zjScore": 583,
        "zjRank": 73701,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 566,
        "gzPhysicsRank": 23664
      },
      {
        "name": "电气工程及其自动化",
        "zjScore": 588,
        "zjRank": 68535,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 579,
        "gzPhysicsRank": 18225
      },
      {
        "name": "土木工程",
        "zjScore": 565,
        "zjRank": 96140,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 495,
        "gzPhysicsRank": 65176
      },
      {
        "name": "港口航道与海岸工程",
        "zjScore": 575,
        "zjRank": 84562,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 532,
        "gzPhysicsRank": 40360
      },
      {
        "name": "机器人工程",
        "zjScore": 583,
        "zjRank": 74204,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 553,
        "gzPhysicsRank": 29111
      },
      {
        "name": "油气储运工程",
        "zjScore": 570,
        "zjRank": 89944,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 528,
        "gzPhysicsRank": 42649
      },
      {
        "name": "海洋油气工程",
        "zjScore": 572,
        "zjRank": 88142,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 529,
        "gzPhysicsRank": 42006
      },
      {
        "name": "化学工程与工艺",
        "zjScore": 571,
        "zjRank": 88501,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 517,
        "gzPhysicsRank": 49831
      },
      {
        "name": "环境科学与工程",
        "zjScore": 569,
        "zjRank": 91696,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 509,
        "gzPhysicsRank": 54911
      },
      {
        "name": "安全工程",
        "zjScore": 568,
        "zjRank": 92150,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 514,
        "gzPhysicsRank": 51836
      },
      {
        "name": "数据科学与大数据技术",
        "zjScore": 581,
        "zjRank": 76226,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 552,
        "gzPhysicsRank": 29876
      },
      {
        "name": "计算机科学与技术",
        "zjScore": 588,
        "zjRank": 68191,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 565,
        "gzPhysicsRank": 24045
      },
      {
        "name": "电子信息工程",
        "zjScore": 584,
        "zjRank": 72778,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 559,
        "gzPhysicsRank": 26474
      },
      {
        "name": "数学与应用数学(师范)",
        "zjScore": 576,
        "zjRank": 82852,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 538,
        "gzPhysicsRank": 37246
      },
      {
        "name": "物理学(师范)",
        "zjScore": 575,
        "zjRank": 83773,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 531,
        "gzPhysicsRank": 40858
      },
      {
        "name": "船舶与海洋工程(中外合作办学)",
        "zjScore": 565,
        "zjRank": 96523,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 557,
        "gzPhysicsRank": 27471
      },
      {
        "name": "数字经济",
        "zjScore": 576,
        "zjRank": 82823,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 531,
        "gzPhysicsRank": 41005
      },
      {
        "name": "护理学",
        "zjScore": 577,
        "zjRank": 81889,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 501,
        "gzPhysicsRank": 60328
      },
      {
        "name": "历史学(师范)",
        "zjScore": 591,
        "zjRank": 64870,
        "gzHistoryScore": 544,
        "gzHistoryRank": 6947,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "财务管理",
        "zjScore": 595,
        "zjRank": 60092,
        "gzHistoryScore": 548,
        "gzHistoryRank": 6424,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "旅游管理",
        "zjScore": 585,
        "zjRank": 72037,
        "gzHistoryScore": 514,
        "gzHistoryRank": 12818,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "物流管理",
        "zjScore": 586,
        "zjRank": 70923,
        "gzHistoryScore": 525,
        "gzHistoryRank": 10324,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "英语(师范)",
        "zjScore": 590,
        "zjRank": 66191,
        "gzHistoryScore": 537,
        "gzHistoryRank": 8173,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "英语",
        "zjScore": 586,
        "zjRank": 70646,
        "gzHistoryScore": 537,
        "gzHistoryRank": 8173,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "商务英语",
        "zjScore": 585,
        "zjRank": 71964,
        "gzHistoryScore": 528,
        "gzHistoryRank": 9656,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      }
    ]
  },
  {
    "name": "衢州学院",
    "region": "浙江",
    "city": "衢州",
    "type": "普通本科",
    "tags": "",
    "zj": 540,
    "zjRank": 127820,
    "gzHistory": 488,
    "gzHistoryRank": 19993,
    "gzPhysics": 458,
    "gzPhysicsRank": 97389,
    "majors": [
      {
        "name": "化学工程与工艺",
        "zjScore": 543,
        "zjRank": 124498,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 476,
        "gzPhysicsRank": 80347
      },
      {
        "name": "环境工程",
        "zjScore": 540,
        "zjRank": 127820,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 462,
        "gzPhysicsRank": 92871
      },
      {
        "name": "高分子材料与工程",
        "zjScore": 546,
        "zjRank": 120452,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 490,
        "gzPhysicsRank": 68961
      },
      {
        "name": "新能源材料与器件",
        "zjScore": 548,
        "zjRank": 117377,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 498,
        "gzPhysicsRank": 62733
      },
      {
        "name": "安全工程",
        "zjScore": 544,
        "zjRank": 123306,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 475,
        "gzPhysicsRank": 81852
      },
      {
        "name": "机械设计制造及其自动化",
        "zjScore": 555,
        "zjRank": 109329,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 516,
        "gzPhysicsRank": 50150
      },
      {
        "name": "材料成型及控制工程",
        "zjScore": 549,
        "zjRank": 116537,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 497,
        "gzPhysicsRank": 63223
      },
      {
        "name": "机械电子工程",
        "zjScore": 552,
        "zjRank": 112581,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 514,
        "gzPhysicsRank": 51766
      },
      {
        "name": "机器人工程",
        "zjScore": 550,
        "zjRank": 115617,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 501,
        "gzPhysicsRank": 60898
      },
      {
        "name": "智能制造工程",
        "zjScore": 549,
        "zjRank": 116161,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 503,
        "gzPhysicsRank": 59356
      },
      {
        "name": "储能科学与工程",
        "zjScore": 550,
        "zjRank": 115031,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 501,
        "gzPhysicsRank": 60553
      },
      {
        "name": "土木工程",
        "zjScore": 540,
        "zjRank": 128560,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 458,
        "gzPhysicsRank": 97389
      },
      {
        "name": "工程管理",
        "zjScore": 547,
        "zjRank": 118829,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 469,
        "gzPhysicsRank": 86702
      },
      {
        "name": "建筑学",
        "zjScore": 568,
        "zjRank": 92879,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 460,
        "gzPhysicsRank": 95478
      },
      {
        "name": "智能建造",
        "zjScore": 543,
        "zjRank": 123881,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 477,
        "gzPhysicsRank": 79886
      },
      {
        "name": "电气工程及其自动化",
        "zjScore": 558,
        "zjRank": 105075,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 524,
        "gzPhysicsRank": 45302
      },
      {
        "name": "自动化",
        "zjScore": 554,
        "zjRank": 110297,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 514,
        "gzPhysicsRank": 51286
      },
      {
        "name": "数据科学与大数据技术",
        "zjScore": 551,
        "zjRank": 114088,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 508,
        "gzPhysicsRank": 55813
      },
      {
        "name": "人工智能",
        "zjScore": 550,
        "zjRank": 115425,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 501,
        "gzPhysicsRank": 60223
      },
      {
        "name": "人力资源管理",
        "zjScore": 571,
        "zjRank": 89642,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 467,
        "gzPhysicsRank": 88615
      },
      {
        "name": "电子商务",
        "zjScore": 569,
        "zjRank": 91590,
        "gzHistoryScore": 499,
        "gzHistoryRank": 16739,
        "gzPhysicsScore": 473,
        "gzPhysicsRank": 82927
      },
      {
        "name": "互联网金融",
        "zjScore": 541,
        "zjRank": 126660,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 476,
        "gzPhysicsRank": 80413
      },
      {
        "name": "旅游管理与服务教育",
        "zjScore": 568,
        "zjRank": 92564,
        "gzHistoryScore": 488,
        "gzHistoryRank": 19993,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "城市管理",
        "zjScore": 569,
        "zjRank": 91593,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 465,
        "gzPhysicsRank": 90962
      },
      {
        "name": "汉语言文学(师范)",
        "zjScore": 580,
        "zjRank": 78355,
        "gzHistoryScore": 513,
        "gzHistoryRank": 12924,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      }
    ]
  },
  {
    "name": "浙江师范大学",
    "region": "浙江",
    "city": "金华",
    "type": "普通本科",
    "tags": "",
    "zj": 584,
    "zjRank": 72941,
    "gzHistory": 541,
    "gzHistoryRank": 7406,
    "gzPhysics": 504,
    "gzPhysicsRank": 58138,
    "majors": [
      {
        "name": "会计学(数智会计)",
        "zjScore": 612,
        "zjRank": 41493,
        "gzHistoryScore": 563,
        "gzHistoryRank": 4544,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "电子商务",
        "zjScore": 602,
        "zjRank": 52322,
        "gzHistoryScore": 544,
        "gzHistoryRank": 7066,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "工商管理(数智商业管理)",
        "zjScore": 603,
        "zjRank": 51447,
        "gzHistoryScore": 549,
        "gzHistoryRank": 6264,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "国际经济与贸易",
        "zjScore": 601,
        "zjRank": 53135,
        "gzHistoryScore": 546,
        "gzHistoryRank": 6719,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "金融学",
        "zjScore": 603,
        "zjRank": 51400,
        "gzHistoryScore": 541,
        "gzHistoryRank": 7406,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "小学教育(师范)",
        "zjScore": 619,
        "zjRank": 34831,
        "gzHistoryScore": 558,
        "gzHistoryRank": 5143,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "教育技术学(信息科技与AI教育)(师范)",
        "zjScore": 591,
        "zjRank": 64332,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 554,
        "gzPhysicsRank": 28929
      },
      {
        "name": "小学教育(中外合作办学)(师范)",
        "zjScore": 589,
        "zjRank": 67123,
        "gzHistoryScore": 558,
        "gzHistoryRank": 5143,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "应用心理学(师范)",
        "zjScore": 585,
        "zjRank": 71234,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 558,
        "gzPhysicsRank": 26892
      },
      {
        "name": "学前教育(师范)",
        "zjScore": 597,
        "zjRank": 57179,
        "gzHistoryScore": 545,
        "gzHistoryRank": 6782,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "特殊教育(师范)",
        "zjScore": 605,
        "zjRank": 49022,
        "gzHistoryScore": 556,
        "gzHistoryRank": 5329,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "汉语言文学(师范)",
        "zjScore": 634,
        "zjRank": 22689,
        "gzHistoryScore": 590,
        "gzHistoryRank": 2177,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "历史学(师范)",
        "zjScore": 626,
        "zjRank": 28841,
        "gzHistoryScore": 577,
        "gzHistoryRank": 3157,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "英语(师范)",
        "zjScore": 616,
        "zjRank": 37671,
        "gzHistoryScore": 587,
        "gzHistoryRank": 2386,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "信息与计算科学",
        "zjScore": 607,
        "zjRank": 46469,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 565,
        "gzPhysicsRank": 23854
      },
      {
        "name": "计算机科学与技术(师范)",
        "zjScore": 606,
        "zjRank": 47315,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 577,
        "gzPhysicsRank": 19070
      },
      {
        "name": "计算机科学与技术",
        "zjScore": 611,
        "zjRank": 42340,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 577,
        "gzPhysicsRank": 19070
      },
      {
        "name": "软件工程",
        "zjScore": 607,
        "zjRank": 46838,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 540,
        "gzPhysicsRank": 36006
      },
      {
        "name": "软件工程(中外合作办学)",
        "zjScore": 595,
        "zjRank": 59424,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 540,
        "gzPhysicsRank": 36006
      },
      {
        "name": "智能科学与技术",
        "zjScore": 606,
        "zjRank": 47358,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 569,
        "gzPhysicsRank": 22332
      },
      {
        "name": "人工智能(智能精准诊疗)",
        "zjScore": 608,
        "zjRank": 45086,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 566,
        "gzPhysicsRank": 23358
      },
      {
        "name": "材料科学与工程",
        "zjScore": 601,
        "zjRank": 53513,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 550,
        "gzPhysicsRank": 30486
      },
      {
        "name": "光电信息科学与工程",
        "zjScore": 604,
        "zjRank": 49948,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 566,
        "gzPhysicsRank": 23565
      },
      {
        "name": "电子信息工程",
        "zjScore": 606,
        "zjRank": 47725,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 573,
        "gzPhysicsRank": 20515
      },
      {
        "name": "化学(师范)",
        "zjScore": 601,
        "zjRank": 53065,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 541,
        "gzPhysicsRank": 35560
      },
      {
        "name": "药学",
        "zjScore": 585,
        "zjRank": 71227,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 526,
        "gzPhysicsRank": 43618
      },
      {
        "name": "生物科学(师范)",
        "zjScore": 592,
        "zjRank": 63166,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 567,
        "gzPhysicsRank": 23205
      },
      {
        "name": "科学教育(师范)",
        "zjScore": 594,
        "zjRank": 60877,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 543,
        "gzPhysicsRank": 34258
      },
      {
        "name": "生物技术(制药)",
        "zjScore": 584,
        "zjRank": 72941,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 522,
        "gzPhysicsRank": 46150
      },
      {
        "name": "环境科学与工程",
        "zjScore": 584,
        "zjRank": 72873,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 527,
        "gzPhysicsRank": 43204
      },
      {
        "name": "城乡规划",
        "zjScore": 601,
        "zjRank": 53377,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 504,
        "gzPhysicsRank": 58138
      },
      {
        "name": "地理信息科学",
        "zjScore": 615,
        "zjRank": 38768,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 542,
        "gzPhysicsRank": 34547
      },
      {
        "name": "智能制造工程",
        "zjScore": 601,
        "zjRank": 52861,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 560,
        "gzPhysicsRank": 26106
      },
      {
        "name": "机器人工程",
        "zjScore": 602,
        "zjRank": 51792,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 559,
        "gzPhysicsRank": 26631
      },
      {
        "name": "交通运输(数智交通)",
        "zjScore": 590,
        "zjRank": 65355,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 541,
        "gzPhysicsRank": 35162
      },
      {
        "name": "汉语国际教育(师范)",
        "zjScore": 611,
        "zjRank": 42819,
        "gzHistoryScore": 573,
        "gzHistoryRank": 3516,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "社会工作",
        "zjScore": 599,
        "zjRank": 55211,
        "gzHistoryScore": 543,
        "gzHistoryRank": 7153,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "非物质文化遗产保护",
        "zjScore": 608,
        "zjRank": 45483,
        "gzHistoryScore": 547,
        "gzHistoryRank": 6515,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "化学(能源与催化材料)",
        "zjScore": 601,
        "zjRank": 52710,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 541,
        "gzPhysicsRank": 35560
      },
      {
        "name": "人工智能(智能感知与计算)",
        "zjScore": 613,
        "zjRank": 40249,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 566,
        "gzPhysicsRank": 23358
      }
    ]
  },
  {
    "name": "温州肯恩大学",
    "region": "浙江",
    "city": "温州",
    "type": "中外合作",
    "tags": "中外合作",
    "zj": 581,
    "zjRank": 76878,
    "gzHistory": 472,
    "gzHistoryRank": 25351,
    "gzPhysics": 445,
    "gzPhysicsRank": 110063,
    "majors": [
      {
        "name": "金融学(中外合作办学)(国际金融方向)",
        "zjScore": 582,
        "zjRank": 74797,
        "gzHistoryScore": 472,
        "gzHistoryRank": 25351,
        "gzPhysicsScore": 487,
        "gzPhysicsRank": 71074
      },
      {
        "name": "会计学(中外合作办学)(国际会计方向)",
        "zjScore": 584,
        "zjRank": 72408,
        "gzHistoryScore": 486,
        "gzHistoryRank": 20633,
        "gzPhysicsScore": 494,
        "gzPhysicsRank": 65622
      },
      {
        "name": "英语(中外合作办学)",
        "zjScore": 581,
        "zjRank": 76878,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 471,
        "gzPhysicsRank": 85483
      },
      {
        "name": "心理学(中外合作办学)",
        "zjScore": 582,
        "zjRank": 75814,
        "gzHistoryScore": 510,
        "gzHistoryRank": 13713,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "数学与应用数学(中外合作办学)(数据分析方向)",
        "zjScore": 588,
        "zjRank": 68269,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 471,
        "gzPhysicsRank": 85505
      },
      {
        "name": "计算机科学与技术(中外合作办学)",
        "zjScore": 586,
        "zjRank": 69987,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 445,
        "gzPhysicsRank": 110063
      }
    ]
  },
  {
    "name": "浙江广厦建设职业技术大学",
    "region": "浙江",
    "city": "东阳",
    "type": "职业本科",
    "tags": "民办/职业本科",
    "zj": 494,
    "zjRank": 183892,
    "gzHistory": 445,
    "gzHistoryRank": 35526,
    "gzPhysics": 398,
    "gzPhysicsRank": 154063,
    "majors": [
      {
        "name": "智能建造工程",
        "zjScore": 494,
        "zjRank": 183892,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 410,
        "gzPhysicsRank": 143891
      },
      {
        "name": "道路与桥梁工程",
        "zjScore": 494,
        "zjRank": null,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 437,
        "gzPhysicsRank": 117557
      },
      {
        "name": "园林景观工程",
        "zjScore": 527,
        "zjRank": 144841,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 399,
        "gzPhysicsRank": 153246
      },
      {
        "name": "工程造价",
        "zjScore": 494,
        "zjRank": null,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 398,
        "gzPhysicsRank": 154063
      },
      {
        "name": "大数据与会计",
        "zjScore": 538,
        "zjRank": 130423,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 400,
        "gzPhysicsRank": 152692
      },
      {
        "name": "无人机系统应用技术",
        "zjScore": 507,
        "zjRank": 168622,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 415,
        "gzPhysicsRank": 139460
      },
      {
        "name": "民航运输服务与管理",
        "zjScore": 534,
        "zjRank": 136295,
        "gzHistoryScore": 445,
        "gzHistoryRank": 35526,
        "gzPhysicsScore": 399,
        "gzPhysicsRank": 153902
      },
      {
        "name": "智慧机场运行与管理",
        "zjScore": 532,
        "zjRank": 138430,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 420,
        "gzPhysicsRank": 134428
      },
      {
        "name": "机器人技术",
        "zjScore": 509,
        "zjRank": 167006,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 426,
        "gzPhysicsRank": 128108
      },
      {
        "name": "智能制造工程技术",
        "zjScore": 510,
        "zjRank": 165847,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 419,
        "gzPhysicsRank": 135367
      },
      {
        "name": "机械电子工程技术",
        "zjScore": 512,
        "zjRank": 162635,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 435,
        "gzPhysicsRank": 120044
      },
      {
        "name": "计算机应用工程",
        "zjScore": 507,
        "zjRank": 168699,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 404,
        "gzPhysicsRank": 148653
      },
      {
        "name": "软件工程技术",
        "zjScore": 502,
        "zjRank": 174814,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 405,
        "gzPhysicsRank": 148445
      },
      {
        "name": "虚拟现实技术",
        "zjScore": 500,
        "zjRank": 177299,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 401,
        "gzPhysicsRank": 151913
      }
    ]
  },
  {
    "name": "浙江机电职业技术大学",
    "region": "浙江",
    "city": "杭州",
    "type": "职业本科",
    "tags": "职业本科",
    "zj": 511,
    "zjRank": 164075,
    "gzHistory": 487,
    "gzHistoryRank": 20257,
    "gzPhysics": 483,
    "gzPhysicsRank": 74375,
    "majors": [
      {
        "name": "机械设计制造及自动化",
        "zjScore": 562,
        "zjRank": 99840,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 517,
        "gzPhysicsRank": 49676
      },
      {
        "name": "数控技术",
        "zjScore": 548,
        "zjRank": 118266,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 486,
        "gzPhysicsRank": 71716
      },
      {
        "name": "装备智能化技术",
        "zjScore": 546,
        "zjRank": 120742,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 491,
        "gzPhysicsRank": 67880
      },
      {
        "name": "机械电子工程技术",
        "zjScore": 553,
        "zjRank": 111065,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 505,
        "gzPhysicsRank": 57848
      },
      {
        "name": "电气工程及自动化",
        "zjScore": 558,
        "zjRank": 104908,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 511,
        "gzPhysicsRank": 53694
      },
      {
        "name": "智能控制技术",
        "zjScore": 549,
        "zjRank": 116124,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 493,
        "gzPhysicsRank": 66268
      },
      {
        "name": "工业互联网技术",
        "zjScore": 542,
        "zjRank": 125334,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 486,
        "gzPhysicsRank": 72193
      },
      {
        "name": "机器人技术",
        "zjScore": 549,
        "zjRank": 116363,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 500,
        "gzPhysicsRank": 61526
      },
      {
        "name": "航空复合材料智造工程技术",
        "zjScore": 543,
        "zjRank": 124344,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 489,
        "gzPhysicsRank": 69517
      },
      {
        "name": "智能网联汽车工程技术",
        "zjScore": 542,
        "zjRank": 125794,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 489,
        "gzPhysicsRank": 69362
      },
      {
        "name": "城市轨道交通信号与控制技术",
        "zjScore": 584,
        "zjRank": 73471,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 483,
        "gzPhysicsRank": 74375
      },
      {
        "name": "城市轨道交通设备与控制技术",
        "zjScore": 586,
        "zjRank": 70367,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 486,
        "gzPhysicsRank": 72476
      },
      {
        "name": "大数据工程技术",
        "zjScore": 544,
        "zjRank": 123080,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 487,
        "gzPhysicsRank": 71229
      },
      {
        "name": "集成电路工程技术",
        "zjScore": 544,
        "zjRank": 122967,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 492,
        "gzPhysicsRank": 67628
      },
      {
        "name": "跨境电子商务",
        "zjScore": 568,
        "zjRank": 93374,
        "gzHistoryScore": 487,
        "gzHistoryRank": 20257,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "跨境电子商务",
        "zjScore": 525,
        "zjRank": 147635,
        "gzHistoryScore": 487,
        "gzHistoryRank": 20257,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "跨境电子商务(中外合作办学)",
        "zjScore": 511,
        "zjRank": 164075,
        "gzHistoryScore": 487,
        "gzHistoryRank": 20257,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      }
    ]
  },
  {
    "name": "浙江药科职业大学",
    "region": "浙江",
    "city": "杭州",
    "type": "职业本科",
    "tags": "职业本科",
    "zj": 529,
    "zjRank": 142535,
    "gzHistory": 486,
    "gzHistoryRank": 20456,
    "gzPhysics": 468,
    "gzPhysicsRank": 87808,
    "majors": [
      {
        "name": "药学",
        "zjScore": 533,
        "zjRank": 136419,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 485,
        "gzPhysicsRank": 73089
      },
      {
        "name": "制药工程技术",
        "zjScore": 531,
        "zjRank": 139551,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 482,
        "gzPhysicsRank": 75619
      },
      {
        "name": "企业数字化管理",
        "zjScore": 563,
        "zjRank": 99372,
        "gzHistoryScore": 489,
        "gzHistoryRank": 19456,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "应用英语",
        "zjScore": 563,
        "zjRank": 98837,
        "gzHistoryScore": 486,
        "gzHistoryRank": 20456,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "康复工程技术",
        "zjScore": 529,
        "zjRank": 142535,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 468,
        "gzPhysicsRank": 87808
      }
    ]
  },
  {
    "name": "金华职业技术大学",
    "region": "浙江",
    "city": "金华",
    "type": "职业本科",
    "tags": "职业本科",
    "zj": 520,
    "zjRank": 153999,
    "gzHistory": 485,
    "gzHistoryRank": 20749,
    "gzPhysics": 459,
    "gzPhysicsRank": 96333,
    "majors": [
      {
        "name": "机械设计制造及自动化",
        "zjScore": 547,
        "zjRank": 118732,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 513,
        "gzPhysicsRank": 52054
      },
      {
        "name": "动物医学",
        "zjScore": 540,
        "zjRank": 127965,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 497,
        "gzPhysicsRank": 63535
      },
      {
        "name": "学前教育(师范)",
        "zjScore": 564,
        "zjRank": 98298,
        "gzHistoryScore": 485,
        "gzHistoryRank": 20749,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "电子信息工程技术",
        "zjScore": 544,
        "zjRank": 122603,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 502,
        "gzPhysicsRank": 59698
      },
      {
        "name": "护理",
        "zjScore": 570,
        "zjRank": 90293,
        "gzHistoryScore": 489,
        "gzHistoryRank": 19596,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "制药工程技术",
        "zjScore": 538,
        "zjRank": 131161,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 467,
        "gzPhysicsRank": 88601
      },
      {
        "name": "人工智能工程技术",
        "zjScore": 545,
        "zjRank": 121203,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 502,
        "gzPhysicsRank": 59702
      },
      {
        "name": "智能制造工程技术",
        "zjScore": 544,
        "zjRank": 122716,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 486,
        "gzPhysicsRank": 72109
      },
      {
        "name": "药物分析",
        "zjScore": 535,
        "zjRank": 134896,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 460,
        "gzPhysicsRank": 95253
      },
      {
        "name": "设施园艺",
        "zjScore": 563,
        "zjRank": 99522,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 459,
        "gzPhysicsRank": 96333
      },
      {
        "name": "医学检验技术",
        "zjScore": 568,
        "zjRank": 92533,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 482,
        "gzPhysicsRank": 75130
      },
      {
        "name": "智能建造工程",
        "zjScore": 537,
        "zjRank": 131789,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 473,
        "gzPhysicsRank": 83150
      },
      {
        "name": "工业设计",
        "zjScore": 537,
        "zjRank": 131844,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 482,
        "gzPhysicsRank": 75729
      },
      {
        "name": "电气工程及自动化",
        "zjScore": 544,
        "zjRank": 122755,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 506,
        "gzPhysicsRank": 57254
      },
      {
        "name": "新能源汽车工程技术",
        "zjScore": 541,
        "zjRank": 126644,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 485,
        "gzPhysicsRank": 72955
      },
      {
        "name": "生物制药技术",
        "zjScore": 532,
        "zjRank": 138688,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 461,
        "gzPhysicsRank": 94513
      },
      {
        "name": "中药学",
        "zjScore": 565,
        "zjRank": 97000,
        "gzHistoryScore": 494,
        "gzHistoryRank": 18040,
        "gzPhysicsScore": 463,
        "gzPhysicsRank": 92450
      },
      {
        "name": "商务数据分析与管理",
        "zjScore": 564,
        "zjRank": 98366,
        "gzHistoryScore": 487,
        "gzHistoryRank": 20136,
        "gzPhysicsScore": 464,
        "gzPhysicsRank": 91005
      },
      {
        "name": "护理",
        "zjScore": 536,
        "zjRank": 133515,
        "gzHistoryScore": 489,
        "gzHistoryRank": 19596,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "生物制药技术",
        "zjScore": 520,
        "zjRank": 153999,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 461,
        "gzPhysicsRank": 94513
      }
    ]
  },
  {
    "name": "中国计量大学现代科技学院",
    "region": "浙江",
    "city": "义乌",
    "type": "民办",
    "tags": "民办",
    "zj": 515,
    "zjRank": 159153,
    "gzHistory": 444,
    "gzHistoryRank": 35951,
    "gzPhysics": 413,
    "gzPhysicsRank": 141212,
    "majors": [
      {
        "name": "自动化",
        "zjScore": 525,
        "zjRank": 146903,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 422,
        "gzPhysicsRank": 132172
      },
      {
        "name": "电气工程及其自动化",
        "zjScore": 528,
        "zjRank": 142786,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 435,
        "gzPhysicsRank": 119641
      },
      {
        "name": "质量管理工程",
        "zjScore": 526,
        "zjRank": 146202,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 413,
        "gzPhysicsRank": 141212
      },
      {
        "name": "机械设计制造及其自动化",
        "zjScore": 526,
        "zjRank": 145398,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 428,
        "gzPhysicsRank": 126728
      },
      {
        "name": "机械电子工程",
        "zjScore": 526,
        "zjRank": 145999,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 435,
        "gzPhysicsRank": 119822
      },
      {
        "name": "人工智能",
        "zjScore": 524,
        "zjRank": 148330,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 435,
        "gzPhysicsRank": 119723
      },
      {
        "name": "安全工程",
        "zjScore": 520,
        "zjRank": 153080,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 434,
        "gzPhysicsRank": 120137
      },
      {
        "name": "测控技术与仪器",
        "zjScore": 528,
        "zjRank": 143185,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 433,
        "gzPhysicsRank": 121923
      },
      {
        "name": "生物工程",
        "zjScore": 515,
        "zjRank": 159153,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 424,
        "gzPhysicsRank": 130584
      },
      {
        "name": "电子信息工程",
        "zjScore": 522,
        "zjRank": 150596,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 435,
        "gzPhysicsRank": 119169
      },
      {
        "name": "通信工程",
        "zjScore": 520,
        "zjRank": 153269,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 431,
        "gzPhysicsRank": 123398
      },
      {
        "name": "计算机科学与技术",
        "zjScore": 519,
        "zjRank": 154171,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 425,
        "gzPhysicsRank": 129190
      },
      {
        "name": "工商管理",
        "zjScore": 546,
        "zjRank": 120265,
        "gzHistoryScore": 444,
        "gzHistoryRank": 35951,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "国际经济与贸易",
        "zjScore": 547,
        "zjRank": 119816,
        "gzHistoryScore": 444,
        "gzHistoryRank": 35752,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "标准化工程",
        "zjScore": 524,
        "zjRank": 147894,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 418,
        "gzPhysicsRank": 136424
      },
      {
        "name": "工业设计",
        "zjScore": 518,
        "zjRank": 155385,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 433,
        "gzPhysicsRank": 121474
      },
      {
        "name": "广告学",
        "zjScore": 554,
        "zjRank": 110190,
        "gzHistoryScore": 459,
        "gzHistoryRank": 30089,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "汉语言文学",
        "zjScore": 565,
        "zjRank": 96984,
        "gzHistoryScore": 473,
        "gzHistoryRank": 24705,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "英语",
        "zjScore": 554,
        "zjRank": 110975,
        "gzHistoryScore": 465,
        "gzHistoryRank": 27808,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      }
    ]
  },
  {
    "name": "浙江师范大学行知学院",
    "region": "浙江",
    "city": "兰溪",
    "type": "民办",
    "tags": "民办",
    "zj": 514,
    "zjRank": 161061,
    "gzHistory": 446,
    "gzHistoryRank": 35154,
    "gzPhysics": 414,
    "gzPhysicsRank": 140447,
    "majors": [
      {
        "name": "金融学",
        "zjScore": 547,
        "zjRank": 119424,
        "gzHistoryScore": 451,
        "gzHistoryRank": 33259,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "国际经济与贸易(英语复合班)",
        "zjScore": 546,
        "zjRank": 120685,
        "gzHistoryScore": 446,
        "gzHistoryRank": 35154,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "工商管理",
        "zjScore": 550,
        "zjRank": 115456,
        "gzHistoryScore": 462,
        "gzHistoryRank": 28730,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "电子商务",
        "zjScore": 552,
        "zjRank": 113074,
        "gzHistoryScore": 456,
        "gzHistoryRank": 31188,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "会计学",
        "zjScore": 554,
        "zjRank": 110369,
        "gzHistoryScore": 469,
        "gzHistoryRank": 26346,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "财务管理",
        "zjScore": 552,
        "zjRank": 113195,
        "gzHistoryScore": 451,
        "gzHistoryRank": 33063,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "法学",
        "zjScore": 557,
        "zjRank": 106344,
        "gzHistoryScore": 470,
        "gzHistoryRank": 25861,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "汉语言文学",
        "zjScore": 557,
        "zjRank": 107015,
        "gzHistoryScore": 472,
        "gzHistoryRank": 25151,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "英语",
        "zjScore": 544,
        "zjRank": 122520,
        "gzHistoryScore": 453,
        "gzHistoryRank": 32517,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "应用化学",
        "zjScore": 514,
        "zjRank": 161061,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 423,
        "gzPhysicsRank": 131467
      },
      {
        "name": "生物技术",
        "zjScore": 517,
        "zjRank": 156569,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 430,
        "gzPhysicsRank": 124440
      },
      {
        "name": "环境工程",
        "zjScore": 516,
        "zjRank": 158919,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 418,
        "gzPhysicsRank": 136455
      },
      {
        "name": "食品质量与安全",
        "zjScore": 515,
        "zjRank": 159511,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 426,
        "gzPhysicsRank": 128604
      },
      {
        "name": "中药学",
        "zjScore": 518,
        "zjRank": 156382,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 439,
        "gzPhysicsRank": 115952
      },
      {
        "name": "机械设计制造及其自动化",
        "zjScore": 527,
        "zjRank": 144725,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 441,
        "gzPhysicsRank": 113534
      },
      {
        "name": "电子信息工程",
        "zjScore": 524,
        "zjRank": 148240,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 435,
        "gzPhysicsRank": 119370
      },
      {
        "name": "计算机科学与技术",
        "zjScore": 532,
        "zjRank": 138305,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 447,
        "gzPhysicsRank": 108235
      },
      {
        "name": "网络空间安全",
        "zjScore": 521,
        "zjRank": 151877,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 430,
        "gzPhysicsRank": 124818
      },
      {
        "name": "材料科学与工程",
        "zjScore": 517,
        "zjRank": 156559,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 421,
        "gzPhysicsRank": 133622
      },
      {
        "name": "人工智能",
        "zjScore": 522,
        "zjRank": 151076,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 436,
        "gzPhysicsRank": 118781
      },
      {
        "name": "微电子科学与工程",
        "zjScore": 523,
        "zjRank": 149154,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 429,
        "gzPhysicsRank": 126048
      },
      {
        "name": "机器人工程",
        "zjScore": 525,
        "zjRank": 146894,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 434,
        "gzPhysicsRank": 120427
      },
      {
        "name": "物联网工程",
        "zjScore": 523,
        "zjRank": 149915,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 433,
        "gzPhysicsRank": 121954
      },
      {
        "name": "资源环境科学",
        "zjScore": 514,
        "zjRank": 160366,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 414,
        "gzPhysicsRank": 140447
      }
    ]
  },
  {
    "name": "宁波财经学院",
    "region": "浙江",
    "city": "宁波",
    "type": "民办",
    "tags": "民办",
    "zj": 500,
    "zjRank": 177553,
    "gzHistory": 439,
    "gzHistoryRank": 37847,
    "gzPhysics": 395,
    "gzPhysicsRank": 157208,
    "majors": [
      {
        "name": "财务管理",
        "zjScore": 550,
        "zjRank": 116026,
        "gzHistoryScore": 460,
        "gzHistoryRank": 29610,
        "gzPhysicsScore": 409,
        "gzPhysicsRank": 144728
      },
      {
        "name": "财务管理(家族财富管理)",
        "zjScore": 548,
        "zjRank": 118495,
        "gzHistoryScore": 460,
        "gzHistoryRank": 29610,
        "gzPhysicsScore": 409,
        "gzPhysicsRank": 144728
      },
      {
        "name": "会计学",
        "zjScore": 554,
        "zjRank": 110596,
        "gzHistoryScore": 452,
        "gzHistoryRank": 32588,
        "gzPhysicsScore": 415,
        "gzPhysicsRank": 139519
      },
      {
        "name": "审计学",
        "zjScore": 548,
        "zjRank": 118314,
        "gzHistoryScore": 476,
        "gzHistoryRank": 23788,
        "gzPhysicsScore": 431,
        "gzPhysicsRank": 123813
      },
      {
        "name": "数字经济",
        "zjScore": 508,
        "zjRank": 167734,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 400,
        "gzPhysicsRank": 152843
      },
      {
        "name": "国际经济与贸易",
        "zjScore": 541,
        "zjRank": 126947,
        "gzHistoryScore": 451,
        "gzHistoryRank": 32933,
        "gzPhysicsScore": 397,
        "gzPhysicsRank": 155181
      },
      {
        "name": "国际经济与贸易(大宗商品交易)",
        "zjScore": 540,
        "zjRank": 127746,
        "gzHistoryScore": 451,
        "gzHistoryRank": 32933,
        "gzPhysicsScore": 397,
        "gzPhysicsRank": 155181
      },
      {
        "name": "金融工程",
        "zjScore": 500,
        "zjRank": 177553,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 398,
        "gzPhysicsRank": 154189
      },
      {
        "name": "工商管理(数字化管理)",
        "zjScore": 541,
        "zjRank": 126907,
        "gzHistoryScore": 441,
        "gzHistoryRank": 36960,
        "gzPhysicsScore": 395,
        "gzPhysicsRank": 157208
      },
      {
        "name": "信息管理与信息系统",
        "zjScore": 510,
        "zjRank": 165460,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 408,
        "gzPhysicsRank": 145188
      },
      {
        "name": "市场营销(数字营销)",
        "zjScore": 538,
        "zjRank": 131279,
        "gzHistoryScore": 439,
        "gzHistoryRank": 37847,
        "gzPhysicsScore": 396,
        "gzPhysicsRank": 156371
      },
      {
        "name": "物流管理",
        "zjScore": 536,
        "zjRank": 133229,
        "gzHistoryScore": 440,
        "gzHistoryRank": 37172,
        "gzPhysicsScore": 398,
        "gzPhysicsRank": 154155
      },
      {
        "name": "供应链管理",
        "zjScore": 539,
        "zjRank": 129626,
        "gzHistoryScore": 440,
        "gzHistoryRank": 37367,
        "gzPhysicsScore": 404,
        "gzPhysicsRank": 149334
      },
      {
        "name": "人工智能",
        "zjScore": 512,
        "zjRank": 163331,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 409,
        "gzPhysicsRank": 144584
      },
      {
        "name": "计算机科学与技术",
        "zjScore": 513,
        "zjRank": 161474,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 408,
        "gzPhysicsRank": 145709
      },
      {
        "name": "软件工程",
        "zjScore": 512,
        "zjRank": 162961,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 402,
        "gzPhysicsRank": 151096
      },
      {
        "name": "数字媒体技术",
        "zjScore": 511,
        "zjRank": 164552,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 398,
        "gzPhysicsRank": 154432
      },
      {
        "name": "数据科学与大数据技术",
        "zjScore": 511,
        "zjRank": 164285,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 407,
        "gzPhysicsRank": 146002
      },
      {
        "name": "机械设计制造及其自动化",
        "zjScore": 515,
        "zjRank": 159212,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 406,
        "gzPhysicsRank": 147680
      },
      {
        "name": "机械电子工程",
        "zjScore": 514,
        "zjRank": 160226,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 402,
        "gzPhysicsRank": 150773
      },
      {
        "name": "工业设计",
        "zjScore": 509,
        "zjRank": 166717,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 399,
        "gzPhysicsRank": 153023
      },
      {
        "name": "汉语国际教育",
        "zjScore": 539,
        "zjRank": 129699,
        "gzHistoryScore": 442,
        "gzHistoryRank": 36581,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "商务英语",
        "zjScore": 538,
        "zjRank": 130823,
        "gzHistoryScore": 440,
        "gzHistoryRank": 37403,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      }
    ]
  },
  {
    "name": "宁波大学科学技术学院",
    "region": "浙江",
    "city": "慈溪",
    "type": "民办",
    "tags": "民办",
    "zj": 517,
    "zjRank": 156908,
    "gzHistory": 441,
    "gzHistoryRank": 36956,
    "gzPhysics": 398,
    "gzPhysicsRank": 154653,
    "majors": [
      {
        "name": "工商管理",
        "zjScore": 551,
        "zjRank": 114614,
        "gzHistoryScore": 442,
        "gzHistoryRank": 36481,
        "gzPhysicsScore": 420,
        "gzPhysicsRank": 133901
      },
      {
        "name": "会计学",
        "zjScore": 558,
        "zjRank": 105131,
        "gzHistoryScore": 465,
        "gzHistoryRank": 27690,
        "gzPhysicsScore": 438,
        "gzPhysicsRank": 116621
      },
      {
        "name": "物流管理",
        "zjScore": 548,
        "zjRank": 117930,
        "gzHistoryScore": 441,
        "gzHistoryRank": 36956,
        "gzPhysicsScore": 424,
        "gzPhysicsRank": 130007
      },
      {
        "name": "旅游管理",
        "zjScore": 547,
        "zjRank": 118853,
        "gzHistoryScore": 443,
        "gzHistoryRank": 36148,
        "gzPhysicsScore": 398,
        "gzPhysicsRank": 154653
      },
      {
        "name": "国际经济与贸易",
        "zjScore": 549,
        "zjRank": 117284,
        "gzHistoryScore": 444,
        "gzHistoryRank": 35727,
        "gzPhysicsScore": 409,
        "gzPhysicsRank": 144491
      },
      {
        "name": "电子商务",
        "zjScore": 553,
        "zjRank": 111421,
        "gzHistoryScore": 469,
        "gzHistoryRank": 26382,
        "gzPhysicsScore": 432,
        "gzPhysicsRank": 122476
      },
      {
        "name": "法学",
        "zjScore": 562,
        "zjRank": 100504,
        "gzHistoryScore": 511,
        "gzHistoryRank": 13577,
        "gzPhysicsScore": 462,
        "gzPhysicsRank": 93163
      },
      {
        "name": "汉语言文学",
        "zjScore": 562,
        "zjRank": 100399,
        "gzHistoryScore": 468,
        "gzHistoryRank": 26567,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "英语",
        "zjScore": 549,
        "zjRank": 116309,
        "gzHistoryScore": 470,
        "gzHistoryRank": 26071,
        "gzPhysicsScore": 420,
        "gzPhysicsRank": 134728
      },
      {
        "name": "英语",
        "zjScore": 547,
        "zjRank": 119630,
        "gzHistoryScore": 470,
        "gzHistoryRank": 26071,
        "gzPhysicsScore": 420,
        "gzPhysicsRank": 134728
      },
      {
        "name": "日语",
        "zjScore": 547,
        "zjRank": 119657,
        "gzHistoryScore": 460,
        "gzHistoryRank": 29705,
        "gzPhysicsScore": 425,
        "gzPhysicsRank": 129831
      },
      {
        "name": "计算机科学与技术",
        "zjScore": 521,
        "zjRank": 151807,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 432,
        "gzPhysicsRank": 122427
      },
      {
        "name": "软件工程",
        "zjScore": 520,
        "zjRank": 153049,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 410,
        "gzPhysicsRank": 143903
      },
      {
        "name": "电子信息工程",
        "zjScore": 529,
        "zjRank": 142448,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 445,
        "gzPhysicsRank": 110003
      },
      {
        "name": "人工智能",
        "zjScore": 521,
        "zjRank": 152123,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 409,
        "gzPhysicsRank": 144885
      },
      {
        "name": "应用化学",
        "zjScore": 522,
        "zjRank": 150688,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 427,
        "gzPhysicsRank": 127535
      },
      {
        "name": "生物技术",
        "zjScore": 519,
        "zjRank": 154258,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 431,
        "gzPhysicsRank": 123479
      },
      {
        "name": "环境工程",
        "zjScore": 518,
        "zjRank": 155320,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 424,
        "gzPhysicsRank": 130030
      },
      {
        "name": "机器人工程",
        "zjScore": 525,
        "zjRank": 147016,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 416,
        "gzPhysicsRank": 138513
      },
      {
        "name": "机械设计制造及其自动化",
        "zjScore": 527,
        "zjRank": 144665,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 421,
        "gzPhysicsRank": 133127
      },
      {
        "name": "智能制造工程",
        "zjScore": 525,
        "zjRank": 146579,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 427,
        "gzPhysicsRank": 127126
      },
      {
        "name": "机械电子工程",
        "zjScore": 527,
        "zjRank": 144061,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 432,
        "gzPhysicsRank": 122992
      },
      {
        "name": "电气工程及其自动化",
        "zjScore": 529,
        "zjRank": 142585,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 440,
        "gzPhysicsRank": 114254
      },
      {
        "name": "土木工程",
        "zjScore": 517,
        "zjRank": 156908,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 401,
        "gzPhysicsRank": 151719
      },
      {
        "name": "建筑学",
        "zjScore": 542,
        "zjRank": 125247,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 407,
        "gzPhysicsRank": 146612
      },
      {
        "name": "工程管理",
        "zjScore": 519,
        "zjRank": 155268,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 424,
        "gzPhysicsRank": 130601
      },
      {
        "name": "数字经济",
        "zjScore": 521,
        "zjRank": 151751,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 417,
        "gzPhysicsRank": 137093
      }
    ]
  },
  {
    "name": "杭州电子科技大学信息工程学院",
    "region": "浙江",
    "city": "杭州",
    "type": "民办",
    "tags": "民办",
    "zj": 528,
    "zjRank": 143607,
    "gzHistory": 454,
    "gzHistoryRank": 31930,
    "gzPhysics": 430,
    "gzPhysicsRank": 124958,
    "majors": [
      {
        "name": "计算机类",
        "zjScore": 535,
        "zjRank": 134155,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 430,
        "gzPhysicsRank": 124958
      },
      {
        "name": "通信工程",
        "zjScore": 538,
        "zjRank": 131196,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 438,
        "gzPhysicsRank": 116815
      },
      {
        "name": "电子信息类",
        "zjScore": 531,
        "zjRank": 139297,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 435,
        "gzPhysicsRank": 119940
      },
      {
        "name": "自动化(机器人方向)",
        "zjScore": 533,
        "zjRank": 136728,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 443,
        "gzPhysicsRank": 111468
      },
      {
        "name": "电气工程及其自动化(新能源电力方向)",
        "zjScore": 541,
        "zjRank": 126344,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 446,
        "gzPhysicsRank": 108510
      },
      {
        "name": "机械设计制造及其自动化(数字化设计与制造方向)",
        "zjScore": 535,
        "zjRank": 134434,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 432,
        "gzPhysicsRank": 122226
      },
      {
        "name": "大数据管理与应用",
        "zjScore": 532,
        "zjRank": 138370,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 447,
        "gzPhysicsRank": 108125
      },
      {
        "name": "管理科学与工程类",
        "zjScore": 528,
        "zjRank": 143607,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 434,
        "gzPhysicsRank": 120881
      },
      {
        "name": "工商管理类",
        "zjScore": 555,
        "zjRank": 109216,
        "gzHistoryScore": 456,
        "gzHistoryRank": 31318,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "会计学",
        "zjScore": 562,
        "zjRank": 100464,
        "gzHistoryScore": 459,
        "gzHistoryRank": 30164,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "财务管理",
        "zjScore": 560,
        "zjRank": 102742,
        "gzHistoryScore": 454,
        "gzHistoryRank": 31930,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "国际经济与贸易",
        "zjScore": 555,
        "zjRank": 108914,
        "gzHistoryScore": 465,
        "gzHistoryRank": 27652,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "英语",
        "zjScore": 557,
        "zjRank": 107214,
        "gzHistoryScore": 458,
        "gzHistoryRank": 30503,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      }
    ]
  },
  {
    "name": "浙江工商大学杭州商学院",
    "region": "浙江",
    "city": "杭州",
    "type": "民办",
    "tags": "民办",
    "zj": 534,
    "zjRank": 135196,
    "gzHistory": 442,
    "gzHistoryRank": 36416,
    "gzPhysics": 408,
    "gzPhysicsRank": 145069,
    "majors": [
      {
        "name": "工商管理",
        "zjScore": 553,
        "zjRank": 111734,
        "gzHistoryScore": 446,
        "gzHistoryRank": 35197,
        "gzPhysicsScore": 416,
        "gzPhysicsRank": 137811
      },
      {
        "name": "市场营销",
        "zjScore": 553,
        "zjRank": 111735,
        "gzHistoryScore": 480,
        "gzHistoryRank": 22514,
        "gzPhysicsScore": 430,
        "gzPhysicsRank": 124611
      },
      {
        "name": "人力资源管理",
        "zjScore": 554,
        "zjRank": 110351,
        "gzHistoryScore": 467,
        "gzHistoryRank": 27063,
        "gzPhysicsScore": 424,
        "gzPhysicsRank": 130319
      },
      {
        "name": "旅游管理",
        "zjScore": 553,
        "zjRank": 111776,
        "gzHistoryScore": 451,
        "gzHistoryRank": 33125,
        "gzPhysicsScore": 415,
        "gzPhysicsRank": 139220
      },
      {
        "name": "行政管理",
        "zjScore": 554,
        "zjRank": 109802,
        "gzHistoryScore": 479,
        "gzHistoryRank": 22938,
        "gzPhysicsScore": 438,
        "gzPhysicsRank": 116603
      },
      {
        "name": "会计学",
        "zjScore": 559,
        "zjRank": 103633,
        "gzHistoryScore": 483,
        "gzHistoryRank": 21530,
        "gzPhysicsScore": 443,
        "gzPhysicsRank": 111917
      },
      {
        "name": "经济学",
        "zjScore": 556,
        "zjRank": 107425,
        "gzHistoryScore": 476,
        "gzHistoryRank": 23808,
        "gzPhysicsScore": 440,
        "gzPhysicsRank": 114829
      },
      {
        "name": "经济统计学",
        "zjScore": 536,
        "zjRank": 132846,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 426,
        "gzPhysicsRank": 128498
      },
      {
        "name": "应用统计学",
        "zjScore": 538,
        "zjRank": 130211,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 427,
        "gzPhysicsRank": 127156
      },
      {
        "name": "金融学",
        "zjScore": 553,
        "zjRank": 111313,
        "gzHistoryScore": 456,
        "gzHistoryRank": 31008,
        "gzPhysicsScore": 427,
        "gzPhysicsRank": 127130
      },
      {
        "name": "互联网金融",
        "zjScore": 552,
        "zjRank": 113172,
        "gzHistoryScore": 442,
        "gzHistoryRank": 36416,
        "gzPhysicsScore": 413,
        "gzPhysicsRank": 141094
      },
      {
        "name": "国际经济与贸易",
        "zjScore": 557,
        "zjRank": 106508,
        "gzHistoryScore": 449,
        "gzHistoryRank": 34045,
        "gzPhysicsScore": 426,
        "gzPhysicsRank": 128822
      },
      {
        "name": "跨境电子商务",
        "zjScore": 556,
        "zjRank": 108263,
        "gzHistoryScore": 444,
        "gzHistoryRank": 35667,
        "gzPhysicsScore": 410,
        "gzPhysicsRank": 143879
      },
      {
        "name": "数字经济",
        "zjScore": 534,
        "zjRank": 135196,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 414,
        "gzPhysicsRank": 140124
      },
      {
        "name": "英语",
        "zjScore": 558,
        "zjRank": 105530,
        "gzHistoryScore": 464,
        "gzHistoryRank": 28195,
        "gzPhysicsScore": 441,
        "gzPhysicsRank": 113557
      },
      {
        "name": "商务英语",
        "zjScore": 559,
        "zjRank": 104342,
        "gzHistoryScore": 467,
        "gzHistoryRank": 27085,
        "gzPhysicsScore": 435,
        "gzPhysicsRank": 119963
      },
      {
        "name": "计算机科学与技术",
        "zjScore": 541,
        "zjRank": 126590,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 436,
        "gzPhysicsRank": 118585
      },
      {
        "name": "电子商务",
        "zjScore": 553,
        "zjRank": 112158,
        "gzHistoryScore": 445,
        "gzHistoryRank": 35229,
        "gzPhysicsScore": 408,
        "gzPhysicsRank": 145069
      },
      {
        "name": "供应链管理",
        "zjScore": 553,
        "zjRank": 112112,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 412,
        "gzPhysicsRank": 141590
      },
      {
        "name": "物联网工程",
        "zjScore": 540,
        "zjRank": 127811,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 415,
        "gzPhysicsRank": 139324
      },
      {
        "name": "人工智能",
        "zjScore": 537,
        "zjRank": 131391,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 430,
        "gzPhysicsRank": 124686
      }
    ]
  },
  {
    "name": "浙江树人学院",
    "region": "浙江",
    "city": "杭州",
    "type": "民办",
    "tags": "民办",
    "zj": 499,
    "zjRank": 178464,
    "gzHistory": 439,
    "gzHistoryRank": 37694,
    "gzPhysics": 393,
    "gzPhysicsRank": 158763,
    "majors": [
      {
        "name": "工商管理",
        "zjScore": 550,
        "zjRank": 115768,
        "gzHistoryScore": 439,
        "gzHistoryRank": 37694,
        "gzPhysicsScore": 398,
        "gzPhysicsRank": 154191
      },
      {
        "name": "市场营销",
        "zjScore": 544,
        "zjRank": 123605,
        "gzHistoryScore": 447,
        "gzHistoryRank": 34630,
        "gzPhysicsScore": 399,
        "gzPhysicsRank": 153770
      },
      {
        "name": "财务管理",
        "zjScore": 556,
        "zjRank": 108453,
        "gzHistoryScore": 455,
        "gzHistoryRank": 31449,
        "gzPhysicsScore": 407,
        "gzPhysicsRank": 146480
      },
      {
        "name": "投资学",
        "zjScore": 543,
        "zjRank": 124654,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 399,
        "gzPhysicsRank": 153657
      },
      {
        "name": "国际商务",
        "zjScore": 544,
        "zjRank": 123519,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 402,
        "gzPhysicsRank": 150699
      },
      {
        "name": "国际经济与贸易",
        "zjScore": 549,
        "zjRank": 116117,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 408,
        "gzPhysicsRank": 145928
      },
      {
        "name": "国际经济与贸易(茶文化贸易方向)",
        "zjScore": 544,
        "zjRank": 122383,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 408,
        "gzPhysicsRank": 145928
      },
      {
        "name": "物流管理",
        "zjScore": 544,
        "zjRank": 123382,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 394,
        "gzPhysicsRank": 158051
      },
      {
        "name": "土木工程",
        "zjScore": 499,
        "zjRank": 178464,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 400,
        "gzPhysicsRank": 152172
      },
      {
        "name": "智能建造",
        "zjScore": 502,
        "zjRank": 174900,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 396,
        "gzPhysicsRank": 155691
      },
      {
        "name": "城乡规划",
        "zjScore": 543,
        "zjRank": 124818,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 393,
        "gzPhysicsRank": 158763
      },
      {
        "name": "建筑学",
        "zjScore": 538,
        "zjRank": 130998,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 396,
        "gzPhysicsRank": 155945
      },
      {
        "name": "网络与新媒体",
        "zjScore": 551,
        "zjRank": 113717,
        "gzHistoryScore": 445,
        "gzHistoryRank": 35552,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "汉语言文学",
        "zjScore": 559,
        "zjRank": 104662,
        "gzHistoryScore": 456,
        "gzHistoryRank": 31356,
        "gzPhysicsScore": 417,
        "gzPhysicsRank": 137278
      },
      {
        "name": "汉语国际教育",
        "zjScore": 552,
        "zjRank": 113177,
        "gzHistoryScore": 440,
        "gzHistoryRank": 37436,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "物联网工程",
        "zjScore": 514,
        "zjRank": 161007,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 409,
        "gzPhysicsRank": 144883
      },
      {
        "name": "计算机科学与技术",
        "zjScore": 521,
        "zjRank": 152274,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 431,
        "gzPhysicsRank": 123693
      },
      {
        "name": "人工智能",
        "zjScore": 513,
        "zjRank": 162430,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 411,
        "gzPhysicsRank": 143109
      },
      {
        "name": "护理学",
        "zjScore": 541,
        "zjRank": 126538,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 399,
        "gzPhysicsRank": 153262
      },
      {
        "name": "数据科学与大数据技术",
        "zjScore": 513,
        "zjRank": 161667,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 416,
        "gzPhysicsRank": 137952
      }
    ]
  },
  {
    "name": "浙江财经大学东方学院",
    "region": "浙江",
    "city": "海宁",
    "type": "民办",
    "tags": "民办",
    "zj": 512,
    "zjRank": 163155,
    "gzHistory": 452,
    "gzHistoryRank": 32690,
    "gzPhysics": 406,
    "gzPhysicsRank": 147135,
    "majors": [
      {
        "name": "金融学",
        "zjScore": 548,
        "zjRank": 118198,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 418,
        "gzPhysicsRank": 136486
      },
      {
        "name": "经济学",
        "zjScore": 557,
        "zjRank": 106648,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 435,
        "gzPhysicsRank": 119973
      },
      {
        "name": "跨境电子商务",
        "zjScore": 548,
        "zjRank": 118492,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 409,
        "gzPhysicsRank": 144834
      },
      {
        "name": "财政学",
        "zjScore": 551,
        "zjRank": 114071,
        "gzHistoryScore": 465,
        "gzHistoryRank": 27854,
        "gzPhysicsScore": 419,
        "gzPhysicsRank": 135612
      },
      {
        "name": "税收学",
        "zjScore": 551,
        "zjRank": 114664,
        "gzHistoryScore": 460,
        "gzHistoryRank": 29415,
        "gzPhysicsScore": 420,
        "gzPhysicsRank": 134125
      },
      {
        "name": "工商管理",
        "zjScore": 547,
        "zjRank": 119195,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 418,
        "gzPhysicsRank": 136321
      },
      {
        "name": "工程管理",
        "zjScore": 512,
        "zjRank": 163155,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 419,
        "gzPhysicsRank": 135139
      },
      {
        "name": "供应链管理",
        "zjScore": 553,
        "zjRank": 112182,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 423,
        "gzPhysicsRank": 131126
      },
      {
        "name": "会计学(含ACA方向、税务会计方向)",
        "zjScore": 564,
        "zjRank": 98196,
        "gzHistoryScore": 473,
        "gzHistoryRank": 24987,
        "gzPhysicsScore": 450,
        "gzPhysicsRank": 104476
      },
      {
        "name": "审计学(CIA方向、CISA方向)",
        "zjScore": 557,
        "zjRank": 106987,
        "gzHistoryScore": 474,
        "gzHistoryRank": 24441,
        "gzPhysicsScore": 435,
        "gzPhysicsRank": 119199
      },
      {
        "name": "财务管理(含CMA方向、资本运营方向)",
        "zjScore": 556,
        "zjRank": 108013,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 425,
        "gzPhysicsRank": 129337
      },
      {
        "name": "信息管理与信息系统(数据挖掘与信息系统审计方向)",
        "zjScore": 518,
        "zjRank": 156129,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 428,
        "gzPhysicsRank": 127076
      },
      {
        "name": "计算机科学与技术",
        "zjScore": 516,
        "zjRank": 158389,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 420,
        "gzPhysicsRank": 134458
      },
      {
        "name": "数据科学与大数据技术",
        "zjScore": 520,
        "zjRank": 153325,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 430,
        "gzPhysicsRank": 124727
      },
      {
        "name": "人工智能",
        "zjScore": 518,
        "zjRank": 155987,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 408,
        "gzPhysicsRank": 145898
      },
      {
        "name": "应用统计学",
        "zjScore": 518,
        "zjRank": 155390,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 427,
        "gzPhysicsRank": 127619
      },
      {
        "name": "法学",
        "zjScore": 562,
        "zjRank": 100273,
        "gzHistoryScore": 484,
        "gzHistoryRank": 21245,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "汉语言文学(数智创意写作方向)",
        "zjScore": 564,
        "zjRank": 98085,
        "gzHistoryScore": 475,
        "gzHistoryRank": 24060,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "广告学(智能传播与运营方向)",
        "zjScore": 552,
        "zjRank": 112868,
        "gzHistoryScore": 452,
        "gzHistoryRank": 32690,
        "gzPhysicsScore": 426,
        "gzPhysicsRank": 128779
      },
      {
        "name": "工业设计(含数智科技产品方向、数智时尚产品方向)",
        "zjScore": 513,
        "zjRank": 161528,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 406,
        "gzPhysicsRank": 147135
      },
      {
        "name": "英语",
        "zjScore": 546,
        "zjRank": 120756,
        "gzHistoryScore": 454,
        "gzHistoryRank": 32114,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "日语",
        "zjScore": 545,
        "zjRank": 121530,
        "gzHistoryScore": 457,
        "gzHistoryRank": 30902,
        "gzPhysicsScore": 421,
        "gzPhysicsRank": 133134
      }
    ]
  },
  {
    "name": "温州医科大学仁济学院",
    "region": "浙江",
    "city": "温州",
    "type": "民办",
    "tags": "民办",
    "zj": 516,
    "zjRank": 157913,
    "gzHistory": null,
    "gzHistoryRank": null,
    "gzPhysics": 416,
    "gzPhysicsRank": 138482,
    "majors": [
      {
        "name": "英语",
        "zjScore": 554,
        "zjRank": 110556,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 427,
        "gzPhysicsRank": 127575
      },
      {
        "name": "日语",
        "zjScore": 546,
        "zjRank": 120351,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 425,
        "gzPhysicsRank": 129759
      },
      {
        "name": "生物医学工程",
        "zjScore": 518,
        "zjRank": 155702,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 436,
        "gzPhysicsRank": 118802
      },
      {
        "name": "临床医学",
        "zjScore": 525,
        "zjRank": 146858,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 485,
        "gzPhysicsRank": 72894
      },
      {
        "name": "麻醉学",
        "zjScore": 538,
        "zjRank": 130169,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 476,
        "gzPhysicsRank": 80278
      },
      {
        "name": "口腔医学",
        "zjScore": 555,
        "zjRank": 108941,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 515,
        "gzPhysicsRank": 50582
      },
      {
        "name": "中医学",
        "zjScore": 531,
        "zjRank": 139277,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 469,
        "gzPhysicsRank": 87176
      },
      {
        "name": "药学",
        "zjScore": 529,
        "zjRank": 141944,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 443,
        "gzPhysicsRank": 111345
      },
      {
        "name": "中药学",
        "zjScore": 525,
        "zjRank": 147452,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 440,
        "gzPhysicsRank": 114989
      },
      {
        "name": "法医学",
        "zjScore": 529,
        "zjRank": 141556,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 466,
        "gzPhysicsRank": 89542
      },
      {
        "name": "医学检验技术",
        "zjScore": 525,
        "zjRank": 147040,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 425,
        "gzPhysicsRank": 129371
      },
      {
        "name": "医学影像技术",
        "zjScore": 535,
        "zjRank": 134290,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 442,
        "gzPhysicsRank": 112364
      },
      {
        "name": "眼视光学",
        "zjScore": 533,
        "zjRank": 137246,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 457,
        "gzPhysicsRank": 97670
      },
      {
        "name": "康复治疗学",
        "zjScore": 524,
        "zjRank": 148015,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 431,
        "gzPhysicsRank": 123909
      },
      {
        "name": "护理学",
        "zjScore": 516,
        "zjRank": 157913,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 416,
        "gzPhysicsRank": 138482
      },
      {
        "name": "信息管理与信息系统",
        "zjScore": 533,
        "zjRank": 136484,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 431,
        "gzPhysicsRank": 124016
      },
      {
        "name": "公共事业管理",
        "zjScore": 549,
        "zjRank": 116306,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 417,
        "gzPhysicsRank": 137269
      }
    ]
  },
  {
    "name": "温州商学院",
    "region": "浙江",
    "city": "温州",
    "type": "民办",
    "tags": "民办",
    "zj": 499,
    "zjRank": 178469,
    "gzHistory": 443,
    "gzHistoryRank": 36284,
    "gzPhysics": 395,
    "gzPhysicsRank": 157141,
    "majors": [
      {
        "name": "数字经济",
        "zjScore": 499,
        "zjRank": 178469,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 395,
        "gzPhysicsRank": 157141
      },
      {
        "name": "会计学",
        "zjScore": 545,
        "zjRank": 122072,
        "gzHistoryScore": 443,
        "gzHistoryRank": 36284,
        "gzPhysicsScore": 398,
        "gzPhysicsRank": 154174
      },
      {
        "name": "计算机类",
        "zjScore": 503,
        "zjRank": 173738,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 402,
        "gzPhysicsRank": 150442
      },
      {
        "name": "软件工程",
        "zjScore": 505,
        "zjRank": 171193,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 403,
        "gzPhysicsRank": 149782
      },
      {
        "name": "人工智能",
        "zjScore": 502,
        "zjRank": 174792,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 395,
        "gzPhysicsRank": 157010
      }
    ]
  },
  {
    "name": "浙江工业大学之江学院",
    "region": "浙江",
    "city": "绍兴",
    "type": "民办",
    "tags": "民办",
    "zj": 525,
    "zjRank": 146905,
    "gzHistory": 446,
    "gzHistoryRank": 34916,
    "gzPhysics": 403,
    "gzPhysicsRank": 149938,
    "majors": [
      {
        "name": "金融工程(量化金融方向)",
        "zjScore": 525,
        "zjRank": 146905,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 411,
        "gzPhysicsRank": 143142
      },
      {
        "name": "财务管理",
        "zjScore": 561,
        "zjRank": 101380,
        "gzHistoryScore": 450,
        "gzHistoryRank": 33431,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "国际经济与贸易",
        "zjScore": 556,
        "zjRank": 108439,
        "gzHistoryScore": 446,
        "gzHistoryRank": 34916,
        "gzPhysicsScore": 413,
        "gzPhysicsRank": 141034
      },
      {
        "name": "市场营销",
        "zjScore": 559,
        "zjRank": 104236,
        "gzHistoryScore": 447,
        "gzHistoryRank": 34551,
        "gzPhysicsScore": 423,
        "gzPhysicsRank": 131596
      },
      {
        "name": "电子商务",
        "zjScore": 561,
        "zjRank": 101507,
        "gzHistoryScore": 453,
        "gzHistoryRank": 32194,
        "gzPhysicsScore": 430,
        "gzPhysicsRank": 124824
      },
      {
        "name": "工商管理",
        "zjScore": 552,
        "zjRank": 113335,
        "gzHistoryScore": 446,
        "gzHistoryRank": 35107,
        "gzPhysicsScore": 414,
        "gzPhysicsRank": 140289
      },
      {
        "name": "计算机科学与技术(智能工程架构方向)",
        "zjScore": 531,
        "zjRank": 139601,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 422,
        "gzPhysicsRank": 132330
      },
      {
        "name": "广播电视学",
        "zjScore": 557,
        "zjRank": 106665,
        "gzHistoryScore": 465,
        "gzHistoryRank": 27638,
        "gzPhysicsScore": 417,
        "gzPhysicsRank": 137259
      },
      {
        "name": "广告学",
        "zjScore": 560,
        "zjRank": 103146,
        "gzHistoryScore": 453,
        "gzHistoryRank": 32436,
        "gzPhysicsScore": 421,
        "gzPhysicsRank": 133560
      },
      {
        "name": "汉语言文学",
        "zjScore": 566,
        "zjRank": 95372,
        "gzHistoryScore": 473,
        "gzHistoryRank": 24988,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "法学",
        "zjScore": 569,
        "zjRank": 91813,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 462,
        "gzPhysicsRank": 93180
      },
      {
        "name": "智能制造工程",
        "zjScore": 530,
        "zjRank": 140284,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 431,
        "gzPhysicsRank": 123641
      },
      {
        "name": "英语",
        "zjScore": 553,
        "zjRank": 112035,
        "gzHistoryScore": 450,
        "gzHistoryRank": 33687,
        "gzPhysicsScore": 420,
        "gzPhysicsRank": 134173
      },
      {
        "name": "日语",
        "zjScore": 550,
        "zjRank": 115625,
        "gzHistoryScore": 466,
        "gzHistoryRank": 27264,
        "gzPhysicsScore": 434,
        "gzPhysicsRank": 120736
      },
      {
        "name": "建筑学(数智城乡更新与设计方向)",
        "zjScore": 547,
        "zjRank": 119191,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 403,
        "gzPhysicsRank": 149938
      },
      {
        "name": "城乡规划",
        "zjScore": 554,
        "zjRank": 110922,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 416,
        "gzPhysicsRank": 138030
      },
      {
        "name": "风景园林(数智城乡空间与遗产活化方向)",
        "zjScore": 551,
        "zjRank": 114799,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 412,
        "gzPhysicsRank": 141753
      },
      {
        "name": "工业设计",
        "zjScore": 526,
        "zjRank": 145502,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 421,
        "gzPhysicsRank": 133004
      },
      {
        "name": "高分子材料与工程(先进功能性材料方向)",
        "zjScore": 528,
        "zjRank": 142982,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 425,
        "gzPhysicsRank": 129850
      },
      {
        "name": "旅游管理(含数智运营方向、国际文旅方向)",
        "zjScore": 552,
        "zjRank": 113274,
        "gzHistoryScore": 451,
        "gzHistoryRank": 33059,
        "gzPhysicsScore": 418,
        "gzPhysicsRank": 136333
      },
      {
        "name": "酒店管理",
        "zjScore": 552,
        "zjRank": 113339,
        "gzHistoryScore": 451,
        "gzHistoryRank": 33261,
        "gzPhysicsScore": 412,
        "gzPhysicsRank": 141749
      }
    ]
  },
  {
    "name": "浙江理工大学科技与艺术学院",
    "region": "浙江",
    "city": "绍兴",
    "type": "民办",
    "tags": "民办",
    "zj": 514,
    "zjRank": 160284,
    "gzHistory": null,
    "gzHistoryRank": null,
    "gzPhysics": 410,
    "gzPhysicsRank": 143305,
    "majors": [
      {
        "name": "信息管理与信息系统",
        "zjScore": 528,
        "zjRank": 143108,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 430,
        "gzPhysicsRank": 124525
      },
      {
        "name": "人力资源管理",
        "zjScore": 551,
        "zjRank": 114623,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 420,
        "gzPhysicsRank": 134152
      },
      {
        "name": "市场营销",
        "zjScore": 549,
        "zjRank": 116507,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 416,
        "gzPhysicsRank": 138118
      },
      {
        "name": "经济学",
        "zjScore": 554,
        "zjRank": 110368,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 423,
        "gzPhysicsRank": 131380
      },
      {
        "name": "日语",
        "zjScore": 545,
        "zjRank": 121977,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 416,
        "gzPhysicsRank": 138476
      },
      {
        "name": "法学",
        "zjScore": 563,
        "zjRank": 98765,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 441,
        "gzPhysicsRank": 113768
      },
      {
        "name": "公共事业管理",
        "zjScore": 551,
        "zjRank": 114567,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 417,
        "gzPhysicsRank": 137291
      },
      {
        "name": "酒店管理",
        "zjScore": 548,
        "zjRank": 118528,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 414,
        "gzPhysicsRank": 140221
      },
      {
        "name": "行政管理",
        "zjScore": 552,
        "zjRank": 113556,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 422,
        "gzPhysicsRank": 132441
      },
      {
        "name": "通信工程",
        "zjScore": 520,
        "zjRank": 152890,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 423,
        "gzPhysicsRank": 131526
      },
      {
        "name": "自动化",
        "zjScore": 526,
        "zjRank": 145869,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 430,
        "gzPhysicsRank": 124550
      },
      {
        "name": "建筑学",
        "zjScore": 544,
        "zjRank": 123578,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 410,
        "gzPhysicsRank": 143305
      },
      {
        "name": "工程管理",
        "zjScore": 514,
        "zjRank": 160284,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 419,
        "gzPhysicsRank": 135087
      },
      {
        "name": "纺织工程",
        "zjScore": 515,
        "zjRank": 159418,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 417,
        "gzPhysicsRank": 137539
      },
      {
        "name": "服装设计与工程",
        "zjScore": 545,
        "zjRank": 121383,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 417,
        "gzPhysicsRank": 136734
      },
      {
        "name": "应用化学",
        "zjScore": 516,
        "zjRank": 158011,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 430,
        "gzPhysicsRank": 125125
      },
      {
        "name": "材料科学与工程",
        "zjScore": 524,
        "zjRank": 148592,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 417,
        "gzPhysicsRank": 136742
      }
    ]
  },
  {
    "name": "浙江农林大学暨阳学院",
    "region": "浙江",
    "city": "诸暨",
    "type": "民办",
    "tags": "民办",
    "zj": 514,
    "zjRank": 160151,
    "gzHistory": 443,
    "gzHistoryRank": 36138,
    "gzPhysics": 405,
    "gzPhysicsRank": 148224,
    "majors": [
      {
        "name": "机械设计制造及其自动化",
        "zjScore": 530,
        "zjRank": 140198,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 411,
        "gzPhysicsRank": 142778
      },
      {
        "name": "计算机科学与技术",
        "zjScore": 528,
        "zjRank": 143133,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 419,
        "gzPhysicsRank": 134918
      },
      {
        "name": "数据科学与大数据技术",
        "zjScore": 525,
        "zjRank": 146970,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 416,
        "gzPhysicsRank": 137745
      },
      {
        "name": "电子信息工程",
        "zjScore": 527,
        "zjRank": 144211,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 424,
        "gzPhysicsRank": 130621
      },
      {
        "name": "智能科学与技术",
        "zjScore": 522,
        "zjRank": 150911,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 407,
        "gzPhysicsRank": 146032
      },
      {
        "name": "机械电子工程",
        "zjScore": 528,
        "zjRank": 143134,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 409,
        "gzPhysicsRank": 144113
      },
      {
        "name": "园林",
        "zjScore": 541,
        "zjRank": 127085,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 405,
        "gzPhysicsRank": 148224
      },
      {
        "name": "智能建造",
        "zjScore": 517,
        "zjRank": 157385,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 412,
        "gzPhysicsRank": 141410
      },
      {
        "name": "人文地理与城乡规划",
        "zjScore": 549,
        "zjRank": 117108,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 407,
        "gzPhysicsRank": 146390
      },
      {
        "name": "环境工程",
        "zjScore": 514,
        "zjRank": 160151,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 411,
        "gzPhysicsRank": 142957
      },
      {
        "name": "中药学",
        "zjScore": 516,
        "zjRank": 158692,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 418,
        "gzPhysicsRank": 135736
      },
      {
        "name": "食品科学与工程",
        "zjScore": 516,
        "zjRank": 157869,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 421,
        "gzPhysicsRank": 133195
      },
      {
        "name": "会计学",
        "zjScore": 554,
        "zjRank": 110460,
        "gzHistoryScore": 455,
        "gzHistoryRank": 31365,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "财务管理",
        "zjScore": 551,
        "zjRank": 113905,
        "gzHistoryScore": 446,
        "gzHistoryRank": 35050,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "大数据管理与应用",
        "zjScore": 522,
        "zjRank": 150464,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 421,
        "gzPhysicsRank": 132927
      },
      {
        "name": "市场营销",
        "zjScore": 549,
        "zjRank": 117270,
        "gzHistoryScore": 447,
        "gzHistoryRank": 34790,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "电子商务",
        "zjScore": 545,
        "zjRank": 121729,
        "gzHistoryScore": 443,
        "gzHistoryRank": 36138,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "数字经济",
        "zjScore": 517,
        "zjRank": 157016,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 410,
        "gzPhysicsRank": 143735
      },
      {
        "name": "应急管理",
        "zjScore": 515,
        "zjRank": 159328,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 423,
        "gzPhysicsRank": 131588
      },
      {
        "name": "英语",
        "zjScore": 545,
        "zjRank": 122258,
        "gzHistoryScore": 443,
        "gzHistoryRank": 36258,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "网络与新媒体",
        "zjScore": 553,
        "zjRank": 111891,
        "gzHistoryScore": 465,
        "gzHistoryRank": 27728,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "法学",
        "zjScore": 560,
        "zjRank": 102656,
        "gzHistoryScore": 474,
        "gzHistoryRank": 24383,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      }
    ]
  },
  {
    "name": "东南大学",
    "region": "江苏",
    "city": "南京",
    "type": "双一流",
    "tags": "985/211",
    "zj": 660,
    "zjRank": 7665,
    "gzHistory": 620,
    "gzHistoryRank": 718,
    "gzPhysics": 625,
    "gzPhysicsRank": 5188,
    "majors": [
      {
        "name": "工科试验班(智能制造与智能系统)",
        "zjScore": 668,
        "zjRank": 4862,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 625,
        "gzPhysicsRank": 5188
      },
      {
        "name": "工科试验班(智慧能源与电气工程)",
        "zjScore": 670,
        "zjRank": 4477,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 625,
        "gzPhysicsRank": 5188
      },
      {
        "name": "电子信息类",
        "zjScore": 670,
        "zjRank": 4378,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 658,
        "gzPhysicsRank": 1019
      },
      {
        "name": "未来机器人(未来技术班)",
        "zjScore": 675,
        "zjRank": 2965,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 662,
        "gzPhysicsRank": 770
      },
      {
        "name": "集成电路设计与集成系统",
        "zjScore": 674,
        "zjRank": 3215,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 658,
        "gzPhysicsRank": 991
      },
      {
        "name": "计算机类",
        "zjScore": 670,
        "zjRank": 4466,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 656,
        "gzPhysicsRank": 1123
      },
      {
        "name": "工科试验班(吴健雄班)",
        "zjScore": 677,
        "zjRank": 2693,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 625,
        "gzPhysicsRank": 5188
      },
      {
        "name": "文科试验班类(数智经济与智能管理)",
        "zjScore": 660,
        "zjRank": 7665,
        "gzHistoryScore": 620,
        "gzHistoryRank": 718,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "文科试验班类(郭秉文班)",
        "zjScore": 661,
        "zjRank": 7534,
        "gzHistoryScore": 620,
        "gzHistoryRank": 718,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      }
    ]
  },
  {
    "name": "中国药科大学",
    "region": "江苏",
    "city": "南京",
    "type": "双一流",
    "tags": "211",
    "zj": 621,
    "zjRank": 32752,
    "gzHistory": 580,
    "gzHistoryRank": 2899,
    "gzPhysics": 587,
    "gzPhysicsRank": 15297,
    "majors": [
      {
        "name": "药学(杰出药学家实验班)",
        "zjScore": 660,
        "zjRank": 7974,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 634,
        "gzPhysicsRank": 3561
      },
      {
        "name": "药学(拔尖创新班)",
        "zjScore": 656,
        "zjRank": 9639,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 634,
        "gzPhysicsRank": 3561
      },
      {
        "name": "药学类",
        "zjScore": 639,
        "zjRank": 18869,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 606,
        "gzPhysicsRank": 9694
      },
      {
        "name": "中药学类",
        "zjScore": 638,
        "zjRank": 19645,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 587,
        "gzPhysicsRank": 15297
      },
      {
        "name": "化妆品科学与技术",
        "zjScore": 639,
        "zjRank": 18749,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 605,
        "gzPhysicsRank": 9817
      },
      {
        "name": "生物制药(拔尖创新班)",
        "zjScore": 655,
        "zjRank": 10124,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 620,
        "gzPhysicsRank": 6233
      },
      {
        "name": "生物制药",
        "zjScore": 649,
        "zjRank": 12692,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 620,
        "gzPhysicsRank": 6233
      },
      {
        "name": "药学(中外合作办学)",
        "zjScore": 636,
        "zjRank": 20828,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 634,
        "gzPhysicsRank": 3561
      },
      {
        "name": "生物医药数据科学",
        "zjScore": 642,
        "zjRank": 17015,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 598,
        "gzPhysicsRank": 11844
      },
      {
        "name": "化工与制药类",
        "zjScore": 638,
        "zjRank": 19341,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 592,
        "gzPhysicsRank": 13910
      },
      {
        "name": "临床药学",
        "zjScore": 644,
        "zjRank": 15815,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 605,
        "gzPhysicsRank": 9928
      },
      {
        "name": "临床药学(中外合作办学)",
        "zjScore": 621,
        "zjRank": 32752,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 605,
        "gzPhysicsRank": 9928
      },
      {
        "name": "经济管理试验班(医药方向)",
        "zjScore": 642,
        "zjRank": 16951,
        "gzHistoryScore": 580,
        "gzHistoryRank": 2899,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      }
    ]
  },
  {
    "name": "南京中医药大学",
    "region": "江苏",
    "city": "南京",
    "type": "双一流",
    "tags": "双一流",
    "zj": 579,
    "zjRank": 79506,
    "gzHistory": null,
    "gzHistoryRank": null,
    "gzPhysics": 525,
    "gzPhysicsRank": 44671,
    "majors": [
      {
        "name": "中医学",
        "zjScore": 643,
        "zjRank": 16140,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 598,
        "gzPhysicsRank": 11810
      },
      {
        "name": "针灸推拿学",
        "zjScore": 639,
        "zjRank": 19069,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 587,
        "gzPhysicsRank": 15447
      },
      {
        "name": "中西医临床医学",
        "zjScore": 621,
        "zjRank": 32756,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 581,
        "gzPhysicsRank": 17521
      },
      {
        "name": "中药学",
        "zjScore": 602,
        "zjRank": 51737,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 549,
        "gzPhysicsRank": 31443
      },
      {
        "name": "临床药学",
        "zjScore": 600,
        "zjRank": 54137,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 540,
        "gzPhysicsRank": 35754
      },
      {
        "name": "护理学",
        "zjScore": 579,
        "zjRank": 79506,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 525,
        "gzPhysicsRank": 44671
      }
    ]
  },
  {
    "name": "南京信息工程大学",
    "region": "江苏",
    "city": "南京",
    "type": "双一流",
    "tags": "双一流",
    "zj": 600,
    "zjRank": 54337,
    "gzHistory": 563,
    "gzHistoryRank": 4505,
    "gzPhysics": 572,
    "gzPhysicsRank": 20895,
    "majors": [
      {
        "name": "大气科学类",
        "zjScore": 637,
        "zjRank": 20551,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 590,
        "gzPhysicsRank": 14552
      },
      {
        "name": "应用气象学",
        "zjScore": 635,
        "zjRank": 21619,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 601,
        "gzPhysicsRank": 11156
      },
      {
        "name": "气象技术与工程",
        "zjScore": 636,
        "zjRank": 20824,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 591,
        "gzPhysicsRank": 14113
      },
      {
        "name": "遥感科学与技术",
        "zjScore": 634,
        "zjRank": 22427,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 590,
        "gzPhysicsRank": 14581
      },
      {
        "name": "地理空间信息工程",
        "zjScore": 630,
        "zjRank": 25450,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 581,
        "gzPhysicsRank": 17425
      },
      {
        "name": "地理信息科学",
        "zjScore": 627,
        "zjRank": 27448,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 576,
        "gzPhysicsRank": 19435
      },
      {
        "name": "测控技术与仪器",
        "zjScore": 632,
        "zjRank": 23665,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 595,
        "gzPhysicsRank": 12921
      },
      {
        "name": "电气工程及其自动化",
        "zjScore": 639,
        "zjRank": 18835,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 611,
        "gzPhysicsRank": 8385
      },
      {
        "name": "机器人工程",
        "zjScore": 636,
        "zjRank": 21116,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 602,
        "gzPhysicsRank": 10855
      },
      {
        "name": "自动化",
        "zjScore": 638,
        "zjRank": 19608,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 608,
        "gzPhysicsRank": 8980
      },
      {
        "name": "信息工程",
        "zjScore": 636,
        "zjRank": 21215,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 606,
        "gzPhysicsRank": 9595
      },
      {
        "name": "虚拟现实技术",
        "zjScore": 634,
        "zjRank": 22616,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 602,
        "gzPhysicsRank": 10652
      },
      {
        "name": "医学信息工程",
        "zjScore": 627,
        "zjRank": 27308,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 590,
        "gzPhysicsRank": 14514
      },
      {
        "name": "数据科学与大数据技术",
        "zjScore": 637,
        "zjRank": 19910,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 603,
        "gzPhysicsRank": 10513
      },
      {
        "name": "电子科学与技术",
        "zjScore": 637,
        "zjRank": 19928,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 608,
        "gzPhysicsRank": 9086
      },
      {
        "name": "电子信息工程",
        "zjScore": 639,
        "zjRank": 18964,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 610,
        "gzPhysicsRank": 8582
      },
      {
        "name": "物联网工程",
        "zjScore": 638,
        "zjRank": 19521,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 605,
        "gzPhysicsRank": 9913
      },
      {
        "name": "软件工程",
        "zjScore": 638,
        "zjRank": 19816,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 608,
        "gzPhysicsRank": 9019
      },
      {
        "name": "网络空间安全",
        "zjScore": 636,
        "zjRank": 20859,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 604,
        "gzPhysicsRank": 10246
      },
      {
        "name": "信息与计算科学",
        "zjScore": 634,
        "zjRank": 22075,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 600,
        "gzPhysicsRank": 11286
      },
      {
        "name": "应用物理学",
        "zjScore": 632,
        "zjRank": 23644,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 579,
        "gzPhysicsRank": 18211
      },
      {
        "name": "光电信息科学与工程(双学士学位复合型人才培养项目)",
        "zjScore": 645,
        "zjRank": 15198,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 604,
        "gzPhysicsRank": 10016
      },
      {
        "name": "法学",
        "zjScore": 637,
        "zjRank": 20533,
        "gzHistoryScore": 584,
        "gzHistoryRank": 2572,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "信息管理与信息系统",
        "zjScore": 630,
        "zjRank": 25261,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 592,
        "gzPhysicsRank": 13754
      },
      {
        "name": "金融工程",
        "zjScore": 620,
        "zjRank": 33655,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 579,
        "gzPhysicsRank": 18233
      },
      {
        "name": "金融工程(双学士学位复合型人才培养项目)",
        "zjScore": 633,
        "zjRank": 23196,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 579,
        "gzPhysicsRank": 18233
      },
      {
        "name": "经济统计学",
        "zjScore": 622,
        "zjRank": 31462,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 578,
        "gzPhysicsRank": 18682
      },
      {
        "name": "大数据管理与应用",
        "zjScore": 629,
        "zjRank": 26105,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 597,
        "gzPhysicsRank": 12314
      },
      {
        "name": "数字经济",
        "zjScore": 623,
        "zjRank": 31020,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 589,
        "gzPhysicsRank": 14808
      },
      {
        "name": "财务管理",
        "zjScore": 633,
        "zjRank": 23250,
        "gzHistoryScore": 571,
        "gzHistoryRank": 3641,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "会计学",
        "zjScore": 634,
        "zjRank": 22434,
        "gzHistoryScore": 574,
        "gzHistoryRank": 3402,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "供应链管理",
        "zjScore": 626,
        "zjRank": 28649,
        "gzHistoryScore": 566,
        "gzHistoryRank": 4174,
        "gzPhysicsScore": 573,
        "gzPhysicsRank": 20396
      },
      {
        "name": "供应链管理(双学士学位复合型人才培养项目)",
        "zjScore": 631,
        "zjRank": 24837,
        "gzHistoryScore": 566,
        "gzHistoryRank": 4174,
        "gzPhysicsScore": 573,
        "gzPhysicsRank": 20396
      },
      {
        "name": "英语",
        "zjScore": 625,
        "zjRank": 29603,
        "gzHistoryScore": 563,
        "gzHistoryRank": 4505,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "化学(师范)",
        "zjScore": 608,
        "zjRank": 45254,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 572,
        "gzPhysicsRank": 20895
      },
      {
        "name": "大气科学(中外合作办学)",
        "zjScore": 623,
        "zjRank": 30819,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 626,
        "gzPhysicsRank": 5030
      },
      {
        "name": "地理信息科学(中外合作办学)",
        "zjScore": 614,
        "zjRank": 38847,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 576,
        "gzPhysicsRank": 19435
      },
      {
        "name": "应用化学(中外合作办学)",
        "zjScore": 600,
        "zjRank": 54337,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 577,
        "gzPhysicsRank": 19078
      },
      {
        "name": "物联网工程(中外合作办学)",
        "zjScore": 618,
        "zjRank": 35097,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 605,
        "gzPhysicsRank": 9913
      }
    ]
  },
  {
    "name": "南京农业大学",
    "region": "江苏",
    "city": "南京",
    "type": "双一流",
    "tags": "211",
    "zj": 626,
    "zjRank": 28385,
    "gzHistory": 554,
    "gzHistoryRank": 5549,
    "gzPhysics": 557,
    "gzPhysicsRank": 27553,
    "majors": [
      {
        "name": "农学",
        "zjScore": 636,
        "zjRank": 21059,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 603,
        "gzPhysicsRank": 10566
      },
      {
        "name": "生物育种科学(金善宝实验班)",
        "zjScore": 641,
        "zjRank": 17272,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 586,
        "gzPhysicsRank": 15998
      },
      {
        "name": "生物育种科学",
        "zjScore": 634,
        "zjRank": 22153,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 586,
        "gzPhysicsRank": 15998
      },
      {
        "name": "植物保护",
        "zjScore": 632,
        "zjRank": 23509,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 586,
        "gzPhysicsRank": 15844
      },
      {
        "name": "环境科学与工程类",
        "zjScore": 630,
        "zjRank": 24920,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 572,
        "gzPhysicsRank": 21082
      },
      {
        "name": "风景园林",
        "zjScore": 641,
        "zjRank": 17682,
        "gzHistoryScore": 554,
        "gzHistoryRank": 5549,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "园林",
        "zjScore": 626,
        "zjRank": 28385,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 568,
        "gzPhysicsRank": 22628
      },
      {
        "name": "国际经济与贸易",
        "zjScore": 641,
        "zjRank": 17498,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 592,
        "gzPhysicsRank": 13903
      },
      {
        "name": "工商管理类",
        "zjScore": 644,
        "zjRank": 15827,
        "gzHistoryScore": 568,
        "gzHistoryRank": 3979,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "动物医学类",
        "zjScore": 629,
        "zjRank": 26185,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 591,
        "gzPhysicsRank": 14220
      },
      {
        "name": "食品科学与工程类",
        "zjScore": 633,
        "zjRank": 23102,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 588,
        "gzPhysicsRank": 15123
      },
      {
        "name": "公共管理类",
        "zjScore": 640,
        "zjRank": 18475,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 577,
        "gzPhysicsRank": 19015
      },
      {
        "name": "人文地理与城乡规划",
        "zjScore": 641,
        "zjRank": 17797,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 557,
        "gzPhysicsRank": 27553
      },
      {
        "name": "英语",
        "zjScore": 640,
        "zjRank": 18321,
        "gzHistoryScore": 577,
        "gzHistoryRank": 3189,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "社会学类",
        "zjScore": 643,
        "zjRank": 16524,
        "gzHistoryScore": 571,
        "gzHistoryRank": 3694,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "会计学",
        "zjScore": 645,
        "zjRank": 15061,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 600,
        "gzPhysicsRank": 11345
      },
      {
        "name": "金融科技",
        "zjScore": 636,
        "zjRank": 20709,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 594,
        "gzPhysicsRank": 13243
      },
      {
        "name": "机械类",
        "zjScore": 642,
        "zjRank": 16828,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 602,
        "gzPhysicsRank": 10617
      },
      {
        "name": "电子信息类",
        "zjScore": 643,
        "zjRank": 16087,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 608,
        "gzPhysicsRank": 9135
      },
      {
        "name": "智慧农业",
        "zjScore": 639,
        "zjRank": 18730,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 597,
        "gzPhysicsRank": 12167
      },
      {
        "name": "工程管理",
        "zjScore": 630,
        "zjRank": 25292,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 577,
        "gzPhysicsRank": 19105
      }
    ]
  },
  {
    "name": "南京医科大学",
    "region": "江苏",
    "city": "南京",
    "type": "双一流",
    "tags": "双一流",
    "zj": 604,
    "zjRank": 49467,
    "gzHistory": null,
    "gzHistoryRank": null,
    "gzPhysics": 558,
    "gzPhysicsRank": 27109,
    "majors": [
      {
        "name": "临床医学(5+3一体化)",
        "zjScore": 662,
        "zjRank": 6899,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 618,
        "gzPhysicsRank": 6715
      },
      {
        "name": "临床医学(5+3一体化，儿科学)",
        "zjScore": 652,
        "zjRank": 11162,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 618,
        "gzPhysicsRank": 6715
      },
      {
        "name": "临床医学",
        "zjScore": 655,
        "zjRank": 10129,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 618,
        "gzPhysicsRank": 6715
      },
      {
        "name": "预防医学",
        "zjScore": 637,
        "zjRank": 20157,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 580,
        "gzPhysicsRank": 17903
      },
      {
        "name": "药学",
        "zjScore": 631,
        "zjRank": 24322,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 594,
        "gzPhysicsRank": 13250
      },
      {
        "name": "护理学",
        "zjScore": 604,
        "zjRank": 49467,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 558,
        "gzPhysicsRank": 27109
      }
    ]
  },
  {
    "name": "南京大学",
    "region": "江苏",
    "city": "南京",
    "type": "双一流",
    "tags": "985/211",
    "zj": 674,
    "zjRank": 3313,
    "gzHistory": 642,
    "gzHistoryRank": 174,
    "gzPhysics": 647,
    "gzPhysicsRank": 1884,
    "majors": [
      {
        "name": "汉语言文学",
        "zjScore": 674,
        "zjRank": 3313,
        "gzHistoryScore": 647,
        "gzHistoryRank": 112,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "社会科学试验班",
        "zjScore": 674,
        "zjRank": 3311,
        "gzHistoryScore": 642,
        "gzHistoryRank": 174,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "理科试验班类(数理科学类)",
        "zjScore": 677,
        "zjRank": 2550,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 647,
        "gzPhysicsRank": 1884
      },
      {
        "name": "软件工程(智能化软件)",
        "zjScore": 681,
        "zjRank": 1666,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 672,
        "gzPhysicsRank": 345
      },
      {
        "name": "计算机科学与技术",
        "zjScore": 686,
        "zjRank": 1000,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 672,
        "gzPhysicsRank": 342
      },
      {
        "name": "人工智能",
        "zjScore": 688,
        "zjRank": 757,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 677,
        "gzPhysicsRank": 227
      },
      {
        "name": "理科试验班(匡亚明学院大理科班)",
        "zjScore": 684,
        "zjRank": 1232,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 676,
        "gzPhysicsRank": 247
      },
      {
        "name": "理科试验班类(化学与生命科学类)",
        "zjScore": 677,
        "zjRank": 2617,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 647,
        "gzPhysicsRank": 1884
      },
      {
        "name": "计算机科学与技术(至诚班)",
        "zjScore": 688,
        "zjRank": 721,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 672,
        "gzPhysicsRank": 342
      },
      {
        "name": "人工智能(至诚班)",
        "zjScore": 693,
        "zjRank": 344,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 677,
        "gzPhysicsRank": 227
      },
      {
        "name": "软件工程(至诚班)",
        "zjScore": 687,
        "zjRank": 845,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 672,
        "gzPhysicsRank": 345
      },
      {
        "name": "理科试验班(匡亚明学院励行班)",
        "zjScore": 694,
        "zjRank": 310,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 676,
        "gzPhysicsRank": 247
      },
      {
        "name": "计算机科学与技术(计算机金融实验班)",
        "zjScore": 682,
        "zjRank": 1588,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 672,
        "gzPhysicsRank": 342
      },
      {
        "name": "软件工程(软工商业创新班)",
        "zjScore": 680,
        "zjRank": 1959,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 672,
        "gzPhysicsRank": 345
      },
      {
        "name": "技术科学试验班",
        "zjScore": 680,
        "zjRank": 1882,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 671,
        "gzPhysicsRank": 391
      },
      {
        "name": "智能科学与技术(至诚班)",
        "zjScore": 688,
        "zjRank": 725,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 679,
        "gzPhysicsRank": 179
      }
    ]
  },
  {
    "name": "南京师范大学",
    "region": "江苏",
    "city": "南京",
    "type": "双一流",
    "tags": "211",
    "zj": 631,
    "zjRank": 24373,
    "gzHistory": 590,
    "gzHistoryRank": 2172,
    "gzPhysics": 553,
    "gzPhysicsRank": 29475,
    "majors": [
      {
        "name": "应急管理",
        "zjScore": 631,
        "zjRank": 24373,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 553,
        "gzPhysicsRank": 29475
      },
      {
        "name": "英语(师范)",
        "zjScore": 650,
        "zjRank": 12543,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 607,
        "gzPhysicsRank": 9371
      },
      {
        "name": "新闻传播学类",
        "zjScore": 647,
        "zjRank": 13873,
        "gzHistoryScore": 590,
        "gzHistoryRank": 2172,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "历史学(师范)",
        "zjScore": 652,
        "zjRank": 11277,
        "gzHistoryScore": 597,
        "gzHistoryRank": 1735,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "统计学",
        "zjScore": 646,
        "zjRank": 14490,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 603,
        "gzPhysicsRank": 10399
      },
      {
        "name": "物理学(师范)",
        "zjScore": 652,
        "zjRank": 11318,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 614,
        "gzPhysicsRank": 7631
      },
      {
        "name": "地理科学类",
        "zjScore": 652,
        "zjRank": 11196,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 602,
        "gzPhysicsRank": 10818
      },
      {
        "name": "生物科学类",
        "zjScore": 641,
        "zjRank": 17648,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 595,
        "gzPhysicsRank": 12906
      },
      {
        "name": "能源动力类",
        "zjScore": 641,
        "zjRank": 17254,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 605,
        "gzPhysicsRank": 9841
      },
      {
        "name": "环境科学与工程类",
        "zjScore": 631,
        "zjRank": 24509,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 574,
        "gzPhysicsRank": 20262
      }
    ]
  },
  {
    "name": "南京林业大学",
    "region": "江苏",
    "city": "南京",
    "type": "双一流",
    "tags": "双一流",
    "zj": 606,
    "zjRank": 47367,
    "gzHistory": 563,
    "gzHistoryRank": 4529,
    "gzPhysics": 535,
    "gzPhysicsRank": 38799,
    "majors": [
      {
        "name": "大数据管理与应用",
        "zjScore": 619,
        "zjRank": 34189,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 589,
        "gzPhysicsRank": 14763
      },
      {
        "name": "林学类",
        "zjScore": 621,
        "zjRank": 32481,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 568,
        "gzPhysicsRank": 22493
      },
      {
        "name": "生物技术",
        "zjScore": 618,
        "zjRank": 35625,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 549,
        "gzPhysicsRank": 31155
      },
      {
        "name": "机械设计制造及其自动化",
        "zjScore": 632,
        "zjRank": 23563,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 592,
        "gzPhysicsRank": 13935
      },
      {
        "name": "木材科学与工程",
        "zjScore": 611,
        "zjRank": 42184,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 535,
        "gzPhysicsRank": 38799
      },
      {
        "name": "智能建造",
        "zjScore": 618,
        "zjRank": 35067,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 551,
        "gzPhysicsRank": 30309
      },
      {
        "name": "家具设计与工程",
        "zjScore": 606,
        "zjRank": 47367,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 551,
        "gzPhysicsRank": 30480
      },
      {
        "name": "轻化工程",
        "zjScore": 611,
        "zjRank": 42471,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 546,
        "gzPhysicsRank": 32790
      },
      {
        "name": "智能车辆工程",
        "zjScore": 623,
        "zjRank": 31234,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 587,
        "gzPhysicsRank": 15431
      },
      {
        "name": "环境工程",
        "zjScore": 611,
        "zjRank": 42527,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 542,
        "gzPhysicsRank": 35056
      },
      {
        "name": "生态学",
        "zjScore": 608,
        "zjRank": 45331,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 543,
        "gzPhysicsRank": 34083
      },
      {
        "name": "生物科学",
        "zjScore": 618,
        "zjRank": 35234,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 545,
        "gzPhysicsRank": 33205
      },
      {
        "name": "汉语言文学",
        "zjScore": 633,
        "zjRank": 23307,
        "gzHistoryScore": 576,
        "gzHistoryRank": 3210,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "汉语国际教育",
        "zjScore": 625,
        "zjRank": 29331,
        "gzHistoryScore": 563,
        "gzHistoryRank": 4529,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "园林",
        "zjScore": 618,
        "zjRank": 35105,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 551,
        "gzPhysicsRank": 30357
      }
    ]
  },
  {
    "name": "南京理工大学",
    "region": "江苏",
    "city": "南京",
    "type": "双一流",
    "tags": "211",
    "zj": 653,
    "zjRank": 10788,
    "gzHistory": null,
    "gzHistoryRank": null,
    "gzPhysics": 619,
    "gzPhysicsRank": 6483,
    "majors": [
      {
        "name": "电子信息类(鼎新创新人才班)",
        "zjScore": 664,
        "zjRank": 6162,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 630,
        "gzPhysicsRank": 4242
      },
      {
        "name": "兵器类(大成创新人才班)",
        "zjScore": 658,
        "zjRank": 8497,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 619,
        "gzPhysicsRank": 6483
      },
      {
        "name": "计算机类(大成创新人才班)",
        "zjScore": 659,
        "zjRank": 8380,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 633,
        "gzPhysicsRank": 3810
      },
      {
        "name": "电子信息类(大成创新人才班)",
        "zjScore": 660,
        "zjRank": 7845,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 630,
        "gzPhysicsRank": 4242
      },
      {
        "name": "自动化类(大成创新人才班)",
        "zjScore": 657,
        "zjRank": 8878,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 631,
        "gzPhysicsRank": 4034
      },
      {
        "name": "航空航天类(大成创新人才班)",
        "zjScore": 656,
        "zjRank": 9338,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 631,
        "gzPhysicsRank": 4134
      },
      {
        "name": "兵器类(智能无人系统方向)",
        "zjScore": 655,
        "zjRank": 9951,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 619,
        "gzPhysicsRank": 6483
      },
      {
        "name": "航空航天类",
        "zjScore": 653,
        "zjRank": 10788,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 631,
        "gzPhysicsRank": 4134
      },
      {
        "name": "计算机类",
        "zjScore": 655,
        "zjRank": 9788,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 633,
        "gzPhysicsRank": 3810
      },
      {
        "name": "自动化类",
        "zjScore": 654,
        "zjRank": 10386,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 631,
        "gzPhysicsRank": 4034
      },
      {
        "name": "电子信息类(信息通信与光电感知方向)",
        "zjScore": 654,
        "zjRank": 10606,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 630,
        "gzPhysicsRank": 4242
      },
      {
        "name": "电子信息类(微纳电子器件与集成电路方向)",
        "zjScore": 655,
        "zjRank": 9810,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 630,
        "gzPhysicsRank": 4242
      },
      {
        "name": "电子信息类(光电测量与信息感知方向)",
        "zjScore": 655,
        "zjRank": 9847,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 630,
        "gzPhysicsRank": 4242
      }
    ]
  },
  {
    "name": "南京航空航天大学",
    "region": "江苏",
    "city": "南京",
    "type": "双一流",
    "tags": "211",
    "zj": 644,
    "zjRank": 15436,
    "gzHistory": null,
    "gzHistoryRank": null,
    "gzPhysics": 609,
    "gzPhysicsRank": 8815,
    "majors": [
      {
        "name": "航空航天类(长空创新班)",
        "zjScore": 664,
        "zjRank": 6250,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 632,
        "gzPhysicsRank": 3849
      },
      {
        "name": "计算机科学与技术(拔尖创新班)",
        "zjScore": 664,
        "zjRank": 6386,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 643,
        "gzPhysicsRank": 2448
      },
      {
        "name": "能源与动力工程(拔尖创新班)",
        "zjScore": 661,
        "zjRank": 7313,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 630,
        "gzPhysicsRank": 4306
      },
      {
        "name": "人工智能(拔尖创新班)",
        "zjScore": 663,
        "zjRank": 6583,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 622,
        "gzPhysicsRank": 5851
      },
      {
        "name": "航空航天类",
        "zjScore": 656,
        "zjRank": 9365,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 632,
        "gzPhysicsRank": 3849
      },
      {
        "name": "工程力学(钱伟长班)",
        "zjScore": 658,
        "zjRank": 8449,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 635,
        "gzPhysicsRank": 3394
      },
      {
        "name": "智能飞行器技术",
        "zjScore": 658,
        "zjRank": 8701,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 634,
        "gzPhysicsRank": 3597
      },
      {
        "name": "自动化",
        "zjScore": 658,
        "zjRank": 8659,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 638,
        "gzPhysicsRank": 3020
      },
      {
        "name": "电气工程及其自动化",
        "zjScore": 660,
        "zjRank": 7736,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 639,
        "gzPhysicsRank": 2841
      },
      {
        "name": "电子信息类",
        "zjScore": 658,
        "zjRank": 8758,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 635,
        "gzPhysicsRank": 3412
      },
      {
        "name": "机械工程",
        "zjScore": 656,
        "zjRank": 9319,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 629,
        "gzPhysicsRank": 4469
      },
      {
        "name": "飞行器控制与信息工程",
        "zjScore": 658,
        "zjRank": 8567,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 633,
        "gzPhysicsRank": 3751
      },
      {
        "name": "计算机科学与技术",
        "zjScore": 661,
        "zjRank": 7358,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 643,
        "gzPhysicsRank": 2448
      },
      {
        "name": "软件工程",
        "zjScore": 660,
        "zjRank": 7850,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 636,
        "gzPhysicsRank": 3304
      },
      {
        "name": "物联网工程",
        "zjScore": 658,
        "zjRank": 8443,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 629,
        "gzPhysicsRank": 4496
      },
      {
        "name": "信息安全",
        "zjScore": 658,
        "zjRank": 8487,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 636,
        "gzPhysicsRank": 3363
      },
      {
        "name": "无人驾驶航空器系统工程",
        "zjScore": 658,
        "zjRank": 8647,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 632,
        "gzPhysicsRank": 3841
      },
      {
        "name": "低空技术与工程",
        "zjScore": 660,
        "zjRank": 7685,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 636,
        "gzPhysicsRank": 3333
      },
      {
        "name": "微电子科学与工程(集成电路设计)",
        "zjScore": 657,
        "zjRank": 8961,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 635,
        "gzPhysicsRank": 3408
      },
      {
        "name": "人工智能",
        "zjScore": 661,
        "zjRank": 7311,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 622,
        "gzPhysicsRank": 5851
      },
      {
        "name": "具身智能",
        "zjScore": 661,
        "zjRank": 7507,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 637,
        "gzPhysicsRank": 3194
      },
      {
        "name": "人工智能(中外合作办学)",
        "zjScore": 650,
        "zjRank": 12364,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 622,
        "gzPhysicsRank": 5851
      },
      {
        "name": "工业工程(中外合作办学)",
        "zjScore": 644,
        "zjRank": 15436,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 609,
        "gzPhysicsRank": 8815
      },
      {
        "name": "飞行器控制与信息工程(中外合作办学)",
        "zjScore": 649,
        "zjRank": 12706,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 633,
        "gzPhysicsRank": 3751
      },
      {
        "name": "应用物理学(应用物理学+电子信息科学与技术双学士学位培养项目)",
        "zjScore": 657,
        "zjRank": 9038,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 611,
        "gzPhysicsRank": 8258
      }
    ]
  },
  {
    "name": "南京邮电大学",
    "region": "江苏",
    "city": "南京",
    "type": "双一流",
    "tags": "双一流",
    "zj": 635,
    "zjRank": 21661,
    "gzHistory": 578,
    "gzHistoryRank": 3023,
    "gzPhysics": 591,
    "gzPhysicsRank": 14228,
    "majors": [
      {
        "name": "通信工程",
        "zjScore": 649,
        "zjRank": 12713,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 625,
        "gzPhysicsRank": 5126
      },
      {
        "name": "电子信息工程",
        "zjScore": 649,
        "zjRank": 12890,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 622,
        "gzPhysicsRank": 5734
      },
      {
        "name": "电子科学与技术",
        "zjScore": 648,
        "zjRank": 13357,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 624,
        "gzPhysicsRank": 5472
      },
      {
        "name": "光电信息科学与工程",
        "zjScore": 646,
        "zjRank": 14542,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 619,
        "gzPhysicsRank": 6394
      },
      {
        "name": "微电子科学与工程",
        "zjScore": 646,
        "zjRank": 14535,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 622,
        "gzPhysicsRank": 5898
      },
      {
        "name": "计算机科学与技术",
        "zjScore": 650,
        "zjRank": 12159,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 624,
        "gzPhysicsRank": 5339
      },
      {
        "name": "软件工程",
        "zjScore": 646,
        "zjRank": 14641,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 624,
        "gzPhysicsRank": 5320
      },
      {
        "name": "人工智能",
        "zjScore": 645,
        "zjRank": 14901,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 620,
        "gzPhysicsRank": 6157
      },
      {
        "name": "物联网工程",
        "zjScore": 643,
        "zjRank": 16036,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 618,
        "gzPhysicsRank": 6705
      },
      {
        "name": "物流管理(双学士学位复合型人才培养项目)",
        "zjScore": 635,
        "zjRank": 21661,
        "gzHistoryScore": 578,
        "gzHistoryRank": 3023,
        "gzPhysicsScore": 591,
        "gzPhysicsRank": 14228
      },
      {
        "name": "信息管理与信息系统(双学士学位复合型人才培养项目)",
        "zjScore": 641,
        "zjRank": 17622,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 605,
        "gzPhysicsRank": 9733
      }
    ]
  },
  {
    "name": "河海大学",
    "region": "江苏",
    "city": "南京",
    "type": "双一流",
    "tags": "211",
    "zj": 614,
    "zjRank": 38948,
    "gzHistory": 588,
    "gzHistoryRank": 2323,
    "gzPhysics": 573,
    "gzPhysicsRank": 20696,
    "majors": [
      {
        "name": "水文与水资源工程",
        "zjScore": 645,
        "zjRank": 15059,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 614,
        "gzPhysicsRank": 7686
      },
      {
        "name": "水务工程",
        "zjScore": 647,
        "zjRank": 14040,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 608,
        "gzPhysicsRank": 9118
      },
      {
        "name": "水利水电工程",
        "zjScore": 649,
        "zjRank": 12941,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 622,
        "gzPhysicsRank": 5901
      },
      {
        "name": "智慧水利",
        "zjScore": 648,
        "zjRank": 13463,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 619,
        "gzPhysicsRank": 6355
      },
      {
        "name": "港口航道与海岸工程",
        "zjScore": 641,
        "zjRank": 17570,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 604,
        "gzPhysicsRank": 10125
      },
      {
        "name": "船舶与海洋工程",
        "zjScore": 642,
        "zjRank": 17081,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 609,
        "gzPhysicsRank": 8893
      },
      {
        "name": "交通工程",
        "zjScore": 643,
        "zjRank": 16047,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 600,
        "gzPhysicsRank": 11340
      },
      {
        "name": "给排水科学与工程",
        "zjScore": 640,
        "zjRank": 17975,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 591,
        "gzPhysicsRank": 14291
      },
      {
        "name": "环境工程",
        "zjScore": 639,
        "zjRank": 18737,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 598,
        "gzPhysicsRank": 11853
      },
      {
        "name": "环境生态工程",
        "zjScore": 638,
        "zjRank": 19456,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 590,
        "gzPhysicsRank": 14566
      },
      {
        "name": "能源与动力工程",
        "zjScore": 650,
        "zjRank": 12362,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 618,
        "gzPhysicsRank": 6703
      },
      {
        "name": "电气工程及其自动化",
        "zjScore": 654,
        "zjRank": 10466,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 629,
        "gzPhysicsRank": 4409
      },
      {
        "name": "计算机科学与技术",
        "zjScore": 653,
        "zjRank": 10775,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 626,
        "gzPhysicsRank": 5037
      },
      {
        "name": "软件工程",
        "zjScore": 653,
        "zjRank": 11114,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 627,
        "gzPhysicsRank": 4811
      },
      {
        "name": "应用物理学",
        "zjScore": 645,
        "zjRank": 14970,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 598,
        "gzPhysicsRank": 11980
      },
      {
        "name": "测绘工程",
        "zjScore": 639,
        "zjRank": 18944,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 595,
        "gzPhysicsRank": 12682
      },
      {
        "name": "农业水利工程(产教融合卓越班)",
        "zjScore": 642,
        "zjRank": 16994,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 597,
        "gzPhysicsRank": 12303
      },
      {
        "name": "海洋科学(科教融汇菁英班)",
        "zjScore": 638,
        "zjRank": 19662,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 602,
        "gzPhysicsRank": 10870
      },
      {
        "name": "自然地理与资源环境",
        "zjScore": 637,
        "zjRank": 20195,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 599,
        "gzPhysicsRank": 11639
      },
      {
        "name": "地理信息科学",
        "zjScore": 643,
        "zjRank": 16515,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 601,
        "gzPhysicsRank": 10993
      },
      {
        "name": "遥感科学与技术",
        "zjScore": 649,
        "zjRank": 12733,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 610,
        "gzPhysicsRank": 8583
      },
      {
        "name": "数学类",
        "zjScore": 647,
        "zjRank": 13724,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 607,
        "gzPhysicsRank": 9319
      },
      {
        "name": "信息管理与信息系统",
        "zjScore": 643,
        "zjRank": 16109,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 612,
        "gzPhysicsRank": 7999
      },
      {
        "name": "人力资源管理(产教融合卓越班)",
        "zjScore": 644,
        "zjRank": 15902,
        "gzHistoryScore": 590,
        "gzHistoryRank": 2149,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "大数据管理与应用",
        "zjScore": 645,
        "zjRank": 15037,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 622,
        "gzPhysicsRank": 5794
      },
      {
        "name": "社会学",
        "zjScore": 649,
        "zjRank": 13197,
        "gzHistoryScore": 588,
        "gzHistoryRank": 2323,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "法学(产教融合卓越班)",
        "zjScore": 650,
        "zjRank": 12512,
        "gzHistoryScore": 596,
        "gzHistoryRank": 1753,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "英语(产教融合卓越班)",
        "zjScore": 644,
        "zjRank": 15935,
        "gzHistoryScore": 591,
        "gzHistoryRank": 2131,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "工程力学(徐芝纶拔尖人才培养班)",
        "zjScore": 646,
        "zjRank": 14423,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 606,
        "gzPhysicsRank": 9649
      },
      {
        "name": "土木工程(茅以升拔尖人才培养班)",
        "zjScore": 638,
        "zjRank": 19553,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 573,
        "gzPhysicsRank": 20696
      },
      {
        "name": "水利类(大禹拔尖人才培养班)",
        "zjScore": 652,
        "zjRank": 11137,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 634,
        "gzPhysicsRank": 3674
      },
      {
        "name": "机械工程(中外合作办学)(河海里尔学院)",
        "zjScore": 634,
        "zjRank": 22134,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 616,
        "gzPhysicsRank": 7180
      },
      {
        "name": "土木工程(中外合作办学)(河海里尔学院)",
        "zjScore": 614,
        "zjRank": 38948,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 573,
        "gzPhysicsRank": 20696
      },
      {
        "name": "机械工程",
        "zjScore": 647,
        "zjRank": 13911,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 616,
        "gzPhysicsRank": 7180
      },
      {
        "name": "机器人工程",
        "zjScore": 651,
        "zjRank": 11824,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 623,
        "gzPhysicsRank": 5608
      },
      {
        "name": "电子信息工程",
        "zjScore": 653,
        "zjRank": 10819,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 626,
        "gzPhysicsRank": 5081
      },
      {
        "name": "物联网工程(产教融合卓越班)",
        "zjScore": 650,
        "zjRank": 12337,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 622,
        "gzPhysicsRank": 5777
      },
      {
        "name": "智能科学与技术",
        "zjScore": 653,
        "zjRank": 11060,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 620,
        "gzPhysicsRank": 6171
      },
      {
        "name": "新能源科学与工程",
        "zjScore": 648,
        "zjRank": 13479,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 619,
        "gzPhysicsRank": 6489
      },
      {
        "name": "材料科学与工程(产教融合卓越班)",
        "zjScore": 642,
        "zjRank": 16872,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 601,
        "gzPhysicsRank": 10916
      },
      {
        "name": "金融工程",
        "zjScore": 640,
        "zjRank": 18220,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 606,
        "gzPhysicsRank": 9664
      },
      {
        "name": "智能制造工程(未来技术班)",
        "zjScore": 648,
        "zjRank": 13225,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 621,
        "gzPhysicsRank": 6121
      }
    ]
  },
  {
    "name": "中国矿业大学",
    "region": "江苏",
    "city": "徐州",
    "type": "双一流",
    "tags": "211",
    "zj": 599,
    "zjRank": 55369,
    "gzHistory": 579,
    "gzHistoryRank": 2997,
    "gzPhysics": 530,
    "gzPhysicsRank": 41621,
    "majors": [
      {
        "name": "电气工程及其自动化",
        "zjScore": 649,
        "zjRank": 12680,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 629,
        "gzPhysicsRank": 4406
      },
      {
        "name": "机器人工程",
        "zjScore": 644,
        "zjRank": 15600,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 617,
        "gzPhysicsRank": 6890
      },
      {
        "name": "集成电路设计与集成系统",
        "zjScore": 645,
        "zjRank": 14963,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 619,
        "gzPhysicsRank": 6500
      },
      {
        "name": "自动化",
        "zjScore": 645,
        "zjRank": 15010,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 621,
        "gzPhysicsRank": 5948
      },
      {
        "name": "电子信息工程",
        "zjScore": 644,
        "zjRank": 15495,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 623,
        "gzPhysicsRank": 5634
      },
      {
        "name": "机械类",
        "zjScore": 644,
        "zjRank": 15693,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 614,
        "gzPhysicsRank": 7695
      },
      {
        "name": "能源动力类",
        "zjScore": 644,
        "zjRank": 15412,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 612,
        "gzPhysicsRank": 8017
      },
      {
        "name": "计算机类",
        "zjScore": 644,
        "zjRank": 15510,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 618,
        "gzPhysicsRank": 6672
      },
      {
        "name": "人工智能",
        "zjScore": 644,
        "zjRank": 15505,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 619,
        "gzPhysicsRank": 6430
      },
      {
        "name": "安全科学与工程类",
        "zjScore": 640,
        "zjRank": 17950,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 590,
        "gzPhysicsRank": 14605
      },
      {
        "name": "新能源材料与器件",
        "zjScore": 641,
        "zjRank": 17232,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 612,
        "gzPhysicsRank": 8125
      },
      {
        "name": "数学类",
        "zjScore": 638,
        "zjRank": 19267,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 607,
        "gzPhysicsRank": 9340
      },
      {
        "name": "遥感科学与技术",
        "zjScore": 641,
        "zjRank": 17469,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 611,
        "gzPhysicsRank": 8205
      },
      {
        "name": "大数据管理与应用",
        "zjScore": 641,
        "zjRank": 17669,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 614,
        "gzPhysicsRank": 7518
      },
      {
        "name": "市场营销(AI双学士学位培养项目)",
        "zjScore": 639,
        "zjRank": 19094,
        "gzHistoryScore": 585,
        "gzHistoryRank": 2504,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "工商管理类",
        "zjScore": 638,
        "zjRank": 19841,
        "gzHistoryScore": 584,
        "gzHistoryRank": 2626,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "金融学",
        "zjScore": 635,
        "zjRank": 21426,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 581,
        "gzPhysicsRank": 17474
      },
      {
        "name": "公共管理类",
        "zjScore": 636,
        "zjRank": 20952,
        "gzHistoryScore": 579,
        "gzHistoryRank": 2997,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "网络与新媒体",
        "zjScore": 639,
        "zjRank": 19118,
        "gzHistoryScore": 587,
        "gzHistoryRank": 2390,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "汉语言文学",
        "zjScore": 644,
        "zjRank": 15859,
        "gzHistoryScore": 592,
        "gzHistoryRank": 2017,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "法学",
        "zjScore": 645,
        "zjRank": 15373,
        "gzHistoryScore": 596,
        "gzHistoryRank": 1759,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "英语",
        "zjScore": 635,
        "zjRank": 21626,
        "gzHistoryScore": 580,
        "gzHistoryRank": 2868,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "英语(国际能源治理实验班)",
        "zjScore": 640,
        "zjRank": 18481,
        "gzHistoryScore": 580,
        "gzHistoryRank": 2868,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "土木工程(中外合作办学)",
        "zjScore": 599,
        "zjRank": 55369,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 530,
        "gzPhysicsRank": 41621
      },
      {
        "name": "建筑环境与能源应用工程(中外合作办学)",
        "zjScore": 608,
        "zjRank": 45280,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 555,
        "gzPhysicsRank": 28197
      }
    ]
  },
  {
    "name": "江南大学",
    "region": "江苏",
    "city": "无锡",
    "type": "双一流",
    "tags": "211",
    "zj": 630,
    "zjRank": 25239,
    "gzHistory": 592,
    "gzHistoryRank": 1988,
    "gzPhysics": 577,
    "gzPhysicsRank": 19086,
    "majors": [
      {
        "name": "食品科学与工程(食品AI卓越创新班)",
        "zjScore": 651,
        "zjRank": 12020,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 623,
        "gzPhysicsRank": 5657
      },
      {
        "name": "食品科学与工程",
        "zjScore": 647,
        "zjRank": 13957,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 623,
        "gzPhysicsRank": 5657
      },
      {
        "name": "生物工程",
        "zjScore": 639,
        "zjRank": 19240,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 613,
        "gzPhysicsRank": 7923
      },
      {
        "name": "生物工程(国家生命科学与技术人才培养基地班)",
        "zjScore": 643,
        "zjRank": 16365,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 613,
        "gzPhysicsRank": 7923
      },
      {
        "name": "生物技术(生物AI卓越创新班)",
        "zjScore": 639,
        "zjRank": 18778,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 605,
        "gzPhysicsRank": 9878
      },
      {
        "name": "生物技术",
        "zjScore": 637,
        "zjRank": 20188,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 605,
        "gzPhysicsRank": 9878
      },
      {
        "name": "酿酒工程",
        "zjScore": 634,
        "zjRank": 22511,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 608,
        "gzPhysicsRank": 9171
      },
      {
        "name": "合成生物学",
        "zjScore": 636,
        "zjRank": 21033,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 604,
        "gzPhysicsRank": 10236
      },
      {
        "name": "高分子材料与工程",
        "zjScore": 639,
        "zjRank": 18896,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 612,
        "gzPhysicsRank": 8180
      },
      {
        "name": "应用化学",
        "zjScore": 636,
        "zjRank": 20742,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 587,
        "gzPhysicsRank": 15529
      },
      {
        "name": "环境科学",
        "zjScore": 636,
        "zjRank": 20633,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 577,
        "gzPhysicsRank": 19086
      },
      {
        "name": "环境工程",
        "zjScore": 633,
        "zjRank": 23109,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 586,
        "gzPhysicsRank": 15735
      },
      {
        "name": "药学",
        "zjScore": 633,
        "zjRank": 23351,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 582,
        "gzPhysicsRank": 17373
      },
      {
        "name": "临床医学(卓越医师创新班)",
        "zjScore": 657,
        "zjRank": 9205,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 612,
        "gzPhysicsRank": 8144
      },
      {
        "name": "临床医学",
        "zjScore": 639,
        "zjRank": 18734,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 612,
        "gzPhysicsRank": 8144
      },
      {
        "name": "自动化(数字智能卓越创新班)",
        "zjScore": 652,
        "zjRank": 11209,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 625,
        "gzPhysicsRank": 5135
      },
      {
        "name": "自动化",
        "zjScore": 647,
        "zjRank": 14031,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 625,
        "gzPhysicsRank": 5135
      },
      {
        "name": "微电子科学与工程",
        "zjScore": 647,
        "zjRank": 13826,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 621,
        "gzPhysicsRank": 6066
      },
      {
        "name": "信息与计算科学",
        "zjScore": 644,
        "zjRank": 15612,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 605,
        "gzPhysicsRank": 9811
      },
      {
        "name": "光电信息科学与工程",
        "zjScore": 644,
        "zjRank": 15487,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 620,
        "gzPhysicsRank": 6297
      },
      {
        "name": "机械工程",
        "zjScore": 643,
        "zjRank": 16122,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 609,
        "gzPhysicsRank": 8807
      },
      {
        "name": "人工智能",
        "zjScore": 647,
        "zjRank": 13998,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 621,
        "gzPhysicsRank": 5995
      },
      {
        "name": "计算机科学与技术",
        "zjScore": 648,
        "zjRank": 13464,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 623,
        "gzPhysicsRank": 5513
      },
      {
        "name": "金融学",
        "zjScore": 643,
        "zjRank": 16507,
        "gzHistoryScore": 592,
        "gzHistoryRank": 1988,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "汉语言文学",
        "zjScore": 645,
        "zjRank": 15323,
        "gzHistoryScore": 597,
        "gzHistoryRank": 1695,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "人工智能教育",
        "zjScore": 639,
        "zjRank": 19011,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 602,
        "gzPhysicsRank": 10843
      },
      {
        "name": "法学",
        "zjScore": 648,
        "zjRank": 13585,
        "gzHistoryScore": 597,
        "gzHistoryRank": 1740,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "食品科学与工程(中外合作办学)",
        "zjScore": 630,
        "zjRank": 25239,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 623,
        "gzPhysicsRank": 5657
      }
    ]
  },
  {
    "name": "苏州大学",
    "region": "江苏",
    "city": "苏州",
    "type": "双一流",
    "tags": "211",
    "zj": 634,
    "zjRank": 22494,
    "gzHistory": 591,
    "gzHistoryRank": 2062,
    "gzPhysics": 605,
    "gzPhysicsRank": 9850,
    "majors": [
      {
        "name": "汉语言文学(师范)",
        "zjScore": 658,
        "zjRank": 8805,
        "gzHistoryScore": 610,
        "gzHistoryRank": 1089,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "网络与新媒体",
        "zjScore": 656,
        "zjRank": 9720,
        "gzHistoryScore": 601,
        "gzHistoryRank": 1518,
        "gzPhysicsScore": 605,
        "gzPhysicsRank": 9850
      },
      {
        "name": "思想政治教育(师范)",
        "zjScore": 652,
        "zjRank": 11486,
        "gzHistoryScore": 603,
        "gzHistoryRank": 1382,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "教育学(师范)",
        "zjScore": 649,
        "zjRank": 13171,
        "gzHistoryScore": 591,
        "gzHistoryRank": 2062,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "法学",
        "zjScore": 659,
        "zjRank": 8247,
        "gzHistoryScore": 605,
        "gzHistoryRank": 1306,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "统计学",
        "zjScore": 654,
        "zjRank": 10326,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 621,
        "gzPhysicsRank": 5971
      },
      {
        "name": "软件工程",
        "zjScore": 660,
        "zjRank": 7633,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 632,
        "gzPhysicsRank": 3851
      },
      {
        "name": "计算机科学与技术",
        "zjScore": 659,
        "zjRank": 8033,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 632,
        "gzPhysicsRank": 3915
      },
      {
        "name": "电子信息工程",
        "zjScore": 657,
        "zjRank": 8993,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 630,
        "gzPhysicsRank": 4181
      },
      {
        "name": "通信工程",
        "zjScore": 655,
        "zjRank": 9894,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 629,
        "gzPhysicsRank": 4512
      },
      {
        "name": "电气工程及其自动化",
        "zjScore": 658,
        "zjRank": 8463,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 630,
        "gzPhysicsRank": 4204
      },
      {
        "name": "机械工程",
        "zjScore": 654,
        "zjRank": 10332,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 623,
        "gzPhysicsRank": 5597
      },
      {
        "name": "电气工程与智能控制",
        "zjScore": 656,
        "zjRank": 9350,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 627,
        "gzPhysicsRank": 4730
      },
      {
        "name": "人工智能",
        "zjScore": 658,
        "zjRank": 8606,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 630,
        "gzPhysicsRank": 4284
      },
      {
        "name": "机械电子工程",
        "zjScore": 655,
        "zjRank": 10095,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 625,
        "gzPhysicsRank": 5116
      },
      {
        "name": "临床医学(5+3一体化)",
        "zjScore": 661,
        "zjRank": 7549,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 625,
        "gzPhysicsRank": 5105
      },
      {
        "name": "临床医学",
        "zjScore": 656,
        "zjRank": 9622,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 625,
        "gzPhysicsRank": 5105
      },
      {
        "name": "口腔医学",
        "zjScore": 651,
        "zjRank": 11745,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 629,
        "gzPhysicsRank": 4465
      },
      {
        "name": "生物制药(中外合作办学)",
        "zjScore": 636,
        "zjRank": 20658,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 610,
        "gzPhysicsRank": 8664
      },
      {
        "name": "药学(中外合作办学)",
        "zjScore": 634,
        "zjRank": 22494,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 605,
        "gzPhysicsRank": 9816
      }
    ]
  },
  {
    "name": "南京审计大学",
    "region": "江苏",
    "city": "南京",
    "type": "普通本科",
    "tags": "",
    "zj": 577,
    "zjRank": 80969,
    "gzHistory": 566,
    "gzHistoryRank": 4194,
    "gzPhysics": 544,
    "gzPhysicsRank": 33703,
    "majors": [
      {
        "name": "审计学",
        "zjScore": 645,
        "zjRank": 15149,
        "gzHistoryScore": 602,
        "gzHistoryRank": 1460,
        "gzPhysicsScore": 611,
        "gzPhysicsRank": 8281
      },
      {
        "name": "会计学",
        "zjScore": 643,
        "zjRank": 16455,
        "gzHistoryScore": 592,
        "gzHistoryRank": 1989,
        "gzPhysicsScore": 600,
        "gzPhysicsRank": 11414
      },
      {
        "name": "财务管理",
        "zjScore": 640,
        "zjRank": 18434,
        "gzHistoryScore": 580,
        "gzHistoryRank": 2924,
        "gzPhysicsScore": 589,
        "gzPhysicsRank": 14692
      },
      {
        "name": "大数据管理与应用",
        "zjScore": 616,
        "zjRank": 37044,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 570,
        "gzPhysicsRank": 21971
      },
      {
        "name": "数字经济",
        "zjScore": 616,
        "zjRank": 37550,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 587,
        "gzPhysicsRank": 15381
      },
      {
        "name": "金融学",
        "zjScore": 633,
        "zjRank": 22955,
        "gzHistoryScore": 576,
        "gzHistoryRank": 3259,
        "gzPhysicsScore": 572,
        "gzPhysicsRank": 20969
      },
      {
        "name": "法学类(法务会计)",
        "zjScore": 638,
        "zjRank": 19850,
        "gzHistoryScore": 581,
        "gzHistoryRank": 2803,
        "gzPhysicsScore": 580,
        "gzPhysicsRank": 18126
      },
      {
        "name": "纪检监察",
        "zjScore": 642,
        "zjRank": 17168,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 600,
        "gzPhysicsRank": 11236
      },
      {
        "name": "计算机科学与技术",
        "zjScore": 625,
        "zjRank": 29401,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 580,
        "gzPhysicsRank": 18063
      },
      {
        "name": "金融数学",
        "zjScore": 610,
        "zjRank": 43297,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 571,
        "gzPhysicsRank": 21447
      },
      {
        "name": "英语",
        "zjScore": 609,
        "zjRank": 44688,
        "gzHistoryScore": 566,
        "gzHistoryRank": 4194,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "金融工程(中外合作办学)",
        "zjScore": 593,
        "zjRank": 61730,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 557,
        "gzPhysicsRank": 27578
      },
      {
        "name": "工程管理(中外合作办学)",
        "zjScore": 577,
        "zjRank": 80969,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 544,
        "gzPhysicsRank": 33703
      },
      {
        "name": "审计学(中外合作办学)",
        "zjScore": 632,
        "zjRank": 24101,
        "gzHistoryScore": 602,
        "gzHistoryRank": 1460,
        "gzPhysicsScore": 611,
        "gzPhysicsRank": 8281
      },
      {
        "name": "工商管理(双学士学位复合型人才培养项目)",
        "zjScore": 638,
        "zjRank": 19783,
        "gzHistoryScore": 568,
        "gzHistoryRank": 4020,
        "gzPhysicsScore": 545,
        "gzPhysicsRank": 33279
      }
    ]
  },
  {
    "name": "南京工业大学",
    "region": "江苏",
    "city": "南京",
    "type": "普通本科",
    "tags": "",
    "zj": 593,
    "zjRank": 62076,
    "gzHistory": 530,
    "gzHistoryRank": 9334,
    "gzPhysics": 525,
    "gzPhysicsRank": 44732,
    "majors": [
      {
        "name": "消防工程",
        "zjScore": 600,
        "zjRank": 53978,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 560,
        "gzPhysicsRank": 26067
      },
      {
        "name": "安全工程",
        "zjScore": 599,
        "zjRank": 55149,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 568,
        "gzPhysicsRank": 22549
      },
      {
        "name": "环境工程",
        "zjScore": 597,
        "zjRank": 57656,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 544,
        "gzPhysicsRank": 33996
      },
      {
        "name": "水质科学与技术",
        "zjScore": 600,
        "zjRank": 54109,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 551,
        "gzPhysicsRank": 30260
      },
      {
        "name": "应急管理",
        "zjScore": 596,
        "zjRank": 58672,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 541,
        "gzPhysicsRank": 35579
      },
      {
        "name": "应急技术与管理",
        "zjScore": 600,
        "zjRank": 54517,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 549,
        "gzPhysicsRank": 31197
      },
      {
        "name": "金属材料工程",
        "zjScore": 611,
        "zjRank": 42629,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 561,
        "gzPhysicsRank": 25835
      },
      {
        "name": "材料科学与工程",
        "zjScore": 618,
        "zjRank": 35168,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 582,
        "gzPhysicsRank": 17247
      },
      {
        "name": "化学工程与工艺",
        "zjScore": 620,
        "zjRank": 33366,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 585,
        "gzPhysicsRank": 16144
      },
      {
        "name": "化工安全工程",
        "zjScore": 609,
        "zjRank": 44791,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 560,
        "gzPhysicsRank": 26195
      },
      {
        "name": "应用化学",
        "zjScore": 614,
        "zjRank": 38849,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 564,
        "gzPhysicsRank": 24249
      },
      {
        "name": "化学",
        "zjScore": 610,
        "zjRank": 43368,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 556,
        "gzPhysicsRank": 27849
      },
      {
        "name": "智能制造工程",
        "zjScore": 624,
        "zjRank": 30209,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 585,
        "gzPhysicsRank": 16123
      },
      {
        "name": "建筑电气与智能化",
        "zjScore": 613,
        "zjRank": 40491,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 575,
        "gzPhysicsRank": 19654
      },
      {
        "name": "自动化",
        "zjScore": 630,
        "zjRank": 24951,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 596,
        "gzPhysicsRank": 12628
      },
      {
        "name": "电气工程及其自动化",
        "zjScore": 630,
        "zjRank": 25274,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 601,
        "gzPhysicsRank": 10988
      },
      {
        "name": "电气工程及其自动化(中外合作办学)",
        "zjScore": 623,
        "zjRank": 30837,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 601,
        "gzPhysicsRank": 10988
      },
      {
        "name": "机械工程",
        "zjScore": 625,
        "zjRank": 29068,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 588,
        "gzPhysicsRank": 15215
      },
      {
        "name": "车辆工程",
        "zjScore": 621,
        "zjRank": 32765,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 585,
        "gzPhysicsRank": 16104
      },
      {
        "name": "过程装备与控制工程",
        "zjScore": 617,
        "zjRank": 36031,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 569,
        "gzPhysicsRank": 22266
      },
      {
        "name": "机械工程(中外合作办学)",
        "zjScore": 622,
        "zjRank": 31445,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 588,
        "gzPhysicsRank": 15215
      },
      {
        "name": "能源与动力工程",
        "zjScore": 628,
        "zjRank": 26545,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 591,
        "gzPhysicsRank": 13964
      },
      {
        "name": "储能科学与工程",
        "zjScore": 620,
        "zjRank": 33263,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 593,
        "gzPhysicsRank": 13522
      },
      {
        "name": "药学",
        "zjScore": 606,
        "zjRank": 47189,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 553,
        "gzPhysicsRank": 29294
      },
      {
        "name": "城乡规划",
        "zjScore": 594,
        "zjRank": 60783,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 530,
        "gzPhysicsRank": 41618
      },
      {
        "name": "建筑学",
        "zjScore": 594,
        "zjRank": 60848,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 525,
        "gzPhysicsRank": 44732
      },
      {
        "name": "会计学",
        "zjScore": 621,
        "zjRank": 32789,
        "gzHistoryScore": 571,
        "gzHistoryRank": 3631,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "工商管理",
        "zjScore": 616,
        "zjRank": 36935,
        "gzHistoryScore": 547,
        "gzHistoryRank": 6540,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "金融学",
        "zjScore": 623,
        "zjRank": 30619,
        "gzHistoryScore": 556,
        "gzHistoryRank": 5331,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "工业工程",
        "zjScore": 613,
        "zjRank": 40260,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 570,
        "gzPhysicsRank": 21822
      },
      {
        "name": "行政管理",
        "zjScore": 605,
        "zjRank": 49102,
        "gzHistoryScore": 547,
        "gzHistoryRank": 6542,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "法学",
        "zjScore": 632,
        "zjRank": 24064,
        "gzHistoryScore": 578,
        "gzHistoryRank": 3088,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "日语",
        "zjScore": 600,
        "zjRank": 54545,
        "gzHistoryScore": 530,
        "gzHistoryRank": 9334,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "汉语国际教育",
        "zjScore": 607,
        "zjRank": 46418,
        "gzHistoryScore": 552,
        "gzHistoryRank": 5910,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "制药工程",
        "zjScore": 615,
        "zjRank": 38425,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 563,
        "gzPhysicsRank": 24846
      },
      {
        "name": "生物工程",
        "zjScore": 607,
        "zjRank": 46013,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 560,
        "gzPhysicsRank": 26087
      },
      {
        "name": "制药工程(中外合作办学)",
        "zjScore": 593,
        "zjRank": 62076,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 563,
        "gzPhysicsRank": 24846
      },
      {
        "name": "食品科学与工程",
        "zjScore": 611,
        "zjRank": 42055,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 561,
        "gzPhysicsRank": 25785
      },
      {
        "name": "轻化工程",
        "zjScore": 605,
        "zjRank": 48588,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 563,
        "gzPhysicsRank": 24625
      },
      {
        "name": "人工智能",
        "zjScore": 629,
        "zjRank": 25689,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 595,
        "gzPhysicsRank": 12875
      },
      {
        "name": "通信工程",
        "zjScore": 629,
        "zjRank": 26154,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 595,
        "gzPhysicsRank": 12920
      },
      {
        "name": "电子信息工程",
        "zjScore": 629,
        "zjRank": 25876,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 598,
        "gzPhysicsRank": 11826
      },
      {
        "name": "电子信息工程(中外合作办学)",
        "zjScore": 618,
        "zjRank": 35330,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 598,
        "gzPhysicsRank": 11826
      },
      {
        "name": "柔性电子学",
        "zjScore": 624,
        "zjRank": 30153,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 588,
        "gzPhysicsRank": 14992
      },
      {
        "name": "电子科学与技术",
        "zjScore": 627,
        "zjRank": 27645,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 592,
        "gzPhysicsRank": 13846
      },
      {
        "name": "光电信息科学与工程",
        "zjScore": 626,
        "zjRank": 28381,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 592,
        "gzPhysicsRank": 13758
      },
      {
        "name": "工程力学",
        "zjScore": 618,
        "zjRank": 35533,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 569,
        "gzPhysicsRank": 22393
      },
      {
        "name": "应用物理学",
        "zjScore": 612,
        "zjRank": 40852,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 573,
        "gzPhysicsRank": 20543
      },
      {
        "name": "遥感科学与技术",
        "zjScore": 618,
        "zjRank": 35406,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 579,
        "gzPhysicsRank": 18285
      },
      {
        "name": "给排水科学与工程",
        "zjScore": 596,
        "zjRank": 58245,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 535,
        "gzPhysicsRank": 38767
      },
      {
        "name": "交通工程",
        "zjScore": 609,
        "zjRank": 43920,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 569,
        "gzPhysicsRank": 22319
      },
      {
        "name": "智能建造",
        "zjScore": 615,
        "zjRank": 38347,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 565,
        "gzPhysicsRank": 23905
      }
    ]
  },
  {
    "name": "南京工程学院",
    "region": "江苏",
    "city": "南京",
    "type": "普通本科",
    "tags": "",
    "zj": 569,
    "zjRank": 91403,
    "gzHistory": 503,
    "gzHistoryRank": 15640,
    "gzPhysics": 508,
    "gzPhysicsRank": 55959,
    "majors": [
      {
        "name": "机械电子工程",
        "zjScore": 612,
        "zjRank": 41560,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 560,
        "gzPhysicsRank": 26255
      },
      {
        "name": "材料类",
        "zjScore": 578,
        "zjRank": 79828,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 508,
        "gzPhysicsRank": 55959
      },
      {
        "name": "能源动力类",
        "zjScore": 605,
        "zjRank": 48688,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 554,
        "gzPhysicsRank": 28919
      },
      {
        "name": "电气工程及其自动化(电力系统及其自动化)",
        "zjScore": 644,
        "zjRank": 15651,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 609,
        "gzPhysicsRank": 8928
      },
      {
        "name": "电气工程及其自动化(电力系统继电保护)",
        "zjScore": 641,
        "zjRank": 17433,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 609,
        "gzPhysicsRank": 8928
      },
      {
        "name": "电气工程及其自动化(输配电工程)",
        "zjScore": 638,
        "zjRank": 19359,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 609,
        "gzPhysicsRank": 8928
      },
      {
        "name": "智能电网信息工程",
        "zjScore": 633,
        "zjRank": 22747,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 601,
        "gzPhysicsRank": 10891
      },
      {
        "name": "电气工程及其自动化(中外合作办学)",
        "zjScore": 625,
        "zjRank": 29149,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 609,
        "gzPhysicsRank": 8928
      },
      {
        "name": "自动化",
        "zjScore": 624,
        "zjRank": 29942,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 572,
        "gzPhysicsRank": 20868
      },
      {
        "name": "通信工程",
        "zjScore": 604,
        "zjRank": 50085,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 559,
        "gzPhysicsRank": 26464
      },
      {
        "name": "车辆工程",
        "zjScore": 596,
        "zjRank": 58562,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 545,
        "gzPhysicsRank": 33424
      },
      {
        "name": "财务管理",
        "zjScore": 597,
        "zjRank": 57625,
        "gzHistoryScore": 528,
        "gzHistoryRank": 9798,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "物流管理",
        "zjScore": 589,
        "zjRank": 67216,
        "gzHistoryScore": 503,
        "gzHistoryRank": 15640,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "大数据管理与应用",
        "zjScore": 596,
        "zjRank": 58154,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 537,
        "gzPhysicsRank": 37494
      },
      {
        "name": "软件工程(中外合作办学)",
        "zjScore": 569,
        "zjRank": 91403,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 570,
        "gzPhysicsRank": 21851
      }
    ]
  },
  {
    "name": "南京晓庄学院",
    "region": "江苏",
    "city": "南京",
    "type": "普通本科",
    "tags": "",
    "zj": 576,
    "zjRank": 82665,
    "gzHistory": 497,
    "gzHistoryRank": 17165,
    "gzPhysics": 512,
    "gzPhysicsRank": 52669,
    "majors": [
      {
        "name": "日语",
        "zjScore": 576,
        "zjRank": 82665,
        "gzHistoryScore": 497,
        "gzHistoryRank": 17165,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "网络与新媒体",
        "zjScore": 586,
        "zjRank": 70718,
        "gzHistoryScore": 517,
        "gzHistoryRank": 12037,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "财务管理",
        "zjScore": 588,
        "zjRank": 68340,
        "gzHistoryScore": 519,
        "gzHistoryRank": 11662,
        "gzPhysicsScore": 512,
        "gzPhysicsRank": 52669
      },
      {
        "name": "英语(师范)",
        "zjScore": 584,
        "zjRank": 73334,
        "gzHistoryScore": 519,
        "gzHistoryRank": 11659,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      }
    ]
  },
  {
    "name": "南京特殊教育师范学院",
    "region": "江苏",
    "city": "南京",
    "type": "普通本科",
    "tags": "",
    "zj": 496,
    "zjRank": 181857,
    "gzHistory": 493,
    "gzHistoryRank": 18333,
    "gzPhysics": 466,
    "gzPhysicsRank": 89559,
    "majors": [
      {
        "name": "孤独症儿童教育(师范)",
        "zjScore": 596,
        "zjRank": 59353,
        "gzHistoryScore": 525,
        "gzHistoryRank": 10361,
        "gzPhysicsScore": 524,
        "gzPhysicsRank": 44847
      },
      {
        "name": "特殊教育(师范)",
        "zjScore": 598,
        "zjRank": 56875,
        "gzHistoryScore": 532,
        "gzHistoryRank": 9047,
        "gzPhysicsScore": 546,
        "gzPhysicsRank": 32918
      },
      {
        "name": "手语翻译",
        "zjScore": 585,
        "zjRank": 71979,
        "gzHistoryScore": 508,
        "gzHistoryRank": 14221,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "应用心理学",
        "zjScore": 573,
        "zjRank": 86301,
        "gzHistoryScore": 514,
        "gzHistoryRank": 12856,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "教育康复学(师范)",
        "zjScore": 592,
        "zjRank": 63754,
        "gzHistoryScore": 507,
        "gzHistoryRank": 14310,
        "gzPhysicsScore": 486,
        "gzPhysicsRank": 72470
      },
      {
        "name": "学前教育(师范)",
        "zjScore": 581,
        "zjRank": 76791,
        "gzHistoryScore": 502,
        "gzHistoryRank": 15944,
        "gzPhysicsScore": 470,
        "gzPhysicsRank": 85757
      },
      {
        "name": "公共事业管理",
        "zjScore": 569,
        "zjRank": 92123,
        "gzHistoryScore": 493,
        "gzHistoryRank": 18333,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "无障碍管理",
        "zjScore": 571,
        "zjRank": 88969,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 466,
        "gzPhysicsRank": 89559
      },
      {
        "name": "英语(师范)",
        "zjScore": 572,
        "zjRank": 88249,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 485,
        "gzPhysicsRank": 73226
      },
      {
        "name": "康复治疗学",
        "zjScore": 559,
        "zjRank": 103824,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 467,
        "gzPhysicsRank": 88364
      },
      {
        "name": "软件工程",
        "zjScore": 545,
        "zjRank": 121874,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 483,
        "gzPhysicsRank": 74953
      },
      {
        "name": "数学与应用数学(师范)",
        "zjScore": 536,
        "zjRank": 132672,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 469,
        "gzPhysicsRank": 86794
      },
      {
        "name": "数学与应用数学(中外合作办学)",
        "zjScore": 498,
        "zjRank": 179339,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 469,
        "gzPhysicsRank": 86794
      },
      {
        "name": "数据科学与大数据技术(中外合作办学)",
        "zjScore": 496,
        "zjRank": 181857,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 476,
        "gzPhysicsRank": 80231
      }
    ]
  },
  {
    "name": "南京艺术学院",
    "region": "江苏",
    "city": "南京",
    "type": "普通本科",
    "tags": "",
    "zj": 595,
    "zjRank": 60441,
    "gzHistory": 528,
    "gzHistoryRank": 9647,
    "gzPhysics": null,
    "gzPhysicsRank": null,
    "majors": [
      {
        "name": "广播电视编导",
        "zjScore": 595,
        "zjRank": 60441,
        "gzHistoryScore": 528,
        "gzHistoryRank": 9647,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      }
    ]
  },
  {
    "name": "南京财经大学",
    "region": "江苏",
    "city": "南京",
    "type": "普通本科",
    "tags": "",
    "zj": 592,
    "zjRank": 63243,
    "gzHistory": 546,
    "gzHistoryRank": 6659,
    "gzPhysics": 537,
    "gzPhysicsRank": 37582,
    "majors": [
      {
        "name": "财政学类",
        "zjScore": 634,
        "zjRank": 22637,
        "gzHistoryScore": 577,
        "gzHistoryRank": 3128,
        "gzPhysicsScore": 577,
        "gzPhysicsRank": 19247
      },
      {
        "name": "国际经济与贸易",
        "zjScore": 622,
        "zjRank": 32281,
        "gzHistoryScore": 563,
        "gzHistoryRank": 4541,
        "gzPhysicsScore": 544,
        "gzPhysicsRank": 33527
      },
      {
        "name": "贸易经济",
        "zjScore": 616,
        "zjRank": 37737,
        "gzHistoryScore": 554,
        "gzHistoryRank": 5665,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "法学",
        "zjScore": 638,
        "zjRank": 19834,
        "gzHistoryScore": 585,
        "gzHistoryRank": 2505,
        "gzPhysicsScore": 586,
        "gzPhysicsRank": 15736
      },
      {
        "name": "汉语言文学",
        "zjScore": 625,
        "zjRank": 29602,
        "gzHistoryScore": 571,
        "gzHistoryRank": 3651,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "英语",
        "zjScore": 612,
        "zjRank": 41608,
        "gzHistoryScore": 560,
        "gzHistoryRank": 4937,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "商务英语",
        "zjScore": 611,
        "zjRank": 42306,
        "gzHistoryScore": 554,
        "gzHistoryRank": 5620,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "广告学",
        "zjScore": 613,
        "zjRank": 40513,
        "gzHistoryScore": 551,
        "gzHistoryRank": 6073,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "网络与新媒体",
        "zjScore": 621,
        "zjRank": 32831,
        "gzHistoryScore": 569,
        "gzHistoryRank": 3834,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "工商管理类",
        "zjScore": 635,
        "zjRank": 21822,
        "gzHistoryScore": 581,
        "gzHistoryRank": 2800,
        "gzPhysicsScore": 578,
        "gzPhysicsRank": 18712
      },
      {
        "name": "工商管理",
        "zjScore": 632,
        "zjRank": 24086,
        "gzHistoryScore": 572,
        "gzHistoryRank": 3611,
        "gzPhysicsScore": 561,
        "gzPhysicsRank": 25805
      },
      {
        "name": "人力资源管理",
        "zjScore": 617,
        "zjRank": 36789,
        "gzHistoryScore": 550,
        "gzHistoryRank": 6214,
        "gzPhysicsScore": 537,
        "gzPhysicsRank": 37582
      },
      {
        "name": "劳动与社会保障",
        "zjScore": 613,
        "zjRank": 40552,
        "gzHistoryScore": 546,
        "gzHistoryRank": 6659,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "电子商务",
        "zjScore": 610,
        "zjRank": 43339,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 538,
        "gzPhysicsRank": 36887
      },
      {
        "name": "经济学类",
        "zjScore": 617,
        "zjRank": 36082,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 570,
        "gzPhysicsRank": 21898
      },
      {
        "name": "金融工程",
        "zjScore": 607,
        "zjRank": 46129,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 553,
        "gzPhysicsRank": 29147
      },
      {
        "name": "金融科技",
        "zjScore": 601,
        "zjRank": 53698,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 557,
        "gzPhysicsRank": 27450
      },
      {
        "name": "管理科学",
        "zjScore": 596,
        "zjRank": 58646,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 537,
        "gzPhysicsRank": 37720
      },
      {
        "name": "质量管理工程",
        "zjScore": 601,
        "zjRank": 52965,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 541,
        "gzPhysicsRank": 35290
      },
      {
        "name": "数学与应用数学",
        "zjScore": 614,
        "zjRank": 39018,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 555,
        "gzPhysicsRank": 28304
      },
      {
        "name": "计算机科学与技术",
        "zjScore": 619,
        "zjRank": 34333,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 585,
        "gzPhysicsRank": 16273
      },
      {
        "name": "食品科学与工程类",
        "zjScore": 603,
        "zjRank": 50336,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 539,
        "gzPhysicsRank": 36159
      },
      {
        "name": "金融工程(中外合作办学)",
        "zjScore": 592,
        "zjRank": 63243,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 553,
        "gzPhysicsRank": 29147
      },
      {
        "name": "大数据管理与应用(中外合作办学)",
        "zjScore": 596,
        "zjRank": 58405,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 565,
        "gzPhysicsRank": 23812
      },
      {
        "name": "工商管理(中外合作办学)(环境商务)",
        "zjScore": 603,
        "zjRank": 51056,
        "gzHistoryScore": 572,
        "gzHistoryRank": 3611,
        "gzPhysicsScore": 561,
        "gzPhysicsRank": 25805
      }
    ]
  },
  {
    "name": "金陵科技学院",
    "region": "江苏",
    "city": "南京",
    "type": "普通本科",
    "tags": "",
    "zj": 579,
    "zjRank": 78668,
    "gzHistory": 494,
    "gzHistoryRank": 18104,
    "gzPhysics": 483,
    "gzPhysicsRank": 74186,
    "majors": [
      {
        "name": "国际经济与贸易",
        "zjScore": 586,
        "zjRank": 70648,
        "gzHistoryScore": 501,
        "gzHistoryRank": 15965,
        "gzPhysicsScore": 491,
        "gzPhysicsRank": 68140
      },
      {
        "name": "会计学",
        "zjScore": 604,
        "zjRank": 49426,
        "gzHistoryScore": 534,
        "gzHistoryRank": 8518,
        "gzPhysicsScore": 574,
        "gzPhysicsRank": 20038
      },
      {
        "name": "金融学",
        "zjScore": 592,
        "zjRank": 63477,
        "gzHistoryScore": 509,
        "gzHistoryRank": 13840,
        "gzPhysicsScore": 517,
        "gzPhysicsRank": 49768
      },
      {
        "name": "市场营销",
        "zjScore": 581,
        "zjRank": 76848,
        "gzHistoryScore": 494,
        "gzHistoryRank": 18104,
        "gzPhysicsScore": 487,
        "gzPhysicsRank": 71406
      },
      {
        "name": "车辆工程",
        "zjScore": 579,
        "zjRank": 78668,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 529,
        "gzPhysicsRank": 41951
      },
      {
        "name": "物联网工程",
        "zjScore": 596,
        "zjRank": 58198,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 535,
        "gzPhysicsRank": 38924
      },
      {
        "name": "城乡规划",
        "zjScore": 583,
        "zjRank": 74076,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 483,
        "gzPhysicsRank": 74186
      },
      {
        "name": "软件工程",
        "zjScore": 603,
        "zjRank": 50732,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 545,
        "gzPhysicsRank": 33350
      },
      {
        "name": "计算机科学与技术",
        "zjScore": 610,
        "zjRank": 43479,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 547,
        "gzPhysicsRank": 32036
      },
      {
        "name": "通信工程",
        "zjScore": 598,
        "zjRank": 56269,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 536,
        "gzPhysicsRank": 38352
      },
      {
        "name": "网络工程",
        "zjScore": 587,
        "zjRank": 69227,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 528,
        "gzPhysicsRank": 42603
      },
      {
        "name": "食品科学与工程",
        "zjScore": 580,
        "zjRank": 77569,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 497,
        "gzPhysicsRank": 63346
      }
    ]
  },
  {
    "name": "南通大学",
    "region": "江苏",
    "city": "南通",
    "type": "普通本科",
    "tags": "",
    "zj": 544,
    "zjRank": 122799,
    "gzHistory": 534,
    "gzHistoryRank": 8610,
    "gzPhysics": 522,
    "gzPhysicsRank": 46415,
    "majors": [
      {
        "name": "小学教育(师范)",
        "zjScore": 609,
        "zjRank": 44633,
        "gzHistoryScore": 544,
        "gzHistoryRank": 6991,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "学前教育(师范)",
        "zjScore": 595,
        "zjRank": 59930,
        "gzHistoryScore": 534,
        "gzHistoryRank": 8610,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "应用心理学",
        "zjScore": 603,
        "zjRank": 51441,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 552,
        "gzPhysicsRank": 29563
      },
      {
        "name": "电子信息工程",
        "zjScore": 612,
        "zjRank": 41666,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 588,
        "gzPhysicsRank": 15034
      },
      {
        "name": "数据科学与大数据技术",
        "zjScore": 605,
        "zjRank": 48836,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 582,
        "gzPhysicsRank": 17296
      },
      {
        "name": "纺织工程",
        "zjScore": 573,
        "zjRank": 86484,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 525,
        "gzPhysicsRank": 44827
      },
      {
        "name": "非织造材料与工程",
        "zjScore": 575,
        "zjRank": 83554,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 527,
        "gzPhysicsRank": 43520
      },
      {
        "name": "服装设计与工程",
        "zjScore": 568,
        "zjRank": 92338,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 522,
        "gzPhysicsRank": 46415
      },
      {
        "name": "临床医学",
        "zjScore": 604,
        "zjRank": 49777,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 584,
        "gzPhysicsRank": 16390
      },
      {
        "name": "医学影像学",
        "zjScore": 603,
        "zjRank": 50394,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 571,
        "gzPhysicsRank": 21347
      },
      {
        "name": "护理学",
        "zjScore": 572,
        "zjRank": 87846,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 534,
        "gzPhysicsRank": 39263
      },
      {
        "name": "地理信息科学",
        "zjScore": 599,
        "zjRank": 54760,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 544,
        "gzPhysicsRank": 33577
      },
      {
        "name": "工程管理",
        "zjScore": 581,
        "zjRank": 76510,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 531,
        "gzPhysicsRank": 41016
      },
      {
        "name": "交通设备与控制工程",
        "zjScore": 591,
        "zjRank": 64592,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 555,
        "gzPhysicsRank": 28615
      },
      {
        "name": "药学",
        "zjScore": 598,
        "zjRank": 56137,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 553,
        "gzPhysicsRank": 29200
      },
      {
        "name": "生物技术(中外合作办学)",
        "zjScore": 544,
        "zjRank": 122799,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 548,
        "gzPhysicsRank": 31776
      },
      {
        "name": "自动化(中外合作办学)",
        "zjScore": 578,
        "zjRank": 80191,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 587,
        "gzPhysicsRank": 15457
      }
    ]
  },
  {
    "name": "宿迁学院",
    "region": "江苏",
    "city": "宿迁",
    "type": "普通本科",
    "tags": "",
    "zj": 532,
    "zjRank": 137900,
    "gzHistory": 496,
    "gzHistoryRank": 17417,
    "gzPhysics": 459,
    "gzPhysicsRank": 96117,
    "majors": [
      {
        "name": "金融科技",
        "zjScore": 535,
        "zjRank": 133927,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 475,
        "gzPhysicsRank": 81038
      },
      {
        "name": "行政管理",
        "zjScore": 572,
        "zjRank": 87742,
        "gzHistoryScore": 502,
        "gzHistoryRank": 15687,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "财务管理",
        "zjScore": 577,
        "zjRank": 81700,
        "gzHistoryScore": 509,
        "gzHistoryRank": 14040,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "会计学",
        "zjScore": 578,
        "zjRank": 80365,
        "gzHistoryScore": 517,
        "gzHistoryRank": 12021,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "物流管理",
        "zjScore": 571,
        "zjRank": 88816,
        "gzHistoryScore": 496,
        "gzHistoryRank": 17417,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "机械设计制造及其自动化",
        "zjScore": 567,
        "zjRank": 93641,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 517,
        "gzPhysicsRank": 49630
      },
      {
        "name": "材料成型及控制工程",
        "zjScore": 549,
        "zjRank": 116482,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 485,
        "gzPhysicsRank": 72608
      },
      {
        "name": "机械电子工程",
        "zjScore": 561,
        "zjRank": 101231,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 509,
        "gzPhysicsRank": 54805
      },
      {
        "name": "智能制造工程",
        "zjScore": 555,
        "zjRank": 108802,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 504,
        "gzPhysicsRank": 58266
      },
      {
        "name": "自动化",
        "zjScore": 557,
        "zjRank": 106612,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 516,
        "gzPhysicsRank": 50061
      },
      {
        "name": "材料科学与工程",
        "zjScore": 549,
        "zjRank": 116472,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 489,
        "gzPhysicsRank": 70032
      },
      {
        "name": "测绘工程",
        "zjScore": 544,
        "zjRank": 122389,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 474,
        "gzPhysicsRank": 82391
      },
      {
        "name": "交通工程",
        "zjScore": 553,
        "zjRank": 112102,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 482,
        "gzPhysicsRank": 75350
      },
      {
        "name": "工程管理",
        "zjScore": 545,
        "zjRank": 121241,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 472,
        "gzPhysicsRank": 84525
      },
      {
        "name": "汉语言文学",
        "zjScore": 577,
        "zjRank": 81144,
        "gzHistoryScore": 520,
        "gzHistoryRank": 11300,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "英语",
        "zjScore": 572,
        "zjRank": 87988,
        "gzHistoryScore": 501,
        "gzHistoryRank": 16012,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "电子商务(与北京京东世纪贸易有限公司联合培养)",
        "zjScore": 577,
        "zjRank": 81894,
        "gzHistoryScore": 505,
        "gzHistoryRank": 14866,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "土木工程(创新班)",
        "zjScore": 532,
        "zjRank": 137900,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 459,
        "gzPhysicsRank": 96117
      }
    ]
  },
  {
    "name": "常州大学",
    "region": "江苏",
    "city": "常州",
    "type": "普通本科",
    "tags": "",
    "zj": 584,
    "zjRank": 72680,
    "gzHistory": 534,
    "gzHistoryRank": 8551,
    "gzPhysics": 520,
    "gzPhysicsRank": 47376,
    "majors": [
      {
        "name": "西班牙语",
        "zjScore": 587,
        "zjRank": 69200,
        "gzHistoryScore": 534,
        "gzHistoryRank": 8551,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "应用化学",
        "zjScore": 591,
        "zjRank": 64357,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 532,
        "gzPhysicsRank": 40614
      },
      {
        "name": "智能制造工程",
        "zjScore": 598,
        "zjRank": 55937,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 575,
        "gzPhysicsRank": 19894
      },
      {
        "name": "油气储运工程",
        "zjScore": 609,
        "zjRank": 44128,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 548,
        "gzPhysicsRank": 31940
      },
      {
        "name": "储能科学与工程",
        "zjScore": 599,
        "zjRank": 55005,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 561,
        "gzPhysicsRank": 25879
      },
      {
        "name": "环境工程",
        "zjScore": 584,
        "zjRank": 72680,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 520,
        "gzPhysicsRank": 47376
      },
      {
        "name": "人工智能",
        "zjScore": 601,
        "zjRank": 52577,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 580,
        "gzPhysicsRank": 17889
      }
    ]
  },
  {
    "name": "江苏理工学院",
    "region": "江苏",
    "city": "常州",
    "type": "普通本科",
    "tags": "",
    "zj": 546,
    "zjRank": 120244,
    "gzHistory": 526,
    "gzHistoryRank": 10195,
    "gzPhysics": 481,
    "gzPhysicsRank": 76070,
    "majors": [
      {
        "name": "机械设计制造及其自动化",
        "zjScore": 575,
        "zjRank": 83735,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 545,
        "gzPhysicsRank": 33029
      },
      {
        "name": "机械电子工程",
        "zjScore": 574,
        "zjRank": 84818,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 542,
        "gzPhysicsRank": 34816
      },
      {
        "name": "过程装备与控制工程",
        "zjScore": 558,
        "zjRank": 105283,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 515,
        "gzPhysicsRank": 50712
      },
      {
        "name": "机器人工程",
        "zjScore": 579,
        "zjRank": 79142,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 538,
        "gzPhysicsRank": 36787
      },
      {
        "name": "工业设计",
        "zjScore": 563,
        "zjRank": 98478,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 513,
        "gzPhysicsRank": 52010
      },
      {
        "name": "电子信息工程",
        "zjScore": 583,
        "zjRank": 74391,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 545,
        "gzPhysicsRank": 33430
      },
      {
        "name": "通信工程",
        "zjScore": 580,
        "zjRank": 77594,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 534,
        "gzPhysicsRank": 39020
      },
      {
        "name": "电气工程及其自动化",
        "zjScore": 586,
        "zjRank": 70095,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 556,
        "gzPhysicsRank": 28121
      },
      {
        "name": "自动化",
        "zjScore": 583,
        "zjRank": 73592,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 545,
        "gzPhysicsRank": 33046
      },
      {
        "name": "计算机科学与技术",
        "zjScore": 586,
        "zjRank": 70821,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 552,
        "gzPhysicsRank": 29821
      },
      {
        "name": "软件工程",
        "zjScore": 580,
        "zjRank": 77472,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 544,
        "gzPhysicsRank": 33692
      },
      {
        "name": "数据科学与大数据技术",
        "zjScore": 574,
        "zjRank": 84681,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 536,
        "gzPhysicsRank": 38282
      },
      {
        "name": "数字媒体技术",
        "zjScore": 575,
        "zjRank": 84003,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 537,
        "gzPhysicsRank": 37509
      },
      {
        "name": "应用化学",
        "zjScore": 570,
        "zjRank": 90040,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 503,
        "gzPhysicsRank": 59357
      },
      {
        "name": "化学工程与工艺",
        "zjScore": 554,
        "zjRank": 109800,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 512,
        "gzPhysicsRank": 52936
      },
      {
        "name": "储能科学与工程",
        "zjScore": 574,
        "zjRank": 84660,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 529,
        "gzPhysicsRank": 42122
      },
      {
        "name": "功能材料",
        "zjScore": 549,
        "zjRank": 116111,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 490,
        "gzPhysicsRank": 68465
      },
      {
        "name": "环境工程",
        "zjScore": 547,
        "zjRank": 118583,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 491,
        "gzPhysicsRank": 67799
      },
      {
        "name": "资源循环科学与工程",
        "zjScore": 547,
        "zjRank": 119223,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 481,
        "gzPhysicsRank": 76070
      },
      {
        "name": "新能源科学与工程",
        "zjScore": 573,
        "zjRank": 85906,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 536,
        "gzPhysicsRank": 38089
      },
      {
        "name": "汽车服务工程",
        "zjScore": 546,
        "zjRank": 120244,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 501,
        "gzPhysicsRank": 60505
      },
      {
        "name": "车辆工程",
        "zjScore": 567,
        "zjRank": 93571,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 530,
        "gzPhysicsRank": 41280
      },
      {
        "name": "智能车辆工程",
        "zjScore": 568,
        "zjRank": 92910,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 526,
        "gzPhysicsRank": 43728
      },
      {
        "name": "材料成型及控制工程",
        "zjScore": 557,
        "zjRank": 106334,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 514,
        "gzPhysicsRank": 51434
      },
      {
        "name": "金属材料工程",
        "zjScore": 550,
        "zjRank": 114880,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 500,
        "gzPhysicsRank": 61379
      },
      {
        "name": "增材制造工程",
        "zjScore": 553,
        "zjRank": 111125,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 496,
        "gzPhysicsRank": 63920
      },
      {
        "name": "会计学",
        "zjScore": 600,
        "zjRank": 54472,
        "gzHistoryScore": 526,
        "gzHistoryRank": 10195,
        "gzPhysicsScore": 522,
        "gzPhysicsRank": 46439
      },
      {
        "name": "人工智能",
        "zjScore": 578,
        "zjRank": 80114,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 538,
        "gzPhysicsRank": 37054
      },
      {
        "name": "机械设计制造及其自动化(中外合作办学)",
        "zjScore": 555,
        "zjRank": 108935,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 545,
        "gzPhysicsRank": 33029
      }
    ]
  },
  {
    "name": "徐州医科大学",
    "region": "江苏",
    "city": "徐州",
    "type": "普通本科",
    "tags": "",
    "zj": 581,
    "zjRank": 77168,
    "gzHistory": null,
    "gzHistoryRank": null,
    "gzPhysics": 519,
    "gzPhysicsRank": 48576,
    "majors": [
      {
        "name": "麻醉学",
        "zjScore": 623,
        "zjRank": 30778,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 602,
        "gzPhysicsRank": 10740
      },
      {
        "name": "临床医学",
        "zjScore": 613,
        "zjRank": 39810,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 593,
        "gzPhysicsRank": 13368
      },
      {
        "name": "口腔医学",
        "zjScore": 609,
        "zjRank": 44132,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 590,
        "gzPhysicsRank": 14450
      },
      {
        "name": "预防医学",
        "zjScore": 581,
        "zjRank": 77168,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 519,
        "gzPhysicsRank": 48576
      },
      {
        "name": "医学影像学",
        "zjScore": 612,
        "zjRank": 40899,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 589,
        "gzPhysicsRank": 14842
      }
    ]
  },
  {
    "name": "徐州工程学院",
    "region": "江苏",
    "city": "徐州",
    "type": "普通本科",
    "tags": "",
    "zj": 536,
    "zjRank": 133240,
    "gzHistory": 493,
    "gzHistoryRank": 18408,
    "gzPhysics": 464,
    "gzPhysicsRank": 91115,
    "majors": [
      {
        "name": "会计学",
        "zjScore": 581,
        "zjRank": 76850,
        "gzHistoryScore": 526,
        "gzHistoryRank": 10075,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "汉语言文学",
        "zjScore": 582,
        "zjRank": 75291,
        "gzHistoryScore": 518,
        "gzHistoryRank": 11928,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "国际经济与贸易",
        "zjScore": 572,
        "zjRank": 88236,
        "gzHistoryScore": 493,
        "gzHistoryRank": 18408,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "市场营销",
        "zjScore": 569,
        "zjRank": 91087,
        "gzHistoryScore": 496,
        "gzHistoryRank": 17558,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "电子商务",
        "zjScore": 570,
        "zjRank": 90474,
        "gzHistoryScore": 494,
        "gzHistoryRank": 18059,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "土木工程",
        "zjScore": 536,
        "zjRank": 133240,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 464,
        "gzPhysicsRank": 91115
      },
      {
        "name": "机械设计制造及其自动化",
        "zjScore": 561,
        "zjRank": 101705,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 528,
        "gzPhysicsRank": 42932
      },
      {
        "name": "物流工程",
        "zjScore": 547,
        "zjRank": 119067,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 489,
        "gzPhysicsRank": 69949
      }
    ]
  },
  {
    "name": "江苏师范大学",
    "region": "江苏",
    "city": "徐州",
    "type": "普通本科",
    "tags": "",
    "zj": 567,
    "zjRank": 93866,
    "gzHistory": 557,
    "gzHistoryRank": 5240,
    "gzPhysics": 522,
    "gzPhysicsRank": 46207,
    "majors": [
      {
        "name": "教育技术学(师范)",
        "zjScore": 584,
        "zjRank": 73085,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 524,
        "gzPhysicsRank": 45343
      },
      {
        "name": "汉语国际教育(师范)",
        "zjScore": 616,
        "zjRank": 37443,
        "gzHistoryScore": 557,
        "gzHistoryRank": 5240,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "历史学(师范)",
        "zjScore": 614,
        "zjRank": 39753,
        "gzHistoryScore": 557,
        "gzHistoryRank": 5204,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "数学与应用数学(师范)",
        "zjScore": 616,
        "zjRank": 37220,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 579,
        "gzPhysicsRank": 18454
      },
      {
        "name": "化学(师范)",
        "zjScore": 595,
        "zjRank": 59689,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 555,
        "gzPhysicsRank": 28257
      },
      {
        "name": "生物科学(师范)",
        "zjScore": 588,
        "zjRank": 68621,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 537,
        "gzPhysicsRank": 37569
      },
      {
        "name": "机械设计制造及其自动化",
        "zjScore": 604,
        "zjRank": 49449,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 557,
        "gzPhysicsRank": 27374
      },
      {
        "name": "金融工程(中外合作办学)",
        "zjScore": 568,
        "zjRank": 92264,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 522,
        "gzPhysicsRank": 46207
      },
      {
        "name": "机械设计制造及其自动化(中外合作办学)",
        "zjScore": 577,
        "zjRank": 81255,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 557,
        "gzPhysicsRank": 27374
      },
      {
        "name": "电子信息工程(中外合作办学)",
        "zjScore": 567,
        "zjRank": 93866,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 559,
        "gzPhysicsRank": 26608
      }
    ]
  },
  {
    "name": "扬州大学",
    "region": "江苏",
    "city": "扬州",
    "type": "普通本科",
    "tags": "",
    "zj": 593,
    "zjRank": 62364,
    "gzHistory": 552,
    "gzHistoryRank": 5896,
    "gzPhysics": 519,
    "gzPhysicsRank": 48429,
    "majors": [
      {
        "name": "数学与应用数学(师范)",
        "zjScore": 614,
        "zjRank": 39448,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 570,
        "gzPhysicsRank": 21877
      },
      {
        "name": "物理学(含师范)",
        "zjScore": 612,
        "zjRank": 41472,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 568,
        "gzPhysicsRank": 22781
      },
      {
        "name": "微电子科学与工程",
        "zjScore": 622,
        "zjRank": 31935,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 590,
        "gzPhysicsRank": 14394
      },
      {
        "name": "电子信息工程",
        "zjScore": 626,
        "zjRank": 28296,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 594,
        "gzPhysicsRank": 13125
      },
      {
        "name": "交通工程",
        "zjScore": 599,
        "zjRank": 55312,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 557,
        "gzPhysicsRank": 27411
      },
      {
        "name": "工程管理",
        "zjScore": 602,
        "zjRank": 51543,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 531,
        "gzPhysicsRank": 40783
      },
      {
        "name": "电气工程及其自动化",
        "zjScore": 626,
        "zjRank": 28475,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 599,
        "gzPhysicsRank": 11713
      },
      {
        "name": "环境工程",
        "zjScore": 599,
        "zjRank": 55239,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 533,
        "gzPhysicsRank": 39639
      },
      {
        "name": "给排水科学与工程",
        "zjScore": 596,
        "zjRank": 58790,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 532,
        "gzPhysicsRank": 40475
      },
      {
        "name": "动物医学",
        "zjScore": 619,
        "zjRank": 34447,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 582,
        "gzPhysicsRank": 17287
      },
      {
        "name": "生物技术",
        "zjScore": 609,
        "zjRank": 44224,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 544,
        "gzPhysicsRank": 33864
      },
      {
        "name": "经济学",
        "zjScore": 621,
        "zjRank": 33037,
        "gzHistoryScore": 562,
        "gzHistoryRank": 4603,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "汉语言文学(师范)",
        "zjScore": 635,
        "zjRank": 21901,
        "gzHistoryScore": 584,
        "gzHistoryRank": 2596,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "历史学(师范)",
        "zjScore": 630,
        "zjRank": 25058,
        "gzHistoryScore": 568,
        "gzHistoryRank": 4006,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "法学",
        "zjScore": 634,
        "zjRank": 22406,
        "gzHistoryScore": 582,
        "gzHistoryRank": 2720,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "机械设计制造及其自动化",
        "zjScore": 620,
        "zjRank": 33247,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 590,
        "gzPhysicsRank": 14625
      },
      {
        "name": "车辆工程",
        "zjScore": 618,
        "zjRank": 35134,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 579,
        "gzPhysicsRank": 18261
      },
      {
        "name": "土木工程",
        "zjScore": 593,
        "zjRank": 62364,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 519,
        "gzPhysicsRank": 48429
      },
      {
        "name": "临床医学",
        "zjScore": 619,
        "zjRank": 34243,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 581,
        "gzPhysicsRank": 17633
      },
      {
        "name": "水利水电工程",
        "zjScore": 614,
        "zjRank": 39350,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 570,
        "gzPhysicsRank": 21958
      },
      {
        "name": "农业智能装备工程",
        "zjScore": 605,
        "zjRank": 48325,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 561,
        "gzPhysicsRank": 25753
      },
      {
        "name": "智慧水利",
        "zjScore": 596,
        "zjRank": 58242,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 554,
        "gzPhysicsRank": 28658
      },
      {
        "name": "传播学",
        "zjScore": 629,
        "zjRank": 26433,
        "gzHistoryScore": 552,
        "gzHistoryRank": 5896,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      }
    ]
  },
  {
    "name": "无锡学院",
    "region": "江苏",
    "city": "无锡",
    "type": "普通本科",
    "tags": "",
    "zj": 563,
    "zjRank": 98472,
    "gzHistory": 536,
    "gzHistoryRank": 8271,
    "gzPhysics": 508,
    "gzPhysicsRank": 55899,
    "majors": [
      {
        "name": "物联网工程",
        "zjScore": 580,
        "zjRank": 77352,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 556,
        "gzPhysicsRank": 27831
      },
      {
        "name": "计算机科学与技术",
        "zjScore": 579,
        "zjRank": 79020,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 551,
        "gzPhysicsRank": 30190
      },
      {
        "name": "电子信息工程",
        "zjScore": 575,
        "zjRank": 83988,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 558,
        "gzPhysicsRank": 27236
      },
      {
        "name": "电子科学与技术",
        "zjScore": 574,
        "zjRank": 84677,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 549,
        "gzPhysicsRank": 31447
      },
      {
        "name": "自动化",
        "zjScore": 575,
        "zjRank": 83459,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 551,
        "gzPhysicsRank": 30128
      },
      {
        "name": "电气工程及其自动化",
        "zjScore": 581,
        "zjRank": 76119,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 569,
        "gzPhysicsRank": 22168
      },
      {
        "name": "机械电子工程",
        "zjScore": 574,
        "zjRank": 84680,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 543,
        "gzPhysicsRank": 34157
      },
      {
        "name": "储能科学与工程",
        "zjScore": 565,
        "zjRank": 96351,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 535,
        "gzPhysicsRank": 38682
      },
      {
        "name": "轨道交通信号与控制",
        "zjScore": 569,
        "zjRank": 90977,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 533,
        "gzPhysicsRank": 39532
      },
      {
        "name": "交通运输",
        "zjScore": 566,
        "zjRank": 94907,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 523,
        "gzPhysicsRank": 45926
      },
      {
        "name": "大气科学",
        "zjScore": 570,
        "zjRank": 90018,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 523,
        "gzPhysicsRank": 46011
      },
      {
        "name": "金融工程",
        "zjScore": 568,
        "zjRank": 92435,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 508,
        "gzPhysicsRank": 55899
      },
      {
        "name": "会计学",
        "zjScore": 594,
        "zjRank": 61499,
        "gzHistoryScore": 536,
        "gzHistoryRank": 8271,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "数字经济",
        "zjScore": 563,
        "zjRank": 98472,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 514,
        "gzPhysicsRank": 51727
      }
    ]
  },
  {
    "name": "淮阴师范学院",
    "region": "江苏",
    "city": "淮安",
    "type": "普通本科",
    "tags": "",
    "zj": 512,
    "zjRank": 162791,
    "gzHistory": 488,
    "gzHistoryRank": 19811,
    "gzPhysics": 479,
    "gzPhysicsRank": 78038,
    "majors": [
      {
        "name": "广告学",
        "zjScore": 569,
        "zjRank": 91558,
        "gzHistoryScore": 492,
        "gzHistoryRank": 18824,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "广播电视编导",
        "zjScore": 567,
        "zjRank": 93726,
        "gzHistoryScore": 488,
        "gzHistoryRank": 19811,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "数字经济",
        "zjScore": 512,
        "zjRank": 162791,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 479,
        "gzPhysicsRank": 78038
      }
    ]
  },
  {
    "name": "盐城工学院",
    "region": "江苏",
    "city": "盐城",
    "type": "普通本科",
    "tags": "",
    "zj": 538,
    "zjRank": 130510,
    "gzHistory": null,
    "gzHistoryRank": null,
    "gzPhysics": 480,
    "gzPhysicsRank": 77216,
    "majors": [
      {
        "name": "化学工程与工艺",
        "zjScore": 543,
        "zjRank": 124003,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 492,
        "gzPhysicsRank": 67199
      },
      {
        "name": "应用化学",
        "zjScore": 538,
        "zjRank": 130510,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 480,
        "gzPhysicsRank": 77216
      },
      {
        "name": "制药工程",
        "zjScore": 542,
        "zjRank": 125551,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 489,
        "gzPhysicsRank": 69933
      }
    ]
  },
  {
    "name": "盐城师范学院",
    "region": "江苏",
    "city": "盐城",
    "type": "普通本科",
    "tags": "",
    "zj": 546,
    "zjRank": 120352,
    "gzHistory": null,
    "gzHistoryRank": null,
    "gzPhysics": 469,
    "gzPhysicsRank": 86950,
    "majors": [
      {
        "name": "数学与应用数学(师范)",
        "zjScore": 546,
        "zjRank": 120352,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 503,
        "gzPhysicsRank": 59517
      },
      {
        "name": "电子商务",
        "zjScore": 568,
        "zjRank": 92710,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 469,
        "gzPhysicsRank": 86950
      }
    ]
  },
  {
    "name": "苏州科技大学",
    "region": "江苏",
    "city": "苏州",
    "type": "普通本科",
    "tags": "",
    "zj": 555,
    "zjRank": 109242,
    "gzHistory": 523,
    "gzHistoryRank": 10813,
    "gzPhysics": 498,
    "gzPhysicsRank": 62912,
    "majors": [
      {
        "name": "建筑学",
        "zjScore": 599,
        "zjRank": 55336,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 518,
        "gzPhysicsRank": 48779
      },
      {
        "name": "风景园林",
        "zjScore": 594,
        "zjRank": 61579,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 505,
        "gzPhysicsRank": 57892
      },
      {
        "name": "给排水科学与工程",
        "zjScore": 591,
        "zjRank": 64219,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 520,
        "gzPhysicsRank": 47486
      },
      {
        "name": "建筑环境与能源应用工程",
        "zjScore": 593,
        "zjRank": 61724,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 531,
        "gzPhysicsRank": 41199
      },
      {
        "name": "工程力学",
        "zjScore": 593,
        "zjRank": 62813,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 540,
        "gzPhysicsRank": 35628
      },
      {
        "name": "智能建造",
        "zjScore": 596,
        "zjRank": 58312,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 567,
        "gzPhysicsRank": 23019
      },
      {
        "name": "通信工程",
        "zjScore": 609,
        "zjRank": 44684,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 576,
        "gzPhysicsRank": 19271
      },
      {
        "name": "区块链工程",
        "zjScore": 599,
        "zjRank": 54845,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 559,
        "gzPhysicsRank": 26721
      },
      {
        "name": "物流管理",
        "zjScore": 602,
        "zjRank": 51490,
        "gzHistoryScore": 523,
        "gzHistoryRank": 10813,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "金融工程",
        "zjScore": 590,
        "zjRank": 65731,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 526,
        "gzPhysicsRank": 43819
      },
      {
        "name": "汉语言文学",
        "zjScore": 608,
        "zjRank": 45417,
        "gzHistoryScore": 559,
        "gzHistoryRank": 4980,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "信息与计算科学",
        "zjScore": 614,
        "zjRank": 39476,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 556,
        "gzPhysicsRank": 27799
      },
      {
        "name": "微电子科学与工程",
        "zjScore": 612,
        "zjRank": 41656,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 575,
        "gzPhysicsRank": 19765
      },
      {
        "name": "生物工程",
        "zjScore": 577,
        "zjRank": 81304,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 530,
        "gzPhysicsRank": 41494
      },
      {
        "name": "功能材料",
        "zjScore": 596,
        "zjRank": 58528,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 538,
        "gzPhysicsRank": 36749
      },
      {
        "name": "地理信息科学",
        "zjScore": 603,
        "zjRank": 51391,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 542,
        "gzPhysicsRank": 34780
      },
      {
        "name": "测绘工程",
        "zjScore": 583,
        "zjRank": 73848,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 534,
        "gzPhysicsRank": 39084
      },
      {
        "name": "物流管理(中外合作办学)",
        "zjScore": 576,
        "zjRank": 83211,
        "gzHistoryScore": 523,
        "gzHistoryRank": 10813,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "工程管理(中外合作办学)",
        "zjScore": 559,
        "zjRank": 104599,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 526,
        "gzPhysicsRank": 44080
      },
      {
        "name": "土木工程(中外合作办学)",
        "zjScore": 555,
        "zjRank": 109242,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 498,
        "gzPhysicsRank": 62912
      },
      {
        "name": "机械设计制造及其自动化(中外合作办学)",
        "zjScore": 586,
        "zjRank": 70075,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 575,
        "gzPhysicsRank": 19891
      }
    ]
  },
  {
    "name": "江苏海洋大学",
    "region": "江苏",
    "city": "连云港",
    "type": "普通本科",
    "tags": "",
    "zj": 550,
    "zjRank": 115232,
    "gzHistory": 508,
    "gzHistoryRank": 14265,
    "gzPhysics": 496,
    "gzPhysicsRank": 64205,
    "majors": [
      {
        "name": "海洋资源与环境",
        "zjScore": 567,
        "zjRank": 93546,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 512,
        "gzPhysicsRank": 52684
      },
      {
        "name": "水产养殖学",
        "zjScore": 558,
        "zjRank": 105558,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 496,
        "gzPhysicsRank": 64205
      },
      {
        "name": "测绘工程",
        "zjScore": 565,
        "zjRank": 95884,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 508,
        "gzPhysicsRank": 55407
      },
      {
        "name": "海洋技术",
        "zjScore": 571,
        "zjRank": 89140,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 512,
        "gzPhysicsRank": 52619
      },
      {
        "name": "海洋资源开发技术",
        "zjScore": 564,
        "zjRank": 97161,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 515,
        "gzPhysicsRank": 50952
      },
      {
        "name": "港口航道与海岸工程",
        "zjScore": 567,
        "zjRank": 93906,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 510,
        "gzPhysicsRank": 54366
      },
      {
        "name": "土木、水利与海洋工程",
        "zjScore": 573,
        "zjRank": 85832,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 496,
        "gzPhysicsRank": 64358
      },
      {
        "name": "海洋信息工程",
        "zjScore": 578,
        "zjRank": 80037,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 519,
        "gzPhysicsRank": 48569
      },
      {
        "name": "安全工程",
        "zjScore": 566,
        "zjRank": 94882,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 507,
        "gzPhysicsRank": 56462
      },
      {
        "name": "高分子材料与工程",
        "zjScore": 575,
        "zjRank": 84129,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 520,
        "gzPhysicsRank": 47716
      },
      {
        "name": "化学工程与工艺",
        "zjScore": 575,
        "zjRank": 83462,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 514,
        "gzPhysicsRank": 51761
      },
      {
        "name": "环境工程",
        "zjScore": 550,
        "zjRank": 115232,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 496,
        "gzPhysicsRank": 64507
      },
      {
        "name": "药物制剂",
        "zjScore": 569,
        "zjRank": 91501,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 501,
        "gzPhysicsRank": 60398
      },
      {
        "name": "储能科学与工程",
        "zjScore": 578,
        "zjRank": 80174,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 542,
        "gzPhysicsRank": 34883
      },
      {
        "name": "工商管理",
        "zjScore": 590,
        "zjRank": 66268,
        "gzHistoryScore": 517,
        "gzHistoryRank": 12129,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "物流管理",
        "zjScore": 582,
        "zjRank": 75811,
        "gzHistoryScore": 510,
        "gzHistoryRank": 13728,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "新闻学",
        "zjScore": 582,
        "zjRank": 75674,
        "gzHistoryScore": 516,
        "gzHistoryRank": 12313,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "日语",
        "zjScore": 579,
        "zjRank": 79430,
        "gzHistoryScore": 508,
        "gzHistoryRank": 14265,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "英语",
        "zjScore": 583,
        "zjRank": 74713,
        "gzHistoryScore": 518,
        "gzHistoryRank": 11732,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      }
    ]
  },
  {
    "name": "江苏大学",
    "region": "江苏",
    "city": "镇江",
    "type": "普通本科",
    "tags": "",
    "zj": 599,
    "zjRank": 54868,
    "gzHistory": 550,
    "gzHistoryRank": 6122,
    "gzPhysics": 554,
    "gzPhysicsRank": 28746,
    "majors": [
      {
        "name": "法学",
        "zjScore": 633,
        "zjRank": 22833,
        "gzHistoryScore": 589,
        "gzHistoryRank": 2207,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "工商管理",
        "zjScore": 615,
        "zjRank": 38644,
        "gzHistoryScore": 568,
        "gzHistoryRank": 3986,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "工商管理(双学士学位复合型人才培养项目)",
        "zjScore": 620,
        "zjRank": 33807,
        "gzHistoryScore": 568,
        "gzHistoryRank": 3986,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "公共事业管理",
        "zjScore": 609,
        "zjRank": 44015,
        "gzHistoryScore": 550,
        "gzHistoryRank": 6122,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "国际经济与贸易",
        "zjScore": 623,
        "zjRank": 30813,
        "gzHistoryScore": 561,
        "gzHistoryRank": 4803,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "会计学",
        "zjScore": 631,
        "zjRank": 24870,
        "gzHistoryScore": 590,
        "gzHistoryRank": 2180,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "金融学",
        "zjScore": 629,
        "zjRank": 26283,
        "gzHistoryScore": 567,
        "gzHistoryRank": 4114,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "人力资源管理",
        "zjScore": 605,
        "zjRank": 48178,
        "gzHistoryScore": 561,
        "gzHistoryRank": 4758,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "英语",
        "zjScore": 611,
        "zjRank": 42735,
        "gzHistoryScore": 575,
        "gzHistoryRank": 3306,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "知识产权",
        "zjScore": 631,
        "zjRank": 24536,
        "gzHistoryScore": 581,
        "gzHistoryRank": 2809,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "材料成型及控制工程",
        "zjScore": 613,
        "zjRank": 40279,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 572,
        "gzPhysicsRank": 21058
      },
      {
        "name": "材料类",
        "zjScore": 610,
        "zjRank": 43111,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 572,
        "gzPhysicsRank": 21011
      },
      {
        "name": "测控技术与仪器",
        "zjScore": 621,
        "zjRank": 32465,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 584,
        "gzPhysicsRank": 16513
      },
      {
        "name": "车辆工程",
        "zjScore": 620,
        "zjRank": 33488,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 595,
        "gzPhysicsRank": 12742
      },
      {
        "name": "化学工程与工艺",
        "zjScore": 607,
        "zjRank": 45993,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 560,
        "gzPhysicsRank": 26004
      },
      {
        "name": "化学类",
        "zjScore": 604,
        "zjRank": 50075,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 555,
        "gzPhysicsRank": 28225
      },
      {
        "name": "机械电子工程",
        "zjScore": 626,
        "zjRank": 28505,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 594,
        "gzPhysicsRank": 13164
      },
      {
        "name": "机械设计制造及其自动化",
        "zjScore": 624,
        "zjRank": 30504,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 594,
        "gzPhysicsRank": 12988
      },
      {
        "name": "计算机科学与技术",
        "zjScore": 640,
        "zjRank": 18275,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 606,
        "gzPhysicsRank": 9487
      },
      {
        "name": "智慧交通",
        "zjScore": 605,
        "zjRank": 48771,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 568,
        "gzPhysicsRank": 22567
      },
      {
        "name": "交通运输",
        "zjScore": 614,
        "zjRank": 39591,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 577,
        "gzPhysicsRank": 19151
      },
      {
        "name": "临床医学",
        "zjScore": 619,
        "zjRank": 34353,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 593,
        "gzPhysicsRank": 13436
      },
      {
        "name": "能源与动力工程",
        "zjScore": 619,
        "zjRank": 34371,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 591,
        "gzPhysicsRank": 14238
      },
      {
        "name": "农业机械化及其自动化",
        "zjScore": 611,
        "zjRank": 41961,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 584,
        "gzPhysicsRank": 16701
      },
      {
        "name": "农业智能装备工程",
        "zjScore": 613,
        "zjRank": 40007,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 569,
        "gzPhysicsRank": 22329
      },
      {
        "name": "软件工程",
        "zjScore": 630,
        "zjRank": 25069,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 601,
        "gzPhysicsRank": 11105
      },
      {
        "name": "食品科学与工程类",
        "zjScore": 605,
        "zjRank": 48363,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 554,
        "gzPhysicsRank": 28746
      },
      {
        "name": "数据计算及应用",
        "zjScore": 625,
        "zjRank": 29128,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 585,
        "gzPhysicsRank": 16165
      },
      {
        "name": "数学与应用数学",
        "zjScore": 618,
        "zjRank": 35141,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 578,
        "gzPhysicsRank": 18622
      },
      {
        "name": "通信工程",
        "zjScore": 623,
        "zjRank": 30862,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 596,
        "gzPhysicsRank": 12610
      },
      {
        "name": "微电子科学与工程",
        "zjScore": 622,
        "zjRank": 31675,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 591,
        "gzPhysicsRank": 14306
      },
      {
        "name": "物理学(师范)",
        "zjScore": 605,
        "zjRank": 48487,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 569,
        "gzPhysicsRank": 22130
      },
      {
        "name": "新能源科学与工程",
        "zjScore": 620,
        "zjRank": 33780,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 597,
        "gzPhysicsRank": 12349
      },
      {
        "name": "新能源汽车工程",
        "zjScore": 625,
        "zjRank": 29075,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 590,
        "gzPhysicsRank": 14489
      },
      {
        "name": "信息安全",
        "zjScore": 631,
        "zjRank": 24448,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 590,
        "gzPhysicsRank": 14330
      },
      {
        "name": "药学类",
        "zjScore": 618,
        "zjRank": 35273,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 557,
        "gzPhysicsRank": 27416
      },
      {
        "name": "医学检验技术",
        "zjScore": 599,
        "zjRank": 54868,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 561,
        "gzPhysicsRank": 25645
      },
      {
        "name": "医学影像学",
        "zjScore": 608,
        "zjRank": 45390,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 578,
        "gzPhysicsRank": 18748
      },
      {
        "name": "智能建造",
        "zjScore": 613,
        "zjRank": 39807,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 571,
        "gzPhysicsRank": 21526
      },
      {
        "name": "智能科学与技术",
        "zjScore": 621,
        "zjRank": 32372,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 587,
        "gzPhysicsRank": 15316
      },
      {
        "name": "智能制造工程",
        "zjScore": 621,
        "zjRank": 32445,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 588,
        "gzPhysicsRank": 15273
      },
      {
        "name": "自动化",
        "zjScore": 626,
        "zjRank": 28237,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 603,
        "gzPhysicsRank": 10402
      },
      {
        "name": "信息管理与信息系统",
        "zjScore": 616,
        "zjRank": 37083,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 578,
        "gzPhysicsRank": 18539
      }
    ]
  },
  {
    "name": "江苏科技大学",
    "region": "江苏",
    "city": "镇江",
    "type": "普通本科",
    "tags": "",
    "zj": 557,
    "zjRank": 106204,
    "gzHistory": 535,
    "gzHistoryRank": 8506,
    "gzPhysics": 502,
    "gzPhysicsRank": 59767,
    "majors": [
      {
        "name": "船舶与海洋工程",
        "zjScore": 601,
        "zjRank": 52820,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 580,
        "gzPhysicsRank": 18042
      },
      {
        "name": "海洋工程与技术",
        "zjScore": 595,
        "zjRank": 59676,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 574,
        "gzPhysicsRank": 20365
      },
      {
        "name": "机械类",
        "zjScore": 606,
        "zjRank": 47810,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 573,
        "gzPhysicsRank": 20593
      },
      {
        "name": "管理科学与工程类",
        "zjScore": 587,
        "zjRank": 69696,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 545,
        "gzPhysicsRank": 33291
      },
      {
        "name": "工业工程",
        "zjScore": 590,
        "zjRank": 65686,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 551,
        "gzPhysicsRank": 30157
      },
      {
        "name": "金融工程",
        "zjScore": 585,
        "zjRank": 72085,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 530,
        "gzPhysicsRank": 41438
      },
      {
        "name": "应用物理学",
        "zjScore": 585,
        "zjRank": 71309,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 558,
        "gzPhysicsRank": 26971
      },
      {
        "name": "材料成型及控制工程",
        "zjScore": 598,
        "zjRank": 56419,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 556,
        "gzPhysicsRank": 28112
      },
      {
        "name": "计算机科学与技术",
        "zjScore": 607,
        "zjRank": 46046,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 581,
        "gzPhysicsRank": 17660
      },
      {
        "name": "信息安全",
        "zjScore": 606,
        "zjRank": 47207,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 576,
        "gzPhysicsRank": 19323
      },
      {
        "name": "建筑环境与能源应用工程",
        "zjScore": 574,
        "zjRank": 84991,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 530,
        "gzPhysicsRank": 41565
      },
      {
        "name": "工程管理",
        "zjScore": 581,
        "zjRank": 76235,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 523,
        "gzPhysicsRank": 45452
      },
      {
        "name": "英语",
        "zjScore": 595,
        "zjRank": 60162,
        "gzHistoryScore": 535,
        "gzHistoryRank": 8506,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "公共事业管理",
        "zjScore": 592,
        "zjRank": 63616,
        "gzHistoryScore": 535,
        "gzHistoryRank": 8455,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "生物工程",
        "zjScore": 573,
        "zjRank": 86427,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 542,
        "gzPhysicsRank": 34646
      },
      {
        "name": "蚕学",
        "zjScore": 557,
        "zjRank": 106204,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 502,
        "gzPhysicsRank": 59767
      },
      {
        "name": "环境工程",
        "zjScore": 573,
        "zjRank": 85805,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 534,
        "gzPhysicsRank": 39285
      },
      {
        "name": "应用化学",
        "zjScore": 592,
        "zjRank": 63349,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 552,
        "gzPhysicsRank": 29997
      },
      {
        "name": "粮食工程",
        "zjScore": 571,
        "zjRank": 88550,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 515,
        "gzPhysicsRank": 50623
      },
      {
        "name": "食品科学与工程类",
        "zjScore": 577,
        "zjRank": 81455,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 545,
        "gzPhysicsRank": 33087
      },
      {
        "name": "光电信息科学与工程(中外合作办学)",
        "zjScore": 586,
        "zjRank": 70518,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 574,
        "gzPhysicsRank": 20223
      }
    ]
  },
  {
    "name": "西交利物浦大学",
    "region": "江苏",
    "city": "苏州",
    "type": "中外合作",
    "tags": "中外合作",
    "zj": 607,
    "zjRank": 46284,
    "gzHistory": 505,
    "gzHistoryRank": 15102,
    "gzPhysics": 503,
    "gzPhysicsRank": 59324,
    "majors": [
      {
        "name": "工商管理类(中外合作办学)",
        "zjScore": 610,
        "zjRank": 43485,
        "gzHistoryScore": 505,
        "gzHistoryRank": 15102,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "金融学类(中外合作办学)",
        "zjScore": 607,
        "zjRank": 46284,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 504,
        "gzPhysicsRank": 58703
      },
      {
        "name": "电子信息类(中外合作办学)",
        "zjScore": 608,
        "zjRank": 45987,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 503,
        "gzPhysicsRank": 59324
      }
    ]
  },
  {
    "name": "南京工业职业技术大学",
    "region": "江苏",
    "city": "南京",
    "type": "职业本科",
    "tags": "职业本科",
    "zj": 555,
    "zjRank": 109365,
    "gzHistory": null,
    "gzHistoryRank": null,
    "gzPhysics": 471,
    "gzPhysicsRank": 85418,
    "majors": [
      {
        "name": "智能体工程技术",
        "zjScore": 583,
        "zjRank": 74162,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 494,
        "gzPhysicsRank": 65538
      },
      {
        "name": "建设工程管理",
        "zjScore": 555,
        "zjRank": 109365,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 471,
        "gzPhysicsRank": 85418
      }
    ]
  },
  {
    "name": "南京师范大学中北学院",
    "region": "江苏",
    "city": "丹阳",
    "type": "民办",
    "tags": "民办",
    "zj": 520,
    "zjRank": 153563,
    "gzHistory": 487,
    "gzHistoryRank": 20258,
    "gzPhysics": 432,
    "gzPhysicsRank": 123005,
    "majors": [
      {
        "name": "汉语言文学",
        "zjScore": 570,
        "zjRank": 90869,
        "gzHistoryScore": 487,
        "gzHistoryRank": 20258,
        "gzPhysicsScore": 466,
        "gzPhysicsRank": 89332
      },
      {
        "name": "法学",
        "zjScore": 578,
        "zjRank": 80745,
        "gzHistoryScore": 498,
        "gzHistoryRank": 16929,
        "gzPhysicsScore": 456,
        "gzPhysicsRank": 99401
      },
      {
        "name": "电气工程及其自动化",
        "zjScore": 525,
        "zjRank": 146973,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 441,
        "gzPhysicsRank": 113971
      },
      {
        "name": "眼视光学",
        "zjScore": 520,
        "zjRank": 153563,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 432,
        "gzPhysicsRank": 123005
      }
    ]
  },
  {
    "name": "三江学院",
    "region": "江苏",
    "city": "南京",
    "type": "民办",
    "tags": "民办",
    "zj": 509,
    "zjRank": 166589,
    "gzHistory": 440,
    "gzHistoryRank": 37441,
    "gzPhysics": 397,
    "gzPhysicsRank": 154793,
    "majors": [
      {
        "name": "英语",
        "zjScore": 547,
        "zjRank": 119372,
        "gzHistoryScore": 465,
        "gzHistoryRank": 27712,
        "gzPhysicsScore": 403,
        "gzPhysicsRank": 150024
      },
      {
        "name": "新闻学",
        "zjScore": 550,
        "zjRank": 116050,
        "gzHistoryScore": 441,
        "gzHistoryRank": 37063,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "供应链管理",
        "zjScore": 543,
        "zjRank": 124421,
        "gzHistoryScore": 455,
        "gzHistoryRank": 31666,
        "gzPhysicsScore": 407,
        "gzPhysicsRank": 146206
      },
      {
        "name": "知识产权",
        "zjScore": 558,
        "zjRank": 105818,
        "gzHistoryScore": 458,
        "gzHistoryRank": 30331,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "会计学",
        "zjScore": 557,
        "zjRank": 106424,
        "gzHistoryScore": 446,
        "gzHistoryRank": 35006,
        "gzPhysicsScore": 409,
        "gzPhysicsRank": 144753
      },
      {
        "name": "建筑学",
        "zjScore": 537,
        "zjRank": 132257,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 400,
        "gzPhysicsRank": 152909
      },
      {
        "name": "广告学",
        "zjScore": 543,
        "zjRank": 124121,
        "gzHistoryScore": 441,
        "gzHistoryRank": 37011,
        "gzPhysicsScore": 404,
        "gzPhysicsRank": 149496
      },
      {
        "name": "旅游管理",
        "zjScore": 540,
        "zjRank": 128253,
        "gzHistoryScore": 440,
        "gzHistoryRank": 37441,
        "gzPhysicsScore": 400,
        "gzPhysicsRank": 152429
      },
      {
        "name": "软件工程",
        "zjScore": 509,
        "zjRank": 166589,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 397,
        "gzPhysicsRank": 154793
      },
      {
        "name": "智能车辆工程",
        "zjScore": 515,
        "zjRank": 159282,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 413,
        "gzPhysicsRank": 141126
      },
      {
        "name": "机械设计制造及其自动化",
        "zjScore": 519,
        "zjRank": 154108,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 409,
        "gzPhysicsRank": 144715
      },
      {
        "name": "人工智能",
        "zjScore": 509,
        "zjRank": 166682,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 408,
        "gzPhysicsRank": 145794
      },
      {
        "name": "集成电路设计与集成系统",
        "zjScore": 515,
        "zjRank": 159539,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 408,
        "gzPhysicsRank": 145177
      },
      {
        "name": "通信工程",
        "zjScore": 511,
        "zjRank": 164112,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 417,
        "gzPhysicsRank": 136834
      }
    ]
  },
  {
    "name": "南京传媒学院",
    "region": "江苏",
    "city": "南京",
    "type": "民办",
    "tags": "民办",
    "zj": 508,
    "zjRank": 168021,
    "gzHistory": 440,
    "gzHistoryRank": 37320,
    "gzPhysics": 393,
    "gzPhysicsRank": 158739,
    "majors": [
      {
        "name": "广播电视编导",
        "zjScore": 547,
        "zjRank": 118693,
        "gzHistoryScore": 440,
        "gzHistoryRank": 37320,
        "gzPhysicsScore": 421,
        "gzPhysicsRank": 133712
      },
      {
        "name": "智能影像艺术",
        "zjScore": 560,
        "zjRank": 102944,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 393,
        "gzPhysicsRank": 158739
      },
      {
        "name": "数字媒体技术(中外合作办学)",
        "zjScore": 508,
        "zjRank": 168021,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 438,
        "gzPhysicsRank": 116210
      }
    ]
  },
  {
    "name": "南京审计大学金审学院",
    "region": "江苏",
    "city": "南京",
    "type": "民办",
    "tags": "民办",
    "zj": 508,
    "zjRank": 168290,
    "gzHistory": 473,
    "gzHistoryRank": 24791,
    "gzPhysics": 438,
    "gzPhysicsRank": 116373,
    "majors": [
      {
        "name": "审计学",
        "zjScore": 579,
        "zjRank": 79651,
        "gzHistoryScore": 486,
        "gzHistoryRank": 20463,
        "gzPhysicsScore": 469,
        "gzPhysicsRank": 87142
      },
      {
        "name": "审计学(与南京市注册会计师协会联合培养)",
        "zjScore": 582,
        "zjRank": 74851,
        "gzHistoryScore": 486,
        "gzHistoryRank": 20463,
        "gzPhysicsScore": 469,
        "gzPhysicsRank": 87142
      },
      {
        "name": "内部审计",
        "zjScore": 576,
        "zjRank": 83218,
        "gzHistoryScore": 480,
        "gzHistoryRank": 22556,
        "gzPhysicsScore": 448,
        "gzPhysicsRank": 107041
      },
      {
        "name": "会计学",
        "zjScore": 583,
        "zjRank": 74203,
        "gzHistoryScore": 482,
        "gzHistoryRank": 21968,
        "gzPhysicsScore": 460,
        "gzPhysicsRank": 94760
      },
      {
        "name": "金融学",
        "zjScore": 573,
        "zjRank": 86712,
        "gzHistoryScore": 476,
        "gzHistoryRank": 23976,
        "gzPhysicsScore": 558,
        "gzPhysicsRank": 26997
      },
      {
        "name": "国际经济与贸易",
        "zjScore": 569,
        "zjRank": 91812,
        "gzHistoryScore": 473,
        "gzHistoryRank": 24791,
        "gzPhysicsScore": 443,
        "gzPhysicsRank": 111678
      },
      {
        "name": "金融审计",
        "zjScore": 571,
        "zjRank": 89365,
        "gzHistoryScore": 473,
        "gzHistoryRank": 24796,
        "gzPhysicsScore": 447,
        "gzPhysicsRank": 107578
      },
      {
        "name": "资产评估",
        "zjScore": 565,
        "zjRank": 96515,
        "gzHistoryScore": 473,
        "gzHistoryRank": 24885,
        "gzPhysicsScore": 446,
        "gzPhysicsRank": 109117
      },
      {
        "name": "信息管理与信息系统",
        "zjScore": 540,
        "zjRank": 127632,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 451,
        "gzPhysicsRank": 103626
      },
      {
        "name": "计算机科学与技术",
        "zjScore": 544,
        "zjRank": 122714,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 440,
        "gzPhysicsRank": 114259
      },
      {
        "name": "信息安全",
        "zjScore": 523,
        "zjRank": 150021,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 440,
        "gzPhysicsRank": 115048
      },
      {
        "name": "数据科学与大数据技术",
        "zjScore": 520,
        "zjRank": 153198,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 442,
        "gzPhysicsRank": 112623
      },
      {
        "name": "人工智能",
        "zjScore": 540,
        "zjRank": 128485,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 438,
        "gzPhysicsRank": 116373
      },
      {
        "name": "康复治疗学",
        "zjScore": 515,
        "zjRank": 159291,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 446,
        "gzPhysicsRank": 108468
      },
      {
        "name": "审计学(中外合作办学)",
        "zjScore": 564,
        "zjRank": 98052,
        "gzHistoryScore": 486,
        "gzHistoryRank": 20463,
        "gzPhysicsScore": 469,
        "gzPhysicsRank": 87142
      },
      {
        "name": "养老服务管理(中外合作办学)",
        "zjScore": 535,
        "zjRank": 134601,
        "gzHistoryScore": 481,
        "gzHistoryRank": 22213,
        "gzPhysicsScore": 438,
        "gzPhysicsRank": 116510
      },
      {
        "name": "数据科学与大数据技术(中外合作办学)",
        "zjScore": 508,
        "zjRank": 168290,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 442,
        "gzPhysicsRank": 112623
      }
    ]
  },
  {
    "name": "南京工业大学浦江学院",
    "region": "江苏",
    "city": "南京",
    "type": "民办",
    "tags": "民办",
    "zj": 508,
    "zjRank": 167519,
    "gzHistory": 446,
    "gzHistoryRank": 35053,
    "gzPhysics": 411,
    "gzPhysicsRank": 143077,
    "majors": [
      {
        "name": "机械工程",
        "zjScore": 542,
        "zjRank": 124977,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 443,
        "gzPhysicsRank": 111831
      },
      {
        "name": "电气工程及其自动化",
        "zjScore": 535,
        "zjRank": 133990,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 452,
        "gzPhysicsRank": 103304
      },
      {
        "name": "土木工程",
        "zjScore": 508,
        "zjRank": 167519,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 412,
        "gzPhysicsRank": 141984
      },
      {
        "name": "建筑环境与能源应用工程",
        "zjScore": 510,
        "zjRank": 165259,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 417,
        "gzPhysicsRank": 137415
      },
      {
        "name": "工程管理",
        "zjScore": 519,
        "zjRank": 154246,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 426,
        "gzPhysicsRank": 128829
      },
      {
        "name": "市场营销",
        "zjScore": 554,
        "zjRank": 110965,
        "gzHistoryScore": 455,
        "gzHistoryRank": 31529,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "财务管理",
        "zjScore": 567,
        "zjRank": 94247,
        "gzHistoryScore": 471,
        "gzHistoryRank": 25575,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "工商管理",
        "zjScore": 562,
        "zjRank": 100265,
        "gzHistoryScore": 461,
        "gzHistoryRank": 29107,
        "gzPhysicsScore": 430,
        "gzPhysicsRank": 124700
      },
      {
        "name": "慈善管理",
        "zjScore": 546,
        "zjRank": 120804,
        "gzHistoryScore": 449,
        "gzHistoryRank": 33844,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "国际税收",
        "zjScore": 554,
        "zjRank": 110250,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 425,
        "gzPhysicsRank": 129169
      },
      {
        "name": "食品科学与工程",
        "zjScore": 516,
        "zjRank": 157792,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 426,
        "gzPhysicsRank": 128872
      },
      {
        "name": "酒店管理(中外合作办学)",
        "zjScore": 532,
        "zjRank": 138780,
        "gzHistoryScore": 446,
        "gzHistoryRank": 35053,
        "gzPhysicsScore": 411,
        "gzPhysicsRank": 143077
      }
    ]
  },
  {
    "name": "南京理工大学紫金学院",
    "region": "江苏",
    "city": "南京",
    "type": "民办",
    "tags": "民办",
    "zj": 516,
    "zjRank": 157831,
    "gzHistory": 468,
    "gzHistoryRank": 26628,
    "gzPhysics": 434,
    "gzPhysicsRank": 120990,
    "majors": [
      {
        "name": "国际经济与贸易",
        "zjScore": 568,
        "zjRank": 93291,
        "gzHistoryScore": 482,
        "gzHistoryRank": 22067,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "金融学",
        "zjScore": 559,
        "zjRank": 104622,
        "gzHistoryScore": 471,
        "gzHistoryRank": 25364,
        "gzPhysicsScore": 445,
        "gzPhysicsRank": 109954
      },
      {
        "name": "会计学",
        "zjScore": 564,
        "zjRank": 98279,
        "gzHistoryScore": 474,
        "gzHistoryRank": 24652,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "人力资源管理",
        "zjScore": 561,
        "zjRank": 101478,
        "gzHistoryScore": 471,
        "gzHistoryRank": 25423,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "大数据管理与应用",
        "zjScore": 522,
        "zjRank": 150599,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 445,
        "gzPhysicsRank": 110161
      },
      {
        "name": "法学",
        "zjScore": 569,
        "zjRank": 91859,
        "gzHistoryScore": 508,
        "gzHistoryRank": 14118,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "公共事业管理",
        "zjScore": 556,
        "zjRank": 108207,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 437,
        "gzPhysicsRank": 117886
      },
      {
        "name": "翻译",
        "zjScore": 559,
        "zjRank": 104285,
        "gzHistoryScore": 468,
        "gzHistoryRank": 26628,
        "gzPhysicsScore": 441,
        "gzPhysicsRank": 114060
      },
      {
        "name": "网络与新媒体",
        "zjScore": 568,
        "zjRank": 92769,
        "gzHistoryScore": 486,
        "gzHistoryRank": 20554,
        "gzPhysicsScore": 459,
        "gzPhysicsRank": 96094
      },
      {
        "name": "电气工程及其自动化",
        "zjScore": 531,
        "zjRank": 139440,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 456,
        "gzPhysicsRank": 99293
      },
      {
        "name": "通信工程",
        "zjScore": 520,
        "zjRank": 152984,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 439,
        "gzPhysicsRank": 115632
      },
      {
        "name": "计算机科学与技术",
        "zjScore": 524,
        "zjRank": 148129,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 444,
        "gzPhysicsRank": 110414
      },
      {
        "name": "人工智能",
        "zjScore": 525,
        "zjRank": 146746,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 519,
        "gzPhysicsRank": 48536
      },
      {
        "name": "软件工程",
        "zjScore": 539,
        "zjRank": 128914,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 457,
        "gzPhysicsRank": 98504
      },
      {
        "name": "数字媒体技术",
        "zjScore": 532,
        "zjRank": 138403,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 467,
        "gzPhysicsRank": 89180
      },
      {
        "name": "数据科学与大数据技术",
        "zjScore": 522,
        "zjRank": 150712,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 462,
        "gzPhysicsRank": 93559
      },
      {
        "name": "智能车辆工程",
        "zjScore": 521,
        "zjRank": 151705,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 441,
        "gzPhysicsRank": 113449
      },
      {
        "name": "智能感知工程",
        "zjScore": 518,
        "zjRank": 155840,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 443,
        "gzPhysicsRank": 111339
      },
      {
        "name": "智能建造",
        "zjScore": 516,
        "zjRank": 157831,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 434,
        "gzPhysicsRank": 120990
      },
      {
        "name": "智能制造工程",
        "zjScore": 522,
        "zjRank": 150518,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 440,
        "gzPhysicsRank": 114352
      },
      {
        "name": "机器人工程",
        "zjScore": 524,
        "zjRank": 147934,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 464,
        "gzPhysicsRank": 91219
      },
      {
        "name": "物联网工程",
        "zjScore": 522,
        "zjRank": 150794,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 452,
        "gzPhysicsRank": 103062
      },
      {
        "name": "智能装备与系统",
        "zjScore": 520,
        "zjRank": 153215,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 442,
        "gzPhysicsRank": 113105
      },
      {
        "name": "自动化",
        "zjScore": 529,
        "zjRank": 141625,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 451,
        "gzPhysicsRank": 103468
      }
    ]
  },
  {
    "name": "南京航空航天大学金城学院",
    "region": "江苏",
    "city": "南京",
    "type": "民办",
    "tags": "民办",
    "zj": 522,
    "zjRank": 150960,
    "gzHistory": 456,
    "gzHistoryRank": 31074,
    "gzPhysics": 429,
    "gzPhysicsRank": 125830,
    "majors": [
      {
        "name": "机械电子工程",
        "zjScore": 543,
        "zjRank": 123778,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 451,
        "gzPhysicsRank": 103900
      },
      {
        "name": "车辆工程",
        "zjScore": 529,
        "zjRank": 141763,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 442,
        "gzPhysicsRank": 112234
      },
      {
        "name": "新能源汽车工程",
        "zjScore": 558,
        "zjRank": 105100,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 453,
        "gzPhysicsRank": 102238
      },
      {
        "name": "电气工程及其自动化",
        "zjScore": 547,
        "zjRank": 118620,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 453,
        "gzPhysicsRank": 101388
      },
      {
        "name": "自动化",
        "zjScore": 540,
        "zjRank": 127974,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 454,
        "gzPhysicsRank": 100591
      },
      {
        "name": "机器人工程",
        "zjScore": 531,
        "zjRank": 139906,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 442,
        "gzPhysicsRank": 112220
      },
      {
        "name": "物联网工程",
        "zjScore": 533,
        "zjRank": 136678,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 447,
        "gzPhysicsRank": 107719
      },
      {
        "name": "智能制造工程",
        "zjScore": 547,
        "zjRank": 119085,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 445,
        "gzPhysicsRank": 110093
      },
      {
        "name": "计算机科学与技术",
        "zjScore": 539,
        "zjRank": 129599,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 447,
        "gzPhysicsRank": 107413
      },
      {
        "name": "软件工程",
        "zjScore": 536,
        "zjRank": 133063,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 444,
        "gzPhysicsRank": 110747
      },
      {
        "name": "信息安全",
        "zjScore": 532,
        "zjRank": 138581,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 442,
        "gzPhysicsRank": 112272
      },
      {
        "name": "信息工程",
        "zjScore": 529,
        "zjRank": 141492,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 436,
        "gzPhysicsRank": 118702
      },
      {
        "name": "飞行器制造工程",
        "zjScore": 536,
        "zjRank": 133047,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 448,
        "gzPhysicsRank": 106754
      },
      {
        "name": "无人驾驶航空器系统工程",
        "zjScore": 537,
        "zjRank": 132121,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 446,
        "gzPhysicsRank": 109146
      },
      {
        "name": "飞行器运维工程",
        "zjScore": 528,
        "zjRank": 143928,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 448,
        "gzPhysicsRank": 107143
      },
      {
        "name": "智能建造",
        "zjScore": 527,
        "zjRank": 144552,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 436,
        "gzPhysicsRank": 119020
      },
      {
        "name": "工程造价",
        "zjScore": 522,
        "zjRank": 150960,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 431,
        "gzPhysicsRank": 123506
      },
      {
        "name": "大数据管理与应用",
        "zjScore": 529,
        "zjRank": 141676,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 445,
        "gzPhysicsRank": 110126
      },
      {
        "name": "会计学",
        "zjScore": 564,
        "zjRank": 97926,
        "gzHistoryScore": 469,
        "gzHistoryRank": 26271,
        "gzPhysicsScore": 440,
        "gzPhysicsRank": 114457
      },
      {
        "name": "财务管理",
        "zjScore": 560,
        "zjRank": 103228,
        "gzHistoryScore": 466,
        "gzHistoryRank": 27346,
        "gzPhysicsScore": 444,
        "gzPhysicsRank": 110805
      },
      {
        "name": "跨境电子商务",
        "zjScore": 550,
        "zjRank": 115783,
        "gzHistoryScore": 458,
        "gzHistoryRank": 30365,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "金融学",
        "zjScore": 557,
        "zjRank": 107034,
        "gzHistoryScore": 462,
        "gzHistoryRank": 28748,
        "gzPhysicsScore": 441,
        "gzPhysicsRank": 113233
      },
      {
        "name": "国际经济与贸易",
        "zjScore": 553,
        "zjRank": 111764,
        "gzHistoryScore": 464,
        "gzHistoryRank": 28244,
        "gzPhysicsScore": 447,
        "gzPhysicsRank": 107877
      },
      {
        "name": "投资学",
        "zjScore": 547,
        "zjRank": 119544,
        "gzHistoryScore": 457,
        "gzHistoryRank": 30755,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "汉语言文学",
        "zjScore": 560,
        "zjRank": 103205,
        "gzHistoryScore": 479,
        "gzHistoryRank": 23007,
        "gzPhysicsScore": 442,
        "gzPhysicsRank": 112752
      },
      {
        "name": "应用心理学",
        "zjScore": 552,
        "zjRank": 112957,
        "gzHistoryScore": 464,
        "gzHistoryRank": 27983,
        "gzPhysicsScore": 444,
        "gzPhysicsRank": 110948
      },
      {
        "name": "工商管理",
        "zjScore": 554,
        "zjRank": 111010,
        "gzHistoryScore": 456,
        "gzHistoryRank": 31074,
        "gzPhysicsScore": 429,
        "gzPhysicsRank": 125830
      },
      {
        "name": "思想政治教育",
        "zjScore": 557,
        "zjRank": 106727,
        "gzHistoryScore": 469,
        "gzHistoryRank": 26320,
        "gzPhysicsScore": 432,
        "gzPhysicsRank": 122724
      }
    ]
  },
  {
    "name": "南通理工学院",
    "region": "江苏",
    "city": "南通",
    "type": "民办",
    "tags": "民办",
    "zj": 500,
    "zjRank": 177549,
    "gzHistory": 439,
    "gzHistoryRank": 37506,
    "gzPhysics": 399,
    "gzPhysicsRank": 153105,
    "majors": [
      {
        "name": "健康服务与管理",
        "zjScore": 545,
        "zjRank": 121618,
        "gzHistoryScore": 439,
        "gzHistoryRank": 37506,
        "gzPhysicsScore": 406,
        "gzPhysicsRank": 147288
      },
      {
        "name": "护理学",
        "zjScore": 506,
        "zjRank": 170064,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 401,
        "gzPhysicsRank": 151367
      },
      {
        "name": "医学实验技术",
        "zjScore": 500,
        "zjRank": 177549,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 399,
        "gzPhysicsRank": 153105
      },
      {
        "name": "智能装备与系统",
        "zjScore": 506,
        "zjRank": 169939,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 404,
        "gzPhysicsRank": 149152
      },
      {
        "name": "智能车辆工程",
        "zjScore": 511,
        "zjRank": 164669,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 401,
        "gzPhysicsRank": 151546
      },
      {
        "name": "人工智能",
        "zjScore": 515,
        "zjRank": 160004,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 406,
        "gzPhysicsRank": 146947
      },
      {
        "name": "大数据管理与应用",
        "zjScore": 512,
        "zjRank": 163550,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 407,
        "gzPhysicsRank": 145985
      }
    ]
  },
  {
    "name": "南通大学杏林学院",
    "region": "江苏",
    "city": "启东",
    "type": "民办",
    "tags": "民办",
    "zj": 507,
    "zjRank": 168685,
    "gzHistory": 439,
    "gzHistoryRank": 37815,
    "gzPhysics": 409,
    "gzPhysicsRank": 144252,
    "majors": [
      {
        "name": "数字人文",
        "zjScore": 552,
        "zjRank": 113452,
        "gzHistoryScore": 453,
        "gzHistoryRank": 32258,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "经济统计学",
        "zjScore": 507,
        "zjRank": 168685,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 418,
        "gzPhysicsRank": 135754
      },
      {
        "name": "酒店管理",
        "zjScore": 543,
        "zjRank": 124443,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 409,
        "gzPhysicsRank": 144252
      },
      {
        "name": "行政管理",
        "zjScore": 547,
        "zjRank": 119661,
        "gzHistoryScore": 452,
        "gzHistoryRank": 32653,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "物流管理",
        "zjScore": 546,
        "zjRank": 120786,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 420,
        "gzPhysicsRank": 134698
      },
      {
        "name": "电子信息工程",
        "zjScore": 516,
        "zjRank": 157733,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 417,
        "gzPhysicsRank": 136713
      },
      {
        "name": "物联网工程",
        "zjScore": 513,
        "zjRank": 161591,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 416,
        "gzPhysicsRank": 138457
      },
      {
        "name": "工程管理",
        "zjScore": 507,
        "zjRank": 168854,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 414,
        "gzPhysicsRank": 140072
      },
      {
        "name": "服装设计与工程",
        "zjScore": 540,
        "zjRank": 127947,
        "gzHistoryScore": 439,
        "gzHistoryRank": 37815,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      }
    ]
  },
  {
    "name": "江苏科技大学苏州理工学院",
    "region": "江苏",
    "city": "张家港",
    "type": "民办",
    "tags": "民办",
    "zj": 533,
    "zjRank": 136529,
    "gzHistory": 453,
    "gzHistoryRank": 32283,
    "gzPhysics": 435,
    "gzPhysicsRank": 119142,
    "majors": [
      {
        "name": "船舶与海洋工程",
        "zjScore": 533,
        "zjRank": 136529,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 435,
        "gzPhysicsRank": 119142
      },
      {
        "name": "电气工程及其自动化",
        "zjScore": 537,
        "zjRank": 131345,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 442,
        "gzPhysicsRank": 113083
      },
      {
        "name": "国际经济与贸易",
        "zjScore": 559,
        "zjRank": 104100,
        "gzHistoryScore": 453,
        "gzHistoryRank": 32283,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "财务管理",
        "zjScore": 561,
        "zjRank": 101320,
        "gzHistoryScore": 462,
        "gzHistoryRank": 28866,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "英语",
        "zjScore": 561,
        "zjRank": 101923,
        "gzHistoryScore": 465,
        "gzHistoryRank": 27599,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      }
    ]
  },
  {
    "name": "江苏师范大学科文学院",
    "region": "江苏",
    "city": "徐州",
    "type": "民办",
    "tags": "民办",
    "zj": 511,
    "zjRank": 163931,
    "gzHistory": 452,
    "gzHistoryRank": 32895,
    "gzPhysics": 420,
    "gzPhysicsRank": 134319,
    "majors": [
      {
        "name": "金融科技",
        "zjScore": 511,
        "zjRank": 163931,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 420,
        "gzPhysicsRank": 134319
      },
      {
        "name": "国际经济与贸易",
        "zjScore": 552,
        "zjRank": 113413,
        "gzHistoryScore": 452,
        "gzHistoryRank": 32895,
        "gzPhysicsScore": 422,
        "gzPhysicsRank": 132747
      },
      {
        "name": "汉语言文学",
        "zjScore": 568,
        "zjRank": 93046,
        "gzHistoryScore": 471,
        "gzHistoryRank": 25667,
        "gzPhysicsScore": 442,
        "gzPhysicsRank": 112959
      },
      {
        "name": "英语",
        "zjScore": 558,
        "zjRank": 105857,
        "gzHistoryScore": 458,
        "gzHistoryRank": 30290,
        "gzPhysicsScore": 432,
        "gzPhysicsRank": 122821
      },
      {
        "name": "财务管理",
        "zjScore": 561,
        "zjRank": 101863,
        "gzHistoryScore": 462,
        "gzHistoryRank": 28966,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "电子商务及法律",
        "zjScore": 553,
        "zjRank": 112050,
        "gzHistoryScore": 460,
        "gzHistoryRank": 29774,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "机械设计制造及其自动化",
        "zjScore": 520,
        "zjRank": 153978,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 427,
        "gzPhysicsRank": 127468
      },
      {
        "name": "电气工程及其自动化",
        "zjScore": 524,
        "zjRank": 148585,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 434,
        "gzPhysicsRank": 120781
      },
      {
        "name": "机器人工程",
        "zjScore": 516,
        "zjRank": 158480,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 423,
        "gzPhysicsRank": 131459
      },
      {
        "name": "计算机科学与技术",
        "zjScore": 517,
        "zjRank": 156866,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 422,
        "gzPhysicsRank": 132291
      },
      {
        "name": "软件工程",
        "zjScore": 513,
        "zjRank": 162081,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 420,
        "gzPhysicsRank": 134595
      },
      {
        "name": "数据科学与大数据技术",
        "zjScore": 516,
        "zjRank": 158267,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 420,
        "gzPhysicsRank": 134444
      }
    ]
  },
  {
    "name": "南京邮电大学通达学院",
    "region": "江苏",
    "city": "扬州",
    "type": "民办",
    "tags": "民办",
    "zj": 518,
    "zjRank": 156163,
    "gzHistory": null,
    "gzHistoryRank": null,
    "gzPhysics": 420,
    "gzPhysicsRank": 134454,
    "majors": [
      {
        "name": "金融工程",
        "zjScore": 518,
        "zjRank": 156163,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 420,
        "gzPhysicsRank": 134454
      },
      {
        "name": "广告学",
        "zjScore": 558,
        "zjRank": 105281,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 421,
        "gzPhysicsRank": 133602
      },
      {
        "name": "财务管理",
        "zjScore": 562,
        "zjRank": 100885,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 433,
        "gzPhysicsRank": 122019
      },
      {
        "name": "计算机科学与技术",
        "zjScore": 531,
        "zjRank": 138973,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 445,
        "gzPhysicsRank": 109587
      },
      {
        "name": "软件工程",
        "zjScore": 530,
        "zjRank": 140252,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 436,
        "gzPhysicsRank": 118871
      },
      {
        "name": "数据科学与大数据技术",
        "zjScore": 522,
        "zjRank": 150412,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 439,
        "gzPhysicsRank": 115332
      },
      {
        "name": "物联网工程",
        "zjScore": 522,
        "zjRank": 151434,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 424,
        "gzPhysicsRank": 130707
      },
      {
        "name": "电子科学与技术",
        "zjScore": 528,
        "zjRank": 143562,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 427,
        "gzPhysicsRank": 127603
      },
      {
        "name": "通信工程",
        "zjScore": 527,
        "zjRank": 144158,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 433,
        "gzPhysicsRank": 121423
      },
      {
        "name": "信息工程",
        "zjScore": 525,
        "zjRank": 147564,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 423,
        "gzPhysicsRank": 130920
      },
      {
        "name": "集成电路设计与集成系统",
        "zjScore": 527,
        "zjRank": 145064,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 425,
        "gzPhysicsRank": 129902
      },
      {
        "name": "电气工程及其自动化",
        "zjScore": 534,
        "zjRank": 135254,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 439,
        "gzPhysicsRank": 115213
      }
    ]
  },
  {
    "name": "扬州大学广陵学院",
    "region": "江苏",
    "city": "扬州",
    "type": "民办",
    "tags": "民办",
    "zj": 511,
    "zjRank": 163967,
    "gzHistory": 452,
    "gzHistoryRank": 32876,
    "gzPhysics": 409,
    "gzPhysicsRank": 144411,
    "majors": [
      {
        "name": "汉语言文学",
        "zjScore": 565,
        "zjRank": 96812,
        "gzHistoryScore": 474,
        "gzHistoryRank": 24672,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "英语",
        "zjScore": 557,
        "zjRank": 107158,
        "gzHistoryScore": 456,
        "gzHistoryRank": 31305,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "广播电视学",
        "zjScore": 556,
        "zjRank": 108414,
        "gzHistoryScore": 459,
        "gzHistoryRank": 30108,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "国际经济与贸易",
        "zjScore": 562,
        "zjRank": 99862,
        "gzHistoryScore": 452,
        "gzHistoryRank": 32876,
        "gzPhysicsScore": 423,
        "gzPhysicsRank": 131061
      },
      {
        "name": "会计学",
        "zjScore": 572,
        "zjRank": 87408,
        "gzHistoryScore": 470,
        "gzHistoryRank": 25718,
        "gzPhysicsScore": 447,
        "gzPhysicsRank": 108178
      },
      {
        "name": "财务管理",
        "zjScore": 562,
        "zjRank": 100083,
        "gzHistoryScore": 464,
        "gzHistoryRank": 28152,
        "gzPhysicsScore": 438,
        "gzPhysicsRank": 116209
      },
      {
        "name": "智能制造工程",
        "zjScore": 524,
        "zjRank": 148323,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 424,
        "gzPhysicsRank": 130129
      },
      {
        "name": "通信工程",
        "zjScore": 521,
        "zjRank": 152329,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 430,
        "gzPhysicsRank": 125028
      },
      {
        "name": "微电子科学与工程",
        "zjScore": 522,
        "zjRank": 150400,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 425,
        "gzPhysicsRank": 129120
      },
      {
        "name": "人工智能",
        "zjScore": 532,
        "zjRank": 137712,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 432,
        "gzPhysicsRank": 122348
      },
      {
        "name": "电气工程及其自动化",
        "zjScore": 547,
        "zjRank": 118815,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 443,
        "gzPhysicsRank": 111354
      },
      {
        "name": "化学工程与工艺",
        "zjScore": 511,
        "zjRank": 163967,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 435,
        "gzPhysicsRank": 120001
      },
      {
        "name": "生物制药",
        "zjScore": 519,
        "zjRank": 154283,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 421,
        "gzPhysicsRank": 133685
      },
      {
        "name": "园林",
        "zjScore": 545,
        "zjRank": 122033,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 409,
        "gzPhysicsRank": 144411
      }
    ]
  },
  {
    "name": "无锡太湖学院",
    "region": "江苏",
    "city": "无锡",
    "type": "民办",
    "tags": "民办",
    "zj": 505,
    "zjRank": 171499,
    "gzHistory": 439,
    "gzHistoryRank": 37865,
    "gzPhysics": 393,
    "gzPhysicsRank": 158502,
    "majors": [
      {
        "name": "国际经济与贸易",
        "zjScore": 547,
        "zjRank": 119251,
        "gzHistoryScore": 439,
        "gzHistoryRank": 37865,
        "gzPhysicsScore": 405,
        "gzPhysicsRank": 148093
      },
      {
        "name": "市场营销",
        "zjScore": 543,
        "zjRank": 124317,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 403,
        "gzPhysicsRank": 150281
      },
      {
        "name": "人力资源管理",
        "zjScore": 544,
        "zjRank": 123506,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 407,
        "gzPhysicsRank": 146477
      },
      {
        "name": "旅游管理",
        "zjScore": 540,
        "zjRank": 128548,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 402,
        "gzPhysicsRank": 151041
      },
      {
        "name": "跨境电子商务",
        "zjScore": 544,
        "zjRank": 123228,
        "gzHistoryScore": 441,
        "gzHistoryRank": 36948,
        "gzPhysicsScore": 405,
        "gzPhysicsRank": 148188
      },
      {
        "name": "供应链管理",
        "zjScore": 545,
        "zjRank": 122200,
        "gzHistoryScore": 439,
        "gzHistoryRank": 37646,
        "gzPhysicsScore": 404,
        "gzPhysicsRank": 148654
      },
      {
        "name": "会计学",
        "zjScore": 554,
        "zjRank": 110786,
        "gzHistoryScore": 442,
        "gzHistoryRank": 36429,
        "gzPhysicsScore": 416,
        "gzPhysicsRank": 138064
      },
      {
        "name": "财务管理",
        "zjScore": 550,
        "zjRank": 115483,
        "gzHistoryScore": 440,
        "gzHistoryRank": 37474,
        "gzPhysicsScore": 411,
        "gzPhysicsRank": 142352
      },
      {
        "name": "审计学",
        "zjScore": 553,
        "zjRank": 112195,
        "gzHistoryScore": 442,
        "gzHistoryRank": 36430,
        "gzPhysicsScore": 417,
        "gzPhysicsRank": 137543
      },
      {
        "name": "英语(数智人文创新班)",
        "zjScore": 543,
        "zjRank": 124295,
        "gzHistoryScore": 439,
        "gzHistoryRank": 37754,
        "gzPhysicsScore": 412,
        "gzPhysicsRank": 141594
      },
      {
        "name": "汉语言文学",
        "zjScore": 554,
        "zjRank": 110224,
        "gzHistoryScore": 452,
        "gzHistoryRank": 32831,
        "gzPhysicsScore": 430,
        "gzPhysicsRank": 124702
      },
      {
        "name": "日语",
        "zjScore": 535,
        "zjRank": 135100,
        "gzHistoryScore": 439,
        "gzHistoryRank": 37782,
        "gzPhysicsScore": 402,
        "gzPhysicsRank": 151003
      },
      {
        "name": "法学",
        "zjScore": 559,
        "zjRank": 104219,
        "gzHistoryScore": 468,
        "gzHistoryRank": 26559,
        "gzPhysicsScore": 439,
        "gzPhysicsRank": 115579
      },
      {
        "name": "计算机科学与技术",
        "zjScore": 511,
        "zjRank": 164435,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 405,
        "gzPhysicsRank": 148135
      },
      {
        "name": "物联网工程",
        "zjScore": 506,
        "zjRank": 169902,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 400,
        "gzPhysicsRank": 152369
      },
      {
        "name": "数据科学与大数据技术",
        "zjScore": 507,
        "zjRank": 168838,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 403,
        "gzPhysicsRank": 149510
      },
      {
        "name": "软件工程",
        "zjScore": 518,
        "zjRank": 156125,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 404,
        "gzPhysicsRank": 148916
      },
      {
        "name": "电子信息工程",
        "zjScore": 509,
        "zjRank": 166275,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 399,
        "gzPhysicsRank": 153534
      },
      {
        "name": "通信工程",
        "zjScore": 505,
        "zjRank": 171499,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 398,
        "gzPhysicsRank": 154250
      },
      {
        "name": "集成电路设计与集成系统",
        "zjScore": 507,
        "zjRank": 168750,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 404,
        "gzPhysicsRank": 149302
      },
      {
        "name": "机械工程",
        "zjScore": 508,
        "zjRank": 167817,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 398,
        "gzPhysicsRank": 154384
      },
      {
        "name": "机械电子工程",
        "zjScore": 510,
        "zjRank": 165080,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 399,
        "gzPhysicsRank": 153721
      },
      {
        "name": "自动化",
        "zjScore": 507,
        "zjRank": 169079,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 402,
        "gzPhysicsRank": 150730
      },
      {
        "name": "智能制造工程",
        "zjScore": 510,
        "zjRank": 165463,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 399,
        "gzPhysicsRank": 153101
      },
      {
        "name": "护理学",
        "zjScore": 530,
        "zjRank": 141018,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 393,
        "gzPhysicsRank": 158502
      },
      {
        "name": "药学",
        "zjScore": 505,
        "zjRank": 171315,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 408,
        "gzPhysicsRank": 145893
      },
      {
        "name": "家政学",
        "zjScore": 535,
        "zjRank": 134504,
        "gzHistoryScore": 439,
        "gzHistoryRank": 37777,
        "gzPhysicsScore": 394,
        "gzPhysicsRank": 157527
      }
    ]
  },
  {
    "name": "苏州大学应用技术学院",
    "region": "江苏",
    "city": "昆山",
    "type": "民办",
    "tags": "民办",
    "zj": 520,
    "zjRank": 153280,
    "gzHistory": 447,
    "gzHistoryRank": 34616,
    "gzPhysics": 418,
    "gzPhysicsRank": 136630,
    "majors": [
      {
        "name": "国际经济与贸易",
        "zjScore": 549,
        "zjRank": 116761,
        "gzHistoryScore": 452,
        "gzHistoryRank": 32781,
        "gzPhysicsScore": 423,
        "gzPhysicsRank": 130965
      },
      {
        "name": "投资学",
        "zjScore": 546,
        "zjRank": 120285,
        "gzHistoryScore": 449,
        "gzHistoryRank": 34043,
        "gzPhysicsScore": 418,
        "gzPhysicsRank": 136630
      },
      {
        "name": "电子商务",
        "zjScore": 549,
        "zjRank": 116858,
        "gzHistoryScore": 449,
        "gzHistoryRank": 34074,
        "gzPhysicsScore": 427,
        "gzPhysicsRank": 127512
      },
      {
        "name": "物流管理",
        "zjScore": 547,
        "zjRank": 119117,
        "gzHistoryScore": 447,
        "gzHistoryRank": 34616,
        "gzPhysicsScore": 425,
        "gzPhysicsRank": 129492
      },
      {
        "name": "电气工程及其自动化",
        "zjScore": 527,
        "zjRank": 145027,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 441,
        "gzPhysicsRank": 113531
      },
      {
        "name": "机械工程",
        "zjScore": 523,
        "zjRank": 149378,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 429,
        "gzPhysicsRank": 125666
      },
      {
        "name": "电子信息工程",
        "zjScore": 520,
        "zjRank": 153280,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 435,
        "gzPhysicsRank": 119235
      }
    ]
  },
  {
    "name": "南京师范大学泰州学院",
    "region": "江苏",
    "city": "泰州",
    "type": "民办",
    "tags": "民办",
    "zj": 541,
    "zjRank": 126995,
    "gzHistory": 454,
    "gzHistoryRank": 31921,
    "gzPhysics": 408,
    "gzPhysicsRank": 145094,
    "majors": [
      {
        "name": "财务管理",
        "zjScore": 558,
        "zjRank": 105635,
        "gzHistoryScore": 460,
        "gzHistoryRank": 29791,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "法学",
        "zjScore": 561,
        "zjRank": 101910,
        "gzHistoryScore": 475,
        "gzHistoryRank": 24117,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "行政管理",
        "zjScore": 549,
        "zjRank": 117221,
        "gzHistoryScore": 454,
        "gzHistoryRank": 31921,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "风景园林",
        "zjScore": 541,
        "zjRank": 126995,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 408,
        "gzPhysicsRank": 145094
      }
    ]
  },
  {
    "name": "南京理工大学泰州科技学院",
    "region": "江苏",
    "city": "泰州",
    "type": "民办",
    "tags": "民办",
    "zj": 503,
    "zjRank": 173630,
    "gzHistory": 445,
    "gzHistoryRank": 35495,
    "gzPhysics": 408,
    "gzPhysicsRank": 145684,
    "majors": [
      {
        "name": "软件工程",
        "zjScore": 512,
        "zjRank": 162715,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 418,
        "gzPhysicsRank": 136025
      },
      {
        "name": "电气工程与智能控制",
        "zjScore": 519,
        "zjRank": 154954,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 429,
        "gzPhysicsRank": 125679
      },
      {
        "name": "电子信息工程",
        "zjScore": 517,
        "zjRank": 157562,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 417,
        "gzPhysicsRank": 137574
      },
      {
        "name": "土木工程",
        "zjScore": 503,
        "zjRank": 173630,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 408,
        "gzPhysicsRank": 145684
      },
      {
        "name": "制药工程",
        "zjScore": 511,
        "zjRank": 164528,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 415,
        "gzPhysicsRank": 139199
      },
      {
        "name": "环境工程",
        "zjScore": 509,
        "zjRank": 166679,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 408,
        "gzPhysicsRank": 145560
      },
      {
        "name": "经济与金融",
        "zjScore": 548,
        "zjRank": 118437,
        "gzHistoryScore": 452,
        "gzHistoryRank": 32693,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "国际经济与贸易",
        "zjScore": 549,
        "zjRank": 116909,
        "gzHistoryScore": 447,
        "gzHistoryRank": 34744,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "人力资源管理",
        "zjScore": 551,
        "zjRank": 114395,
        "gzHistoryScore": 445,
        "gzHistoryRank": 35495,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      },
      {
        "name": "英语",
        "zjScore": 548,
        "zjRank": 118105,
        "gzHistoryScore": 452,
        "gzHistoryRank": 32786,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      }
    ]
  },
  {
    "name": "南京医科大学康达学院",
    "region": "江苏",
    "city": "连云港",
    "type": "民办",
    "tags": "民办",
    "zj": 515,
    "zjRank": 159263,
    "gzHistory": 454,
    "gzHistoryRank": 32137,
    "gzPhysics": 421,
    "gzPhysicsRank": 133276,
    "majors": [
      {
        "name": "临床医学",
        "zjScore": 539,
        "zjRank": 128856,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 488,
        "gzPhysicsRank": 70258
      },
      {
        "name": "预防医学",
        "zjScore": 517,
        "zjRank": 156817,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 422,
        "gzPhysicsRank": 132593
      },
      {
        "name": "药学",
        "zjScore": 518,
        "zjRank": 156349,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 422,
        "gzPhysicsRank": 132255
      },
      {
        "name": "康复治疗学",
        "zjScore": 515,
        "zjRank": 159263,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 438,
        "gzPhysicsRank": 116599
      },
      {
        "name": "医学信息工程",
        "zjScore": 515,
        "zjRank": 159044,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 422,
        "gzPhysicsRank": 132269
      },
      {
        "name": "公共事业管理(卫生事业管理)",
        "zjScore": 551,
        "zjRank": 114344,
        "gzHistoryScore": 454,
        "gzHistoryRank": 32137,
        "gzPhysicsScore": 421,
        "gzPhysicsRank": 133276
      },
      {
        "name": "医疗保险",
        "zjScore": 551,
        "zjRank": 113984,
        "gzHistoryScore": 455,
        "gzHistoryRank": 31448,
        "gzPhysicsScore": 422,
        "gzPhysicsRank": 132108
      },
      {
        "name": "英语",
        "zjScore": 557,
        "zjRank": 107169,
        "gzHistoryScore": 454,
        "gzHistoryRank": 31998,
        "gzPhysicsScore": null,
        "gzPhysicsRank": null
      }
    ]
  },
  {
    "name": "南京财经大学红山学院",
    "region": "江苏",
    "city": "镇江",
    "type": "民办",
    "tags": "民办",
    "zj": 549,
    "zjRank": 117254,
    "gzHistory": 453,
    "gzHistoryRank": 32365,
    "gzPhysics": 424,
    "gzPhysicsRank": 130481,
    "majors": [
      {
        "name": "国际经济与贸易",
        "zjScore": 557,
        "zjRank": 106589,
        "gzHistoryScore": 469,
        "gzHistoryRank": 26202,
        "gzPhysicsScore": 435,
        "gzPhysicsRank": 119858
      },
      {
        "name": "贸易经济",
        "zjScore": 551,
        "zjRank": 114549,
        "gzHistoryScore": 461,
        "gzHistoryRank": 29228,
        "gzPhysicsScore": 430,
        "gzPhysicsRank": 124798
      },
      {
        "name": "法学",
        "zjScore": 567,
        "zjRank": 94171,
        "gzHistoryScore": 480,
        "gzHistoryRank": 22414,
        "gzPhysicsScore": 444,
        "gzPhysicsRank": 110409
      },
      {
        "name": "市场营销",
        "zjScore": 549,
        "zjRank": 117254,
        "gzHistoryScore": 453,
        "gzHistoryRank": 32365,
        "gzPhysicsScore": 424,
        "gzPhysicsRank": 130481
      },
      {
        "name": "会计学",
        "zjScore": 568,
        "zjRank": 92836,
        "gzHistoryScore": 498,
        "gzHistoryRank": 17002,
        "gzPhysicsScore": 458,
        "gzPhysicsRank": 97519
      },
      {
        "name": "审计学",
        "zjScore": 563,
        "zjRank": 99225,
        "gzHistoryScore": 480,
        "gzHistoryRank": 22516,
        "gzPhysicsScore": 457,
        "gzPhysicsRank": 98043
      },
      {
        "name": "人力资源管理",
        "zjScore": 555,
        "zjRank": 108601,
        "gzHistoryScore": 462,
        "gzHistoryRank": 28953,
        "gzPhysicsScore": 433,
        "gzPhysicsRank": 121470
      },
      {
        "name": "金融学",
        "zjScore": 554,
        "zjRank": 110419,
        "gzHistoryScore": 469,
        "gzHistoryRank": 26283,
        "gzPhysicsScore": 443,
        "gzPhysicsRank": 111845
      },
      {
        "name": "税收学",
        "zjScore": 562,
        "zjRank": 100576,
        "gzHistoryScore": 471,
        "gzHistoryRank": 25531,
        "gzPhysicsScore": 441,
        "gzPhysicsRank": 113898
      },
      {
        "name": "工商管理",
        "zjScore": 558,
        "zjRank": 104915,
        "gzHistoryScore": 471,
        "gzHistoryRank": 25520,
        "gzPhysicsScore": 438,
        "gzPhysicsRank": 117146
      },
      {
        "name": "财务管理",
        "zjScore": 560,
        "zjRank": 102740,
        "gzHistoryScore": 476,
        "gzHistoryRank": 23966,
        "gzPhysicsScore": 447,
        "gzPhysicsRank": 108132
      },
      {
        "name": "电子商务",
        "zjScore": 550,
        "zjRank": 115337,
        "gzHistoryScore": 458,
        "gzHistoryRank": 30420,
        "gzPhysicsScore": 429,
        "gzPhysicsRank": 125458
      },
      {
        "name": "物流管理",
        "zjScore": 550,
        "zjRank": 115782,
        "gzHistoryScore": 459,
        "gzHistoryRank": 29969,
        "gzPhysicsScore": 428,
        "gzPhysicsRank": 126188
      }
    ]
  },
  {
    "name": "江苏大学京江学院",
    "region": "江苏",
    "city": "镇江",
    "type": "民办",
    "tags": "民办",
    "zj": 511,
    "zjRank": 164212,
    "gzHistory": null,
    "gzHistoryRank": null,
    "gzPhysics": 417,
    "gzPhysicsRank": 137254,
    "majors": [
      {
        "name": "材料成型及控制工程",
        "zjScore": 513,
        "zjRank": 161495,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 430,
        "gzPhysicsRank": 124273
      },
      {
        "name": "车辆工程",
        "zjScore": 527,
        "zjRank": 144612,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 438,
        "gzPhysicsRank": 116425
      },
      {
        "name": "机械设计制造及其自动化",
        "zjScore": 521,
        "zjRank": 152126,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 444,
        "gzPhysicsRank": 110387
      },
      {
        "name": "食品科学与工程",
        "zjScore": 516,
        "zjRank": 158145,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 436,
        "gzPhysicsRank": 118937
      },
      {
        "name": "通信工程",
        "zjScore": 519,
        "zjRank": 154693,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 446,
        "gzPhysicsRank": 108383
      },
      {
        "name": "土木工程",
        "zjScore": 511,
        "zjRank": 164212,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 417,
        "gzPhysicsRank": 137254
      },
      {
        "name": "医学检验技术",
        "zjScore": 519,
        "zjRank": 154749,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 441,
        "gzPhysicsRank": 113664
      },
      {
        "name": "能源与动力工程",
        "zjScore": 519,
        "zjRank": 154786,
        "gzHistoryScore": null,
        "gzHistoryRank": null,
        "gzPhysicsScore": 431,
        "gzPhysicsRank": 123591
      }
    ]
  }
]
;