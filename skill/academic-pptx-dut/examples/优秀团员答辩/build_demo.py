# -*- coding: utf-8 -*-
"""优秀团员答辩 · 陈杭喆｜v3.5 全量图片版（18 页）

作者：GodLeaveMe

与 v3.4 的差别：原稿 PDF 的 53 张有效图片**一张不落**，全部按原稿页归属
分到各主题页，用 photo_grid 比例自适应图片墙铺满；封面改满版照片。
内容仍只来自《31 数理2503 陈杭喆.pdf》，不补写材料外事实；新增 2 项奖项
只留空位，图注写「原稿第 N 页配图」，不擅自指认地点 / 人物 / 奖项。

运行：python build_demo.py  →  content.json（同时断言 53 张全覆盖）
"""
import json
from pathlib import Path

HERE = Path(__file__).resolve().parent
# v3.6：优先读带位置关系的 layout_manifest（原稿页码 / bbox / 邻近文字 / sha1）
_LAYOUT = HERE / 'layout_manifest.json'
MANIFEST = json.loads(
    (_LAYOUT if _LAYOUT.is_file() else HERE / 'image_manifest.json').read_text(encoding='utf-8'))
BY_ID = {r['id']: r for r in MANIFEST}
ALL = [r['file'] for r in MANIFEST]
SOURCE_MANIFEST = _LAYOUT.name if _LAYOUT.is_file() else 'image_manifest.json'

GROUPS = {
    'cover':       ['p01_x0105'],
    'thought':     ['p01_x0006', 'p01_x0013', 'p03_x0250', 'p13_x4470'],
    'volunteer_a': [r['id'] for r in MANIFEST if r['page'] == 12],
    'volunteer_b': ['p11_x3959', 'p11_x4187', 'p11_x4244', 'p11_x4301'],
    'org':         ['p11_x4016', 'p11_x4073', 'p11_x4130'],
    'study_a':     ['p04_x1303', 'p04_x1304', 'p04_x1306'],
    'study_b':     [r['id'] for r in MANIFEST
                    if r['page'] == 4 and r['id'] not in
                    ('p04_x1303', 'p04_x1304', 'p04_x1306')],
    'award':       [r['id'] for r in MANIFEST if r['page'] == 6],
    'breakthrough':[r['id'] for r in MANIFEST if r['page'] == 7],
    'english':     [r['id'] for r in MANIFEST if r['page'] == 8],
    'exchange':    [r['id'] for r in MANIFEST if r['page'] == 9],
    'index':       ['p01_x0009', 'p01_x0011', 'p02_x0111',
                    'p02_x0113', 'p13_x4477'],
}
_used = [i for ids in GROUPS.values() for i in ids]
assert len(_used) == len(set(_used)) == len(ALL) == 53, (
    f'图片分配重复或遗漏：{len(_used)} 张 / 去重 {len(set(_used))} 张 / 清单 {len(ALL)} 张')
assert set(_used) == set(BY_ID), '分配里出现清单外的 id'
print(f'图片分配 OK：{len(_used)} 张，{len(GROUPS)} 组，0 遗漏')


def cap(r, seq):
    return f"p{r['page']:02d}·{seq}"   # 短图注：窄格不换行、不溢出


def grid(h, ids, label, spare='原稿配图 · 全部保留', caption_h=0.22):
    pages = sorted({BY_ID[i]['page'] for i in ids})
    where = (f'原稿第 {pages[0]:02d} 页' if len(pages) == 1
             else '原稿第 ' + '、'.join(f'{q:02d}' for q in pages) + ' 页')
    note = (f'{where}配图共 {len(ids)} 张，全部保留，遗漏 0 张。\n'
            '按真实宽高比自适应排布：横图占宽格、竖图占窄格、超宽横幅独自成行；'
            '不拉伸、不留白、裁剪量为 0。\n'
            '图注只写原稿页码，未标注的地点、人物与奖项不擅自指认。')
    # v3.6：余宽卡写「原稿同页文字」，位置关系辅助、以内容为准，图文对应可核对
    hints = []
    for pg in pages:
        for r in MANIFEST:
            if r['page'] == pg and r.get('content_hint'):
                hints.append(f"p{pg:02d} {r['content_hint']}")
                break
    spare_note = '原稿同页文字：' + ' / '.join(hints)[:110]
    return {'type': 'photo_grid', 'h': h, 'label': label,
            'caption_h': caption_h, 'spare_label': spare,
            'spare_note': spare_note, 'note': note,
            'source_pages': sorted({BY_ID[i]['page'] for i in ids}),
            'items': [{'file': BY_ID[i]['file'],
                       'src_id': i,
                       'source_page': BY_ID[i]['page'],
                       'caption': cap(BY_ID[i], k + 1)}
                      for k, i in enumerate(ids)]}


def stat(h, *items):
    return {'type': 'stat_inline', 'h': h,
            'items': [{'value': v, 'unit': u, 'label': l, 'note': n}
                      for v, u, l, n in items]}


def numlist(head, *texts):
    return {'type': 'num_list', 'h': 1.15, 'head': head,
            'items': [{'text': t} for t in texts]}


def table(h, columns, widths, rows, highlights, note):
    return {'type': 'table', 'h': h, 'columns': columns, 'widths': widths,
            'rows': rows, 'highlights': highlights, 'note': note}


def matrix(h, *groups):
    return {'type': 'matrix', 'h': h,
            'groups': [{'tone': tone,
                        'items': [{'title': t, 'text': x} for t, x in items]}
                       for tone, items in groups]}


def J(text, *hl):
    return {'text': text, 'highlights': list(hl)}


def page(no, title, sub, judgement, blocks, conclusion, label, nav):
    return {'type': 'content', 'no': no, 'title': title, 'sub': sub,
            'judgement': judgement, 'blocks': blocks,
            'conclusion': conclusion, 'conclusion_label': label,
            'conclusion_tone': 'red', 'nav': nav}


def chapter(n, title, desc, points, section):
    return {'type': 'chapter', 'n': n, 'kicker': 'CHAPTER', 'title': title,
            'desc': desc, 'points': points, 'section': section}


slides = [
    # 1 封面：满版原稿人像
    {'type': 'cover', 'variant': 'photo_backdrop',
     'image': BY_ID['p01_x0105']['file'],
     'src_id': 'p01_x0105',
     'source_page': BY_ID['p01_x0105']['page'],
     'caption': '原稿第 01 页封面人物图（原文件原始字节）',
     'image_caption': '原稿封面配图 · 陈杭喆',
     'kicker': '优秀团员答辩',
     'title': '从零到闪耀\n把普通日子练成突围底气',
     'subtitle': '思想引领 · 志愿服务 · 组织活动 · 学业科创',
     'en': 'FROM ZERO TO HERO  ·  Outstanding League Member Review',
     'info': ['汇报人：陈杭喆', '数理基础科学 2503',
              '大连理工大学莱斯特国际学院', '2026 年 11 月'],
     'strap': '原稿 53 张配图全部落位 · 新增奖项 2 项已预留空位'},

    # 2 目录
    {'type': 'toc', 'word': '汇报提纲', 'word_en': 'CONTENTS',
     'desc': '把思想建设、志愿服务与组织活动放在最前，用行动回答团员的责任。',
     'items': [
         {'n': '01', 'title': '思想建设 · 筑牢信仰根基',
          'desc': '红色实践、团支部推优与宣传阵地'},
         {'n': '02', 'title': '志愿服务 · 在需要的地方',
          'desc': '累计 25 场，从身边小事到活动现场'},
         {'n': '03', 'title': '组织活动 · 从幕后到一线',
          'desc': '十余项活动保障、推文编辑与影像记录'},
         {'n': '04', 'title': '扎根突围 · 学业与赛场',
          'desc': '绩点课程、竞赛科创与国际交流'},
     ],
     'conclusion': '从“我能做什么”到“我们能成什么”'},

    chapter('01', '思想建设 · 筑牢信仰根基',
            '从红色研学到团支部推优，把信仰落在一次次具体的行动里。',
            ['赴西炮台遗迹探寻红色印记（2025/11）',
             '赴营口探寻红色印记（2026/5）',
             '2025-2026 学年团支部推优',
             '负责编辑推文，守住宣传阵地'],
            '思想建设'),

    page('01', '把红色印记，走成日常里的行动',
         '2025/11 西炮台 · 2026/5 营口 · 推优与推文编辑',
         J('把每一次完成，都当作下一次进步的起点', '每一次完成'),
         [grid(2.35, GROUPS['thought'], '原稿配图 · 个人信息 / 学习场景 / 精神标语',
               '全部保留'),
          stat(1.05,
               ('2', '次', '红色研学实践', '原稿：西炮台、营口两次实践'),
               ('1', '项', '团支部推优', '原稿：2025-2026 学年推优'),
               ('1', '项', '寒假实践先进个人', '原稿校级表彰')),
          numlist('从记录到行动 · 四条线索',
                  '在实地走访中理解历史与责任',
                  '在组织生活中校准方向',
                  '用推文记录集体活动与典型',
                  '把每一次完成当作下一次起点')],
         '把信仰落到具体的事上，才看得见成长的痕迹', '思想引领', 0),

    chapter('02', '志愿服务 · 在需要的地方',
            '累计志愿服务 25 场，从打扫教学楼、迎新服务，到赛事裁判与朋辈辅导。',
            ['累计志愿服务 25 场',
             '打扫教学楼、迎新服务',
             '赛事裁判、朋辈辅导',
             '2026/8 访问莱斯特大学并担任摄影组长'],
            '志愿服务'),

    page('02', '25 场服务，把“我能做什么”做成行动',
         '原稿第 12 页 8 张服务现场配图，全部保留',
         J('服务不是履历的一行，是我愿意站在需要发生的地方',
           '愿意站在需要发生的地方'),
         [grid(3.55, GROUPS['volunteer_a'], '原稿第 12 页 · 志愿服务现场（8 张全量落位）',
               '一张未删'),
          stat(1.05,
               ('25', '场', '累计志愿服务', '原稿：累计 25 场'),
               ('75', 'h+', '服务周期', '原稿：服务周期 75h+'),
               ('48', '份', '英语经验笔记', '原稿：笔记 48 份'))],
         '累计 25 场服务，从身边小事到国际交流现场', '服务成效', 1),

    page('03', '从个体丰盈，走向集体共振',
         '原稿第 11 页活动合影 4 张 · 服务场景与朋辈互助',
         J('从“我能做什么”到“我们能成什么”，靠一次次同行', '我们能成什么'),
         [grid(2.35, GROUPS['volunteer_b'], '原稿第 11 页 · 集体活动与服务合影',
               '4 张'),
          stat(1.05,
               ('4', '类', '服务场景', '清扫 / 迎新 / 裁判 / 朋辈'),
               ('10+', '项', '学年服务活动', '原稿：大小十余项活动'),
               ('1', '次', '新学年迎新', '原稿：2026/8 迎新')),
          numlist('服务不是一行字 · 三条可查',
                  '从打扫教学楼做起',
                  '在赛场承担裁判与秩序保障',
                  '2026/8 担任摄影组长记录活动')],
         '让服务从一个人的完成，变成一群人的共振', '集体共振', 1),

    chapter('03', '组织活动 · 从幕后到一线',
            '学年服务运动会、莱院晚会、毕业典礼等十余项活动，承担宣传与影像记录。',
            ['运动会 / 晚会 / 毕业典礼',
             '负责编辑推文，承担宣传',
             '2026/8 担任摄影组长记录活动',
             '2026/8 迎新'],
            '组织活动'),

    page('04', '从幕后记录到一线服务',
         '原稿第 11 页活动现场 3 张 · 时间线与组织动作',
         J('从幕后记录到一线服务，我在行动中找到价值', '找到价值'),
         [grid(1.85, GROUPS['org'], '原稿第 11 页 · 演讲 / 晚会 / 宣传展板',
               '3 张'),
          matrix(1.55,
                 ('main', [
                     ('活动保障', '运动会 / 晚会 / 毕业典礼'),
                     ('宣传编辑', '负责编辑推文'),
                     ('影像记录', '2026/8 摄影组长'),
                     ('迎新服务', '2026/8 迎新')]),
                 ('pale', [
                     ('2025/9', '学年起服务各类活动'),
                     ('2025/11', '赴西炮台红色实践'),
                     ('2026/5', '赴营口红色实践'),
                     ('2026/8', '访问莱斯特大学')])),
          stat(1.05,
               ('10+', '项', '学年活动服务', '原稿：十余项活动'),
               ('1', '项', '摄影组长', '原稿：2026/8 访问期间'),
               ('1', '条', '宣传阵地', '原稿：负责编辑推文'))],
         '从记录到组织，把集体需要放进自己的时间表', '组织担当', 2),

    chapter('04', '扎根突围 · 学业与赛场',
            '专业前 7%、加权绩点 3.64198；从课程成绩到竞赛科创，再到国际交流。',
            ['专业前 7%；加权绩点 3.64198',
             '解析几何 100 分等 10 门课程',
             '国家级奖项等各级 4 项、科创项目 7 项',
             '2026/8 莱斯特大学 English for STEM 夏令营'],
            '扎根突围'),

    page('05', '把普通日子，练成突围底气',
         '专业前 7% · 加权绩点 3.64198 · 四级首考 637 / 六级首考 544',
         J('课程成绩不是终点，是把方法带进真实问题的起点', '带进真实问题'),
         [table(1.95, ['课程', '成绩', '课程', '成绩'], [4.0, 1.2, 4.0, 1.2],
                [['解析几何', '100', '大学英语 3', '90'],
                 ['程序设计与算法语言 2', '98', '中国近代史概论', '89'],
                 ['数学科学导论', '98', '大学英语 1', '88'],
                 ['程序设计与算法语言 1', '97', '大学英语 2', '88'],
                 ['人工智能概论', '90', '学术英语', '87']],
                ['100', '98', '97', '90'],
                '课程按原稿两表合并；绩点与排名为原稿口径'),
          stat(1.05,
               ('3.64198', '', '加权绩点', '原稿：专业前 7%'),
               ('637', '分', '四级首考', '原稿：四级首考 637'),
               ('544', '分', '六级首考', '原稿：六级首考 544')),
          grid(1.45, GROUPS['study_a'],
               '原稿第 4 页 · 错题与笔记（3 张）', '3 张')],
         '先扎稳课堂，再把课堂里的方法带进真实问题', '学业基础', 3),

    page('06', '一页页错题，练出一身底气',
         '原稿第 4 页其余 10 张学习过程配图，全部保留',
         J('把难题练成底气，靠的是一页页可回看的记录', '一页页可回看'),
         [grid(3.35, GROUPS['study_b'],
               '原稿第 4 页 · 专业学习证据墙（10 张全量落位）',
               '一张未删'),
          numlist('学习方法 · 三条原稿口径',
                  '把错题整理成可回看的笔记',
                  '课程成绩与绩点口径按原稿列示',
                  '在真实问题中复用课堂方法')],
         '学习过程本身，就是最扎实的一份证据', '学习过程', 3),

    page('07', '荣誉与奖项 · 含 2 个新增预留位',
         '原稿第 6 页证书 / 专利配图 3 张 · 新增奖项只留空位',
         J('奖项是结果的记录，新增两项留白等本人补全', '新增两项留白'),
         [matrix(1.45,
                 ('main', [
                     ('大连理工大学二等奖学金', '校级奖学金'),
                     ('大连理工大学优秀大学生', '校级荣誉称号'),
                     ('社会实践奖', '绩点 3.0（原稿口径）'),
                     ('创新创业奖', '绩点 3.0（原稿口径）')]),
                 ('pale', [
                     ('2025-2026 学年团支部推优', '组织培养'),
                     ('寒假社会实践先进个人', '校级表彰'),
                     ('新增奖项 ①  ＿＿＿＿＿＿', '预留位 · 名称由本人填写'),
                     ('新增奖项 ②  ＿＿＿＿＿＿', '预留位 · 名称由本人填写')])),
          stat(1.05,
               ('4', '项', '国家级奖项等各级', '原稿：各级奖项 4 项'),
               ('7', '项', '科创项目', '原稿：科创项目 7 项'),
               ('1', '项', '国家专利申请', '原稿：专利已提交申请')),
          grid(2.05, GROUPS['award'],
               '原稿第 6 页 · 证书与项目配图（3 张）', '3 张')],
         '已知奖项照原稿列示，新增两项保留空位，不替本人补写名称',
         '奖项口径', 3),

    page('08', '把课堂里的方法，带进真实问题',
         '原稿第 7 页统计建模 / 专利 / 揭榜挂帅配图 3 张',
         J('从课堂方法到真实问题，让每一步都有落点', '真实问题'),
         [grid(2.20, GROUPS['breakthrough'],
               '原稿第 7 页 · 研究过程与结果截图（3 张）', '3 张'),
          stat(1.05,
               ('5', '项', '参与研究', '原稿：参与研究 5 项'),
               ('1', '项', '专利申请', '原稿：专利申请 1 项'),
               ('700+', '家', '上市企业样本', '原稿：700 余家上市企业样本')),
          numlist('把方法带进真实问题 · 四条',
                  '统计建模：设计搜索算法，整理 1993-2025 年 700 余家上市企业碳排放数据',
                  '专利申请：正畸场景中的 3D 网格算法优化',
                  'C++ 几何库底座：Vector、Matrix、BBox、Bspline 等基本类',
                  'BI 平台分析违约率、负载率并给出可落地建议（评审中）')],
         '把方法写进真实问题，才算把课堂学完', '破题路径', 3),

    page('09', '带着一身底气，走向更大的舞台',
         '原稿第 8 页全国大学生英语竞赛备赛配图 5 张',
         J('把焦虑拆成四步，把四步练成结果', '四步练成结果'),
         [grid(2.35, GROUPS['english'],
               '原稿第 8 页 · 真题 / 复盘 / 成绩表（5 张全量落位）',
               '5 张'),
          stat(1.05,
               ('128.5', '分', '2026 NECCS（C 类）', '原稿成绩表：晋级决赛'),
               ('10', '年', '真题复盘', '原稿：复盘近 10 年真题'),
               ('1', '项', '决赛国家一等奖', '原稿：决赛国家一等奖')),
          numlist('备赛四步 · 原稿口径',
                  '真题复盘与词汇积累，把焦虑变成计划',
                  '初赛校第二 / 盘锦校区第一，晋级决赛',
                  '用英语理解专业内容，了解文化异同',
                  '走进日常场景主动交流，传播中国声音')],
         '把赛场上的英语，带进下一程的真实场景', '英语竞赛', 3),

    page('10', '把赛场上的英语，带进国际交流',
         '原稿第 9 页莱斯特大学交流配图 4 张',
         J('走向更广阔的世界，也把中国声音带出去', '更广阔的世界'),
         [grid(2.35, GROUPS['exchange'],
               '原稿第 9 页 · 莱斯特大学与课堂交流（4 张）', '4 张'),
          stat(1.05,
               ('1', '次', 'English for STEM', '原稿：2026/8 夏令营'),
               ('1', '项', '晋级决赛', '原稿：NECCS 决赛资格'),
               ('1', '项', '摄影组长', '原稿：担任摄影组长')),
          numlist('三段递进 · 从赛场到世界',
                  '依托学院国际化特色走向更广阔的世界',
                  '用英语理解专业内容，了解文化异同',
                  '走进日常场景主动交流，传播中国声音',
                  '2026/8 访问英国莱斯特大学')],
         '依托学院国际化特色，把能力带到更大的场景里', '国际交流', 3),

    page('11', '原稿视觉素材索引 · 一张未删',
         '封面 / 章节页 / 结束页的渐变、弧线、横幅与笔刷共 5 张',
         J('用户原稿的每一张图，都在这份重排稿里有位置', '每一张图'),
         [grid(2.35, GROUPS['index'],
               '原稿版式素材 · 背景 / 装饰条 / 笔刷（5 张全量落位）',
               '一张未删'),
          stat(1.05,
               ('53', '张', '原稿有效图片', '原稿清单 53 张'),
               ('13', '页', '原稿 PDF', '原稿共 13 页'),
               ('0', '张', '未落位图片', '体检逐张核对')),
          numlist('全量落位规则 · 三条',
                  '内容图按原稿页归属分到对应主题页',
                  '版式素材集中索引页，不因「只是装饰」删除',
                  '图注只写原稿页码，不擅自指认地点与人物')],
         '少一张都不算落实了原稿，这一页用来收尾核对', '图片完整性', 3),

    {'type': 'end', 'title': '奋斗不止，追梦不停歇',
     'subtitle': '从零到闪耀，下一程仍在路上 · 愿以持续生长，回应每一份期待',
     'points': ['思想建设 · 志愿服务 · 组织活动',
                '专业前 7%，加权绩点 3.64198',
                '累计志愿服务 25 场',
                '原稿 53 张配图全部落位']},
]

content = {
    'theme': 'party-red',
    'fonts': {'display': 'TencentSans W7', 'body': 'Source Han Serif CN Heavy'},
    'layout_profile': 'dense',
    'title': '从零到闪耀｜优秀团员答辩（全量图片版）',
    'meta': {
        'institution': '大连理工大学',
        'footer_org': '大连理工大学 · 数理基础科学 2503 · 优秀团员答辩',
        'nav': ['01 思想建设', '02 志愿服务', '03 组织活动', '04 扎根突围'],
        'nav_style': 'none',
        'footer_section': False,
        'image_fit': 'smart',
        'source_manifest': SOURCE_MANIFEST,
        'source_images': ALL,
        # 只允许技能自带机构标识作为非内容图；内容图必须全部来自原稿清单
        'declared_assets': ['@/dut/dut-emblem-vector.png',
                            '@/dut/dut-emblem-vector-white.png',
                            '@/dut/dut-lockup-blue.png'],
        'no_generated_images': True,
        'logo': '@/dut/dut-emblem-vector.png',
        'logo_white': '@/dut/dut-emblem-vector-white.png',
        'lockup': '@/dut/dut-lockup-blue.png',
    },
    'slides': slides,
}

# 二次断言：content.json 里出现的 figs_all 引用恰好等于清单
blob = json.dumps(content, ensure_ascii=False)
refs = {r['file'] for r in MANIFEST if r['file'] in blob}
assert refs == set(ALL), f'content 引用 {len(refs)} 张 / 清单 {len(ALL)} 张'
# v3.6 断言：每张图都必须能追溯到原稿页码与内容描述
_img_items = []
def _collect(node):
    if isinstance(node, dict):
        if isinstance(node.get('file'), str) and node['file']:
            _img_items.append(node)
        for v in node.values():
            if isinstance(v, (dict, list)):
                _collect(v)
    elif isinstance(node, list):
        for v in node:
            _collect(v)
_collect(content['slides'])
for _it in _img_items:
    assert _it.get('src_id') and isinstance(_it.get('source_page'), int) \
        and str(_it.get('caption', '')).strip(), \
        f'图片项缺 src_id / source_page / caption：{_it.get("file")}'
print(f'图文对应声明 OK：{len(_img_items)} 个内容图项均有 src_id / source_page / caption')
(HERE / 'content.json').write_text(
    json.dumps(content, ensure_ascii=False, indent=1) + '\n', encoding='utf-8')
print(f'wrote {HERE / "content.json"}  ({len(slides)} 页，'
      f'{len(ALL)} 张原稿图片全部落位)')
