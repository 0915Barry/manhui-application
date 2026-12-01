"""允许范围内的查询写法与已有报告文件名的边界。"""

import sys

import pytest

from integration_support import Case


pytestmark = pytest.mark.boundary


SUCCESS = {
    '退出码': 0,
    '新报告扩展名': ['.json', '.md', '.xlsx'],
    '标准错误含': [],
    '输入保持原样': True,
    '报告内容一致': True,
}


def reserve_report_names(book, disk, output):
    output.mkdir(parents=True, exist_ok=True)
    (output / '核查.md').write_text('# 旧报告\n', encoding='utf-8')
    (output / '核查-1.json').write_text('{"旧报告": true}\n', encoding='utf-8')


CASES = [
    Case(
        id='IT-03', title='全角数字和长横线仍定位到指定作业', kind='边界',
        setup='查询「Ｒ＆Ｄ０３—Ｃ０１」，保留全角字符、前导零和长横线。',
        args=('--query', 'Ｒ＆Ｄ０３—Ｃ０１'),
        expected={**SUCCESS, '对象编号': ['Q-MH-B-RD3-C1'], '汇总': {'total': 1, 'complete': 1}},
    ),
    Case(
        id='IT-04', title='同一程序的全编号和简称只核查一次', kind='边界',
        setup='同一次查询输入「Q-MH-B-RD3,R&D03」，两个编号指向同一个程序。',
        args=('--query', 'Q-MH-B-RD3,R&D03'),
        expected={**SUCCESS, '对象编号': ['Q-MH-B-RD3'], '汇总': {'total': 1, 'complete': 1}},
    ),
    Case(
        id='IT-05', title='同组报告连续遇到两次文件名冲突', kind='边界',
        setup='在报告目录预置「核查.md」和「核查-1.json」，指定输出「核查.xlsx」并运行全量核查。',
        prepare=reserve_report_names,
        expected={
            **SUCCESS, '新报告文件名': ['核查-2.json', '核查-2.md', '核查-2.xlsx'],
            '原有输出保持原样': True, '汇总': {'total': 2, 'complete': 2},
        },
    ),
]


@pytest.mark.parametrize('case', CASES, ids=lambda case: case.id)
def test_boundary_flow(case, run_flow):
    run_flow(case)


if __name__ == '__main__':
    raise SystemExit(pytest.main(['-vv', '-s', __file__, *sys.argv[1:]]))
