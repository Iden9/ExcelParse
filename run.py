"""
Excel 跨表查询执行脚本

使用方法：
1. 编辑 config.py 配置文件
2. 运行 python run.py
"""

from excel_parser import ExcelParser
import config


def main():
    parser = ExcelParser()

    # 加载源表
    print("=" * 50)
    print("正在加载 Excel 文件...")
    print("=" * 50)

    parser.load_excel(
        config.SOURCE_FILE,
        sheet_name=config.SOURCE_SHEET,
        alias=config.SOURCE_ALIAS
    )

    # 加载目标表
    parser.load_excel(
        config.TARGET_FILE,
        sheet_name=config.TARGET_SHEET,
        alias=config.TARGET_ALIAS
    )

    # 显示表信息
    parser.show_tables()

    # 执行查询
    print("\n" + "=" * 50)
    print("正在执行跨表查询...")
    print("=" * 50)
    print(f"  查询条件: {config.SOURCE_ALIAS}.{config.SOURCE_FIELD} = {config.TARGET_ALIAS}.{config.TARGET_FIELD}")
    print(f"  连接方式: {config.JOIN_HOW}")

    result = parser.query(
        source_table=config.SOURCE_ALIAS,
        source_field=config.SOURCE_FIELD,
        target_table=config.TARGET_ALIAS,
        target_field=config.TARGET_FIELD,
        return_fields=config.RETURN_FIELDS,
        how=config.JOIN_HOW
    )

    # 显示结果预览
    print("\n" + "=" * 50)
    print("查询结果预览（前10行）:")
    print("=" * 50)
    print(result.head(10).to_string())

    # 保存结果
    print("\n" + "=" * 50)
    print("正在保存结果...")
    print("=" * 50)
    parser.save_result(result, config.OUTPUT_FILE, config.OUTPUT_SHEET)

    print("\n✓ 全部完成！")


if __name__ == "__main__":
    main()

