"""
根据 SKU编码 查询 SKU属性图链接

支持三种查询方式：
1. 命令行参数传入单个或多个 SKU编码
2. 交互式输入 SKU编码
3. 从文件批量读取 SKU编码
"""

import pandas as pd
import sys
from pathlib import Path


class SKUQuery:
    """SKU 查询器"""

    def __init__(self, data_file: str, sku_field: str = "SKU商家编码", result_field: str = "SKU属性图链接"):
        """
        初始化查询器

        Args:
            data_file: 包含 SKU 数据的 Excel 文件
            sku_field: SKU编码字段名
            result_field: 需要返回的字段名
        """
        self.data_file = data_file
        self.sku_field = sku_field
        self.result_field = result_field
        self.df = None
        self.lookup_map = None

    def load_data(self):
        """加载数据并创建查询索引"""
        print(f"正在加载数据: {self.data_file}")
        self.df = pd.read_excel(self.data_file)
        print(f"✓ 已加载 {len(self.df)} 条记录")

        # 创建查询映射 (SKU编码 -> 属性图链接)
        # 处理可能的重复，保留第一个
        self.lookup_map = self.df.drop_duplicates(subset=[self.sku_field]).set_index(self.sku_field)[self.result_field].to_dict()
        print(f"✓ 已创建查询索引，共 {len(self.lookup_map)} 个唯一SKU\n")

    def query_single(self, sku_code: str) -> str:
        """
        查询单个 SKU编码

        Args:
            sku_code: SKU编码

        Returns:
            对应的 SKU属性图链接，未找到返回 None
        """
        if self.lookup_map is None:
            self.load_data()

        # 尝试直接匹配
        result = self.lookup_map.get(sku_code)

        # 如果没找到，尝试去除空格后匹配
        if result is None:
            sku_code_stripped = sku_code.strip()
            result = self.lookup_map.get(sku_code_stripped)

        return result

    def query_batch(self, sku_codes: list) -> dict:
        """
        批量查询多个 SKU编码

        Args:
            sku_codes: SKU编码列表

        Returns:
            字典 {SKU编码: SKU属性图链接}
        """
        results = {}
        for sku in sku_codes:
            results[sku] = self.query_single(sku)
        return results

    def interactive_mode(self):
        """交互式查询模式"""
        if self.lookup_map is None:
            self.load_data()

        print("=" * 50)
        print("SKU 查询工具 - 交互模式")
        print("输入 SKU编码 查询对应的属性图链接")
        print("输入 'q' 或 'exit' 退出")
        print("=" * 50)

        while True:
            try:
                sku_input = input("\n请输入SKU编码: ").strip()

                if sku_input.lower() in ['q', 'exit', 'quit']:
                    print("已退出查询")
                    break

                if not sku_input:
                    continue

                result = self.query_single(sku_input)

                if result is not None:
                    print(f"✓ 查询结果:")
                    print(f"  SKU编码: {sku_input}")
                    print(f"  属性图链接: {result}")
                else:
                    print(f"✗ 未找到 SKU编码: {sku_input}")

            except KeyboardInterrupt:
                print("\n已退出查询")
                break

    def export_results(self, sku_codes: list, output_file: str = "query_result.xlsx"):
        """
        批量查询并导出结果

        Args:
            sku_codes: SKU编码列表
            output_file: 输出文件路径
        """
        results = self.query_batch(sku_codes)

        df_result = pd.DataFrame([
            {"SKU编码": sku, "SKU属性图链接": link, "状态": "已找到" if link else "未找到"}
            for sku, link in results.items()
        ])

        df_result.to_excel(output_file, index=False)
        print(f"\n✓ 结果已导出到: {output_file}")

        # 统计
        found = sum(1 for v in results.values() if v is not None)
        print(f"  总计: {len(results)} 条")
        print(f"  找到: {found} 条")
        print(f"  未找到: {len(results) - found} 条")


def main():
    import config

    # 使用配置文件中的目标表作为数据源
    query = SKUQuery(
        data_file=config.TARGET_FILE,
        sku_field=config.TARGET_FIELD,
        result_field=config.RETURN_FIELDS[0] if config.RETURN_FIELDS else "SKU属性图链接"
    )

    # 根据命令行参数决定运行模式
    if len(sys.argv) > 1:
        # 命令行模式：传入 SKU编码 作为参数
        sku_codes = sys.argv[1:]

        query.load_data()

        print("查询结果:")
        print("-" * 50)

        for sku in sku_codes:
            result = query.query_single(sku)
            if result:
                print(f"✓ {sku} -> {result}")
            else:
                print(f"✗ {sku} -> 未找到")
    else:
        # 交互模式
        query.interactive_mode()


if __name__ == "__main__":
    main()

