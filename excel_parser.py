"""
Excel 跨表查询工具

功能：用一张表的指定字段在另一张表中做查询操作并返回指定字段
"""

import pandas as pd
from pathlib import Path
from typing import List, Optional, Union


class ExcelParser:
    """Excel 解析器，支持跨表查询"""

    def __init__(self):
        self.dataframes = {}

    def load_excel(
        self,
        file_path: str,
        sheet_name: Union[str, int] = 0,
        alias: Optional[str] = None
    ) -> pd.DataFrame:
        """
        加载 Excel 文件

        Args:
            file_path: Excel 文件路径
            sheet_name: 工作表名称或索引，默认为第一个工作表
            alias: 数据表别名，用于后续引用

        Returns:
            加载的 DataFrame
        """
        path = Path(file_path)
        if not path.exists():
            raise FileNotFoundError(f"文件不存在: {file_path}")

        df = pd.read_excel(file_path, sheet_name=sheet_name)

        # 使用别名或文件名作为键
        key = alias or path.stem
        self.dataframes[key] = df

        print(f"✓ 已加载表 '{key}'，共 {len(df)} 行，{len(df.columns)} 列")
        print(f"  列名: {list(df.columns)}")

        return df

    def query(
        self,
        source_table: str,
        source_field: str,
        target_table: str,
        target_field: str,
        return_fields: Optional[List[str]] = None,
        how: str = "left"
    ) -> pd.DataFrame:
        """
        用源表的指定字段在目标表中查询并返回指定字段

        Args:
            source_table: 源表别名
            source_field: 源表用于查询的字段名
            target_table: 目标表别名
            target_field: 目标表用于匹配的字段名
            return_fields: 需要从目标表返回的字段列表，None 表示返回所有字段
            how: 连接方式 ('left', 'right', 'inner', 'outer')

        Returns:
            查询结果 DataFrame
        """
        if source_table not in self.dataframes:
            raise ValueError(f"源表 '{source_table}' 未加载")
        if target_table not in self.dataframes:
            raise ValueError(f"目标表 '{target_table}' 未加载")

        source_df = self.dataframes[source_table]
        target_df = self.dataframes[target_table]

        # 检查字段是否存在
        if source_field not in source_df.columns:
            raise ValueError(f"源表中不存在字段 '{source_field}'，可用字段: {list(source_df.columns)}")
        if target_field not in target_df.columns:
            raise ValueError(f"目标表中不存在字段 '{target_field}'，可用字段: {list(target_df.columns)}")

        # 如果指定了返回字段，筛选目标表的列
        if return_fields:
            # 确保匹配字段在返回字段中
            fields_to_select = [target_field] + [f for f in return_fields if f != target_field]
            missing_fields = [f for f in fields_to_select if f not in target_df.columns]
            if missing_fields:
                raise ValueError(f"目标表中不存在字段: {missing_fields}")
            target_df = target_df[fields_to_select]

        # 执行合并查询
        result = pd.merge(
            source_df,
            target_df,
            left_on=source_field,
            right_on=target_field,
            how=how,
            suffixes=('', '_matched')
        )

        print(f"\n✓ 查询完成")
        print(f"  源表 '{source_table}' 行数: {len(source_df)}")
        print(f"  目标表 '{target_table}' 行数: {len(target_df)}")
        print(f"  匹配结果行数: {len(result)}")

        return result

    def lookup(
        self,
        source_table: str,
        source_field: str,
        target_table: str,
        target_field: str,
        return_field: str
    ) -> pd.DataFrame:
        """
        类似 VLOOKUP 的查询，返回源表并添加目标表的一个字段

        Args:
            source_table: 源表别名
            source_field: 源表用于查询的字段名
            target_table: 目标表别名
            target_field: 目标表用于匹配的字段名
            return_field: 需要从目标表返回的单个字段名

        Returns:
            带有查询结果的 DataFrame
        """
        if source_table not in self.dataframes:
            raise ValueError(f"源表 '{source_table}' 未加载")
        if target_table not in self.dataframes:
            raise ValueError(f"目标表 '{target_table}' 未加载")

        source_df = self.dataframes[source_table].copy()
        target_df = self.dataframes[target_table]

        if return_field not in target_df.columns:
            raise ValueError(f"目标表中不存在字段 '{return_field}'")

        # 创建查找映射
        lookup_map = target_df.set_index(target_field)[return_field].to_dict()

        # 添加查找结果列
        new_column_name = f"{return_field}_from_{target_table}"
        source_df[new_column_name] = source_df[source_field].map(lookup_map)

        matched_count = source_df[new_column_name].notna().sum()
        print(f"\n✓ Lookup 完成")
        print(f"  成功匹配: {matched_count}/{len(source_df)} 行")

        return source_df

    def save_result(
        self,
        df: pd.DataFrame,
        output_path: str,
        sheet_name: str = "Result"
    ):
        """
        保存结果到 Excel 文件

        Args:
            df: 要保存的 DataFrame
            output_path: 输出文件路径
            sheet_name: 工作表名称
        """
        df.to_excel(output_path, sheet_name=sheet_name, index=False)
        print(f"\n✓ 结果已保存到: {output_path}")

    def show_tables(self):
        """显示已加载的所有表信息"""
        if not self.dataframes:
            print("当前没有加载任何表")
            return

        print("\n已加载的表:")
        print("-" * 50)
        for name, df in self.dataframes.items():
            print(f"  {name}: {len(df)} 行 x {len(df.columns)} 列")
            print(f"    列名: {list(df.columns)}")
        print("-" * 50)


def main():
    """使用示例"""
    parser = ExcelParser()

    # ========== 配置区域 ==========
    # 请根据实际情况修改以下配置

    # 1. 加载 Excel 文件
    # parser.load_excel("文件路径", sheet_name="工作表名", alias="别名")
    parser.load_excel("1.xlsx", alias="table1")
    parser.load_excel("2.xlsx", alias="table2")

    # 显示已加载的表信息
    parser.show_tables()

    # 2. 执行跨表查询
    # 方式一：完整合并查询
    # result = parser.query(
    #     source_table="table1",       # 源表别名
    #     source_field="ID",           # 源表查询字段
    #     target_table="table2",       # 目标表别名
    #     target_field="ID",           # 目标表匹配字段
    #     return_fields=["Name", "Value"],  # 需要返回的目标表字段
    #     how="left"                   # 连接方式: left/right/inner/outer
    # )

    # 方式二：类似 VLOOKUP 的查询
    # result = parser.lookup(
    #     source_table="table1",       # 源表别名
    #     source_field="ID",           # 源表查询字段
    #     target_table="table2",       # 目标表别名
    #     target_field="ID",           # 目标表匹配字段
    #     return_field="Name"          # 需要返回的单个字段
    # )

    # 3. 保存结果
    # parser.save_result(result, "output.xlsx")

    print("\n请根据上方注释中的示例，配置您的查询参数")


if __name__ == "__main__":
    main()

