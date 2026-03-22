"""
BOM处理工具主程序 - 工程化版本
"""
import sys
import argparse
from pathlib import Path
import openpyxl
# 添加项目根目录到路径
project_root = Path(__file__).parent
sys.path.insert(0, str(project_root))

from config import config, ConfigManager
from services import ExcelService, BOMProcessor
from handlers import default_registry, ResistorHandler, CapacitorHandler
from models import ProcessingResult


def setup_arguments():
    """设置命令行参数"""
    parser = argparse.ArgumentParser(description='BOM处理工具')
    parser.add_argument('-i', '--input', help='输入文件路径')
    parser.add_argument('-l', '--layer', help='层级文件路径(ZB.xlsx)')
    parser.add_argument('-o', '--output', help='输出文件路径')
    parser.add_argument('-c', '--config', help='配置文件路径(JSON)')
    parser.add_argument('--header-row', type=int, help='表头行号')
    parser.add_argument('--start-row', type=int, help='开始行号')
    parser.add_argument('--end-row', type=int, help='结束行号')
    return parser.parse_args()


def load_configuration(args):
    """加载配置"""
    # 从文件加载
    if args.config:
        config.load_from_file(args.config)
    
    # 从环境变量加载
    config.load_from_env()
    
    # 从命令行参数加载
    if args.input:
        config.paths.source_file = args.input
    if args.layer:
        config.paths.layer_file = args.layer
    if args.output:
        config.paths.output_suffix = args.output
    if args.header_row:
        config.excel.header_row = args.header_row
    if args.start_row:
        config.excel.start_row = args.start_row
    if args.end_row:
        config.excel.end_row = args.end_row


def process_bom():
    """主处理流程"""
    args = setup_arguments()
    load_configuration(args)
    
    print(f"源文件: {config.paths.source_file}")
    print(f"层级文件: {config.paths.layer_file}")
    print(f"输出文件: {config.paths.output_file}")
    
    # 初始化处理器
    processor = BOMProcessor(
        handler_registry=default_registry,
        layer_file=config.paths.layer_file
    )
    
    # 打开Excel
    excel = ExcelService(config.paths.source_file)
    
    try:
        with excel.open() as svc:
            # 读取数据
            print("读取数据...")
            rows_data = svc.iter_rows(
                min_row=config.excel.start_row,
                max_row=config.excel.end_row,
                col_map=config.excel.column_map
            )
            print(f"数据行数: {rows_data[0]}")
            
            # 处理数据
            print("处理数据...")
            processed_rows = processor.process_rows(rows_data)
            
            # 写入结果
            print("写入结果...")
            write_col_idx = openpyxl.utils.column_index_from_string(config.excel.write_col)
            
            validation_errors = []
            
            for row in processed_rows:
                # 写入处理后的规格
                svc.write_cell(
                    row=row.row_number,
                    col=write_col_idx,
                    value=row.processed_spec
                )
                
                # 写入顶层位号
                svc.write_cell(
                    row=row.row_number,
                    col=write_col_idx + 2,
                    value=row.top_designators
                )
                
                # 写入底层位号
                svc.write_cell(
                    row=row.row_number,
                    col=write_col_idx + 3,
                    value=row.bottom_designators
                )
                
                # 验证数量
                error = processor.validate_quantity(row)
                if error:
                    validation_errors.append(error)
            
            # 设置字体
            print("设置格式...")
            svc.set_range_font(
                start_row=config.excel.start_row,
                end_row=config.excel.end_row,
                start_col=1,
                end_col=22
            )
            
            # 启用筛选
            svc.enable_filter(header_row=config.excel.header_row)
            
            # 保存
            output_path = svc.save(config.paths.output_file)
            print(f"完成! 输出文件: {output_path}")
            
            # 报告验证错误
            if validation_errors:
                print("\n数量验证警告:")
                for err in validation_errors[:10]:  # 只显示前10个
                    print(f"  {err}")
                if len(validation_errors) > 10:
                    print(f"  ... 还有 {len(validation_errors) - 10} 个警告")
            
            return ProcessingResult(
                success=True,
                rows_processed=len(processed_rows),
                errors=validation_errors
            )
            
    except Exception as e:
        print(f"处理失败: {e}")
        import traceback
        traceback.print_exc()
        return ProcessingResult(success=False, message=str(e))


def main():
    """入口点"""
    result = process_bom()
    sys.exit(0 if result.success else 1)


if __name__ == '__main__':
    main()