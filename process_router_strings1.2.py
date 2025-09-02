import openpyxl
from openpyxl.styles import Font
import glob
import re
import os

def read_any_sheet(file_path):
    """
    从 Excel 文件 (.xls or .xlsx) 读取第一个/活动工作表，
    并将其内容作为列表的列表返回。
    使用 xlrd 并覆盖 GBK 编码来处理 .xls 文件。
    """
    lower_file_path = file_path.lower()
    if lower_file_path.endswith('.xlsx'):
        try:
            workbook = openpyxl.load_workbook(file_path)
            sheet = workbook.active
            return [[cell.value for cell in row] for row in sheet.iter_rows()]
        except Exception as e:
            print(f"      - 警告: 使用 openpyxl 读取 {os.path.basename(file_path)} 出错: {e}")
            return None
    elif lower_file_path.endswith('.xls'):
        try:
            import xlrd
        except ImportError:
            print("      - 错误: 需要 'xlrd' 库来读取 .xls 文件。请运行 'pip install xlrd'。")
            return None
        try:
            workbook = xlrd.open_workbook(file_path, encoding_override="gbk")
            sheet = workbook.sheet_by_index(0)
            data = []
            for row_idx in range(sheet.nrows):
                data.append(sheet.row_values(row_idx))
            return data
        except Exception as e:
            print(f"      - 警告: 使用 xlrd 读取 {os.path.basename(file_path)} 出错: {e}")
            return None
    else:
        print(f"      - 警告: 不支持的文件类型: {os.path.basename(file_path)}")
        return None

def add_non_route_sheet(output_file_path):
    try:
        all_files = glob.glob('*应答器位置表*.xlsx')
        transponder_files = [f for f in all_files if not f.startswith('~')]

        if not transponder_files:
            print("信息: 未找到 '应答器位置表.xlsx'。跳过 '非进路' 和 '联锁中断' 工作表的创建。")
            return True # Not an error, just skipping

        print(f"信息: 正在从 {transponder_files[0]} 加载非进路数据...")
        output_workbook = openpyxl.load_workbook(output_file_path)
        source_file_path = transponder_files[0]
        source_workbook = openpyxl.load_workbook(source_file_path)
        
        non_route_data = []
        interlock_interruption_data = []
        sheet_names_to_process = ["下行线", "上行线"]

        for sheet_name in sheet_names_to_process:
            if sheet_name not in source_workbook.sheetnames:
                print(f"警告: 在 {source_file_path} 中未找到工作表 '{sheet_name}'。跳过。")
                continue

            source_sheet = source_workbook[sheet_name]

            headers = [cell.value for cell in source_sheet[2]]
            col_map = {}
            required_cols = ["应答器名称", "设备类型", "用途", "车站名称"]
            for col_name in required_cols:
                if col_name in headers:
                    col_map[col_name] = headers.index(col_name)
                else:
                    print(f"警告: 在 {source_file_path} 的工作表 '{sheet_name}' (第2行) 中未找到列 '{col_name}'。跳过此工作表。")
                    break
            else: 
                for row_idx in range(3, source_sheet.max_row + 1):
                    current_row = {}
                    for col_name, col_idx in col_map.items():
                        current_row[col_name] = source_sheet.cell(row=row_idx, column=col_idx + 1).value

                    device_type = str(current_row.get("设备类型", ""))
                    if "有源" in device_type:
                        purpose = str(current_row.get("用途", ""))
                        transponder_name = str(current_row.get("应答器名称", ""))
                        station_name = str(current_row.get("车站名称", ""))
                        
                        base_info = [transponder_name, device_type, purpose, station_name]
                        if "JZ" in purpose or "FJZ" in purpose:
                            uninit_tsrs_jiekou = f'{transponder_name}_未初始化_联锁TSRS中断_接车口'
                            init_ok_tsrs_jiekou = f'{transponder_name}_初始化_联锁中断_TSRS正常_接车口'
                            init_tsrs_jiekou = f'{transponder_name}_初始化_联锁TSRS中断_接车口'
                            interlock_interruption_data.append(base_info + [uninit_tsrs_jiekou, init_ok_tsrs_jiekou, init_tsrs_jiekou])
                            
                            uninit_tsrs_fakou = f'{transponder_name}_未初始化_联锁TSRS中断_发车口'
                            init_ok_tsrs_fakou = f'{transponder_name}_初始化_联锁中断_TSRS正常_发车口'
                            init_tsrs_fakou = f'{transponder_name}_初始化_联锁TSRS中断_发车口'
                            interlock_interruption_data.append(base_info + [uninit_tsrs_fakou, init_ok_tsrs_fakou, init_tsrs_fakou])
                        elif "CZ" in purpose:
                            uninit_tsrs = f'{transponder_name}_未初始化_联锁TSRS中断'
                            init_ok_tsrs = f'{transponder_name}_初始化_联锁中断_TSRS正常'
                            init_tsrs = f'{transponder_name}_初始化_联锁TSRS中断'
                            interlock_interruption_data.append(base_info + [uninit_tsrs, init_ok_tsrs, init_tsrs])

                        base_row = [transponder_name, device_type, purpose, station_name]
                        if "JZ" in purpose or "FJZ" in purpose:
                            string1_init = f'{transponder_name}__初始化_非进路_发车口'
                            string1_uninit = string1_init.replace("初始化", "未初始化")
                            non_route_data.append(base_row + [string1_init, string1_uninit])
                            
                            string2_init = f'{transponder_name}__初始化_非进路_接车口'
                            string2_uninit = string2_init.replace("初始化", "未初始化")
                            non_route_data.append(base_row + [string2_init, string2_uninit])
                        elif "CZ" in purpose or "DC" in purpose:
                            string1_init = f'{transponder_name}_初始化_非进路'
                            string1_uninit = string1_init.replace("初始化", "未初始化")
                            non_route_data.append(base_row + [string1_init, string1_uninit])
                        elif "DD" in purpose:
                            string1_init = f'{transponder_name}_初始化_非进路_反向运行'
                            string1_uninit = string1_init.replace("初始化", "未初始化")
                            non_route_data.append(base_row + [string1_init, string1_uninit])

        if "联锁中断" in output_workbook.sheetnames:
            del output_workbook["联锁中断"]
        interlock_interruption_sheet = output_workbook.create_sheet(title="联锁中断")
        interlock_interruption_header = ["应答器名称", "设备类型", "用途", "车站名称", "未初始化_联锁TSRS中断", "初始化_联锁中断_TSRS正常", "初始化_联锁TSRS中断"]
        interlock_interruption_sheet.append(interlock_interruption_header)
        for row_to_add in interlock_interruption_data:
            interlock_interruption_sheet.append(row_to_add)

        if not non_route_data:
            print("信息: 没有要为 '非进路' 工作表处理的数据。" )
        else:
            if "非进路" in output_workbook.sheetnames:
                del output_workbook["非进路"]
            non_route_sheet = output_workbook.create_sheet(title="非进路")
            
            new_header = ["应答器名称", "设备类型", "用途", "车站名称", "TCC初始化与CBI通信正常", "TCC未初始化与CBI通信正常"]
            non_route_sheet.append(new_header)
            
            for row_to_add in non_route_data:
                non_route_sheet.append(row_to_add)

        output_workbook.save(output_file_path)
        print("信息: '非进路' 和 '联锁中断' 工作表已成功添加/更新。" )
        return True

    except FileNotFoundError:
        print(f"错误: 找不到输出文件 {output_file_path} 以添加新工作表。" )
        return False
    except Exception as e:
        print(f"创建 '非进路' 工作表时发生错误: {e}")
        return False

def create_speed_limit_range_sheet(output_file_path):
    try:
        tsrs_files = glob.glob('*TCC-TSRS接口表*.xlsx')
        tsrs_files = [f for f in tsrs_files if not f.startswith('~')]
        if not tsrs_files:
            print("信息: 未找到 '*TCC-TSRS接口表*.xlsx'。跳过 '限速范围' 工作表的创建。" )
            return True
        source_file_path = tsrs_files[0]
        print(f"信息: 正在从 {source_file_path} 加载限速数据...")
        source_workbook = openpyxl.load_workbook(source_file_path)
        source_sheet = source_workbook.active

        transponder_data = {"下行线": {}, "上行线": {}}
        transponder_files = glob.glob('*应答器位置表*.xlsx')
        transponder_files = [f for f in transponder_files if not f.startswith('~')]
        if not transponder_files:
            print("警告: 未找到 '*应答器位置表*.xlsx'。无法向 '限速范围' 工作表添加应答器信息。" )
        else:
            transponder_workbook = openpyxl.load_workbook(transponder_files[0])
            for line_name in ["下行线", "上行线"]:
                if line_name in transponder_workbook.sheetnames:
                    sheet = transponder_workbook[line_name]
                    headers = [cell.value for cell in sheet[2]]
                    
                    col_map = {}
                    required_cols = ["应答器名称", "应答器编号", "里程", "用途", "设备类型", "车站名称"]
                    for col_name in required_cols:
                        if col_name in headers:
                            col_map[col_name] = headers.index(col_name)
                        else:
                            print(f"警告: 在应答器文件的 '{line_name}' 工作表中未找到列 '{col_name}'。跳过此工作表。" )
                            break
                    else: 
                        for row in sheet.iter_rows(min_row=3):
                            row_values = [cell.value for cell in row]
                            purpose = str(row_values[col_map["用途"]]) if row_values[col_map["用途"]] else ""
                            dev_type = str(row_values[col_map["设备类型"]]) if row_values[col_map["设备类型"]] else ""
                            
                            if ("JZ" in purpose or "ZJ" in purpose) and "有源" in dev_type:
                                station = str(row_values[col_map["车站名称"]]).strip() if row_values[col_map["车站名称"]] else ""
                                if not station: continue

                                if station not in transponder_data[line_name]:
                                    transponder_data[line_name][station] = []
                                
                                mileage_val = row_values[col_map["里程"]]
                                mileage_digits = "".join(re.findall(r'\d+', str(mileage_val))) if mileage_val is not None else ""

                                transponder_data[line_name][station].append({
                                    "name": row_values[col_map["应答器名称"]],
                                    "id": row_values[col_map["应答器编号"]],
                                    "mileage": mileage_digits,
                                    "purpose": purpose
                                })

        output_workbook = openpyxl.load_workbook(output_file_path)
        if "限速范围" in output_workbook.sheetnames:
            del output_workbook["限速范围"]
        speed_limit_sheet = output_workbook.create_sheet(title="限速范围")
        
        try:
            header_row = [cell.value for cell in source_sheet[1]]
            original_headers = [header_row[0], header_row[1], header_row[4], header_row[6]]
        except IndexError:
            original_headers = ["车站", "行别", "TSRS起始里程", "TSRS终止里程"]

        new_headers = original_headers + ["用途1", "用途2", "应答器名称1", "应答器编号1", "里程1", "应答器名称2", "应答器编号2", "里程2"]
        speed_limit_sheet.append(new_headers)

        for row in source_sheet.iter_rows(min_row=2):
            col_a_val = row[0].value
            col_b_val = row[1].value
            col_e_val = row[4].value
            col_g_val = row[6].value

            col_c_val = "".join(re.findall(r'\d+', str(col_e_val))) if col_e_val is not None else ""
            col_d_val = "".join(re.findall(r'\d+', str(col_g_val))) if col_g_val is not None else ""

            line_sheet_name = "下行线" if "下行" in str(col_b_val) else "上行线"
            station_name = str(col_a_val).strip() if col_a_val else ""
            
            matches = transponder_data.get(line_sheet_name, {}).get(station_name, [])
            
            e_col, f_col = "", ""
            g_col, h_col, i_col = "", "", ""
            j_col, k_col, l_col = "", "", ""

            if len(matches) > 0:
                match1 = matches[0]
                name1 = match1.get("name", "")
                e_col = match1.get("purpose", "")
                g_col = name1.rsplit('-', 1)[0] if '-' in name1 else name1
                h_col = match1.get("id", "")
                i_col = match1.get("mileage", "")

            if len(matches) > 1:
                match2 = matches[1]
                name2 = match2.get("name", "")
                f_col = match2.get("purpose", "")
                j_col = name2.rsplit('-', 1)[0] if '-' in name2 else name2
                k_col = match2.get("id", "")
                l_col = match2.get("mileage", "")

            row_to_write = [col_a_val, col_b_val, col_c_val, col_d_val, e_col, f_col, g_col, h_col, i_col, j_col, k_col, l_col]
            speed_limit_sheet.append(row_to_write)

        output_workbook.save(output_file_path)
        print("信息: '限速范围' 工作表已成功创建/更新。" )
        return True

    except FileNotFoundError:
        print(f"错误: 找不到输出文件 {output_file_path} 以添加新工作表。" )
        return False
    except Exception as e:
        print(f"创建 '限速范围' 工作表时发生错误: {e}")
        return False

def create_station_sheets_by_transponder(route_file_paths, output_file_path):
    try:
        signal_files = glob.glob('*信号数据表*.xlsx')
        if not signal_files:
            print("信息: 未找到 '*信号数据表*.xlsx'。跳过基于重叠检查的车站工作表创建。" )
            return True
        
        print(f"信息: 正在从 {signal_files[0]} 加载信号数据...")
        signal_workbook = openpyxl.load_workbook(signal_files[0], data_only=True)

        station_col_idx = 1
        track_section_col_idx = 6

        station_track_sections_down = {}
        if "下行线正向" in signal_workbook.sheetnames:
            signal_sheet_down = signal_workbook["下行线正向"]
            for row in signal_sheet_down.iter_rows(min_row=3):
                station_name_val = row[station_col_idx].value
                track_section_str = row[track_section_col_idx].value
                if station_name_val and track_section_str:
                    station_name = str(station_name_val).strip()
                    if station_name not in station_track_sections_down:
                        station_track_sections_down[station_name] = set()
                    for section in str(track_section_str).split(','):
                        if section.strip():
                            station_track_sections_down[station_name].add(section.strip())
        else:
            print("警告: 在信号数据文件中未找到 '下行线正向' 工作表。" )

        station_track_sections_up = {}
        if "上行线正向" in signal_workbook.sheetnames:
            signal_sheet_up = signal_workbook["上行线正向"]
            for row in signal_sheet_up.iter_rows(min_row=3):
                station_name_val = row[station_col_idx].value
                track_section_str = row[track_section_col_idx].value
                if station_name_val and track_section_str:
                    station_name = str(station_name_val).strip()
                    if station_name not in station_track_sections_up:
                        station_track_sections_up[station_name] = set()
                    for section in str(track_section_str).split(','):
                        if section.strip():
                            station_track_sections_up[station_name].add(section.strip())
        else:
            print("警告: 在信号数据文件中未找到 '上行线正向' 工作表。" )

        output_workbook = openpyxl.load_workbook(output_file_path)
        if "UU以上进路" not in output_workbook.sheetnames:
            print("信息: 未找到 'UU以上进路' 工作表。无法执行重叠检查。" )
            output_workbook.save(output_file_path)
            return True
            
        uu_sheet = output_workbook["UU以上进路"]
        uu_headers = [cell.value for cell in uu_sheet[1]]
        uu_data = []
        for row in uu_sheet.iter_rows(min_row=2):
            row_data = {uu_headers[i]: cell.value for i, cell in enumerate(row)}
            uu_data.append(row_data)

        transponder_files = [f for f in glob.glob('*应答器位置表*.xlsx') if not f.startswith('~')]
        if not transponder_files:
            print("信息: 未找到 '*应答器位置表*.xlsx'。无法创建车站专属工作表。" )
            return True

        transponder_map = {}
        transponder_workbook = openpyxl.load_workbook(transponder_files[0])
        for sheet_name in ["下行线", "上行线"]:
            if sheet_name in transponder_workbook.sheetnames:
                sheet = transponder_workbook[sheet_name]
                for row in range(2, sheet.max_row + 1):
                    device_type = sheet.cell(row=row, column=5).value
                    if device_type and "有源" in str(device_type):
                        transponder_id = sheet.cell(row=row, column=3).value
                        station_name_val = sheet.cell(row=row, column=7).value
                        if transponder_id and station_name_val:
                            transponder_map[str(transponder_id).strip()] = str(station_name_val).strip()
        
        relevant_stations = set()
        for route_file_path in route_file_paths:
            print(f"    - 从 {os.path.basename(route_file_path)} 提取相关车站..." )
            sheet_data = read_any_sheet(route_file_path)
            if not sheet_data or len(sheet_data) < 3:
                continue
            
            headers_row2 = sheet_data[1]
            transponder_col_idx = -1
            for i, header in enumerate(headers_row2):
                if header and ("应答器" in str(header) and "编号" in str(header)):
                        transponder_col_idx = i
                        break
            
            if transponder_col_idx == -1:
                print(f"      - 警告: 在 {os.path.basename(route_file_path)} 中找不到 '应答器编号' 列。" )
                continue

            for row_idx in range(3, len(sheet_data)):
                row_values = sheet_data[row_idx]
                if transponder_col_idx < len(row_values):
                    cell_value = row_values[transponder_col_idx]
                    transponder_id_from_route = str(cell_value).strip() if cell_value else ""
                    if transponder_id_from_route in transponder_map:
                        station_name = transponder_map[transponder_id_from_route]
                        relevant_stations.add(station_name)

        red_font = Font(color="FF0000")
        print(f"信息: 根据 {len(relevant_stations)} 个相关车站创建工作表: {', '.join(sorted(list(relevant_stations))) if relevant_stations else '无'}")
        for station_name in relevant_stations:
            if station_name in output_workbook.sheetnames:
                del output_workbook[station_name]
            station_sheet = output_workbook.create_sheet(title=station_name)
            station_sheet.append(["进路报文解析文件名称", "应答器编号", "联锁进路编号", "联锁办理按钮", "始端信号机名称", "终端信号机名称", "重叠区段", "源文件"])

            downlink_overlaps_found = False
            signal_track_sections_down_station = station_track_sections_down.get(station_name, set())
            if signal_track_sections_down_station:
                for uu_row in uu_data:
                    transponder_id = uu_row.get("应答器编号")
                    row_station = transponder_map.get(str(transponder_id).strip()) if transponder_id else None
                    if row_station == station_name:
                        uu_track_section_str = uu_row.get("轨道区段", "")
                        if uu_track_section_str:
                            uu_sections = {s.strip() for s in str(uu_track_section_str).split(',') if s.strip()}
                            overlap = uu_sections.intersection(signal_track_sections_down_station)
                            if overlap:
                                new_row = [
                                    uu_row.get("进路报文解析文件名称"), uu_row.get("应答器编号"),
                                    uu_row.get("联锁进路编号"), uu_row.get("联锁办理按钮"),
                                    uu_row.get("始端信号机名称"), uu_row.get("终端信号机名称"),
                                    ", ".join(sorted(list(overlap))),
                                    uu_row.get("源文件")
                                ]
                                station_sheet.append(new_row)
                                downlink_overlaps_found = True
            
            signal_track_sections_up_station = station_track_sections_up.get(station_name, set())
            if signal_track_sections_up_station:
                if downlink_overlaps_found:
                    separator_row_idx = station_sheet.max_row + 1
                    station_sheet.cell(row=separator_row_idx, column=1, value="上行线重叠进路如下").font = red_font

                for uu_row in uu_data:
                    transponder_id = uu_row.get("应答器编号")
                    row_station = transponder_map.get(str(transponder_id).strip()) if transponder_id else None
                    if row_station == station_name:
                        uu_track_section_str = uu_row.get("轨道区段", "")
                        if uu_track_section_str:
                            uu_sections = {s.strip() for s in str(uu_track_section_str).split(',') if s.strip()}
                            overlap = uu_sections.intersection(signal_track_sections_up_station)
                            if overlap:
                                new_row = [
                                    uu_row.get("进路报文解析文件名称"), uu_row.get("应答器编号"),
                                    uu_row.get("联锁进路编号"), uu_row.get("联锁办理按钮"),
                                    uu_row.get("始端信号机名称"), uu_row.get("终端信号机名称"),
                                    ", ".join(sorted(list(overlap))),
                                    uu_row.get("源文件")
                                ]
                                station_sheet.append(new_row)

        output_workbook.save(output_file_path)
        print("信息: 已成功创建/更新带有重叠检查的车站专属工作表。" )
        return True

    except Exception as e:
        print(f"错误: 创建车站专属工作表时发生错误: {e}")
        print("---")
        print("错误排查建议:")
        print("1. 请检查错误信息中提到的文件是否存在，例如 '信号数据表.xlsx'。" )
        print("2. 如果文件存在，它可能已损坏或格式不正确。请尝试用 Microsoft Excel 等程序打开它，然后选择 '另存为'，以一个新的文件名保存。这通常能修复文件内部的 XML 结构错误。" )
        print("3. 确认 'openpyxl' 库已正确安装 (在命令行运行: pip install openpyxl)。" )
        print("---")
        return False

def main():
    """
    主函数，用于处理所有进路信息表并生成最终的Excel文件。
    """
    input_files = glob.glob('*进路信息表*.xls*')
    input_files = [f for f in input_files if not f.startswith('~')]

    if not input_files:
        print("错误: 在当前目录中找不到 '*进路信息表*.xls' 或 '*进路信息表*.xlsx' 文件。" )
        input("\n按 Enter 键退出...")
        return

    output_excel_file_path = "generated_route_strings.xlsx"
    
    all_output_data = []
    all_ce_tong_data = []

    print(f"找到 {len(input_files)} 个进路信息表文件，开始处理...")

    for file_path in input_files:
        print(f"  - 正在读取: {os.path.basename(file_path)}")
        sheet_data = read_any_sheet(file_path)
        if not sheet_data or len(sheet_data) < 4:
            print(f"      - 警告: 文件 {os.path.basename(file_path)} 为空或格式不正确，已跳过。" )
            continue

        try:
            headers_row2 = sheet_data[1]
            headers_row3 = sheet_data[2]

            col_map = {}
            for i, header in enumerate(headers_row2):
                header_str = str(header) if header is not None else ""
                if "联锁进路" in header_str and "编号" in header_str:
                    col_map["联锁进路号"] = i
                elif "始端信号机" in header_str:
                    col_map["始端信号机"] = i
                elif "终端信号机" in header_str:
                    col_map["终端信号机"] = i
                elif "应答器" in header_str and "编号" in header_str:
                    col_map["应答器编号"] = i
                elif "备注" in header_str:
                    col_map["备注"] = i
                elif "进路类型" in header_str:
                    col_map["进路类型"] = i
                elif header_str == "进路":
                    col_map["进路"] = i
                elif "轨道区段" in header_str:
                    col_map["轨道区段"] = i
            
            if len(headers_row3) > 6 and headers_row3[6] == "最高码序":
                col_map["最高码序"] = 6

            for row_idx in range(3, len(sheet_data)):
                row_values = sheet_data[row_idx]

                def get_val(key):
                    idx = col_map.get(key)
                    if idx is not None and idx < len(row_values) and row_values[idx] is not None:
                        return str(row_values[idx])
                    return ""

                interlocking_route_num = get_val("联锁进路号")

                if not interlocking_route_num:
                    print(f"      - 信息: 在第 {row_idx + 1} 行检测到空的 '联锁进路号'，停止处理当前工作表。" )
                    break

                start_signal = get_val("始端信号机")
                max_code_seq = get_val("最高码序")
                end_signal = get_val("终端信号机")
                transponder_num = get_val("应答器编号")
                remarks = get_val("备注")
                route_type = get_val("进路类型")
                jin_lu = get_val("进路")
                gui_dao_qu_duan = get_val("轨道区段")

                transponder_part = transponder_num
                parts = transponder_num.split('-', 3)
                if len(parts) == 4:
                    transponder_part = parts[3]
                
                generated_string = f'{interlocking_route_num}_{start_signal}({max_code_seq})_{end_signal}_{transponder_part}'
                if "变更" in remarks:
                    generated_string += "_变更"
                uninitialized_string = generated_string + "_未初始化"
                
                interlocking_button = ""
                if "发车" in route_type:
                    interlocking_button = f'{start_signal} {end_signal}'
                    if "变更" in remarks:
                        interlocking_button = f'{start_signal} 变更 {end_signal}'
                elif "接车" in route_type:
                    modified_end_signal = end_signal
                    if end_signal.startswith('X'):
                        modified_end_signal = 'S' + end_signal[1:]
                    elif end_signal.startswith('S'):
                        modified_end_signal = 'X' + end_signal[1:]
                    interlocking_button = f'{start_signal} {modified_end_signal}'
                    if "变更" in remarks:
                        interlocking_button = f'{start_signal} 变更 {modified_end_signal}'

                all_output_data.append([generated_string, uninitialized_string, transponder_num, interlocking_route_num, interlocking_button, jin_lu, gui_dao_qu_duan, start_signal, end_signal, os.path.basename(file_path)])

                if "发车" in route_type and any(char.isdigit() for char in transponder_num):
                    modified_start_signal = start_signal
                    if start_signal.startswith('X'):
                        modified_start_signal = 'S' + start_signal[1:]
                    elif start_signal.startswith('S'):
                        modified_start_signal = 'X' + start_signal[1:]
                    
                    ce_tong_transponder = f"B{modified_start_signal}"
                    ce_tong_message_name = f'{interlocking_route_num}_发车_{start_signal}_{end_signal}_侧通_{ce_tong_transponder}'
                    uninitialized_ce_tong_message = f'{ce_tong_message_name}_未初始化'
                    all_ce_tong_data.append([interlocking_route_num, interlocking_button, ce_tong_transponder, transponder_num, ce_tong_message_name, uninitialized_ce_tong_message, os.path.basename(file_path)])

        except Exception as e:
            print(f"    - 警告: 处理文件 {os.path.basename(file_path)} 时发生逻辑错误: {e}")
            continue
    
    print("\n所有文件数据读取完毕，开始生成Excel文件...")
    
    output_workbook = openpyxl.Workbook()
    output_workbook.remove(output_workbook.active)

    output_sheet = output_workbook.create_sheet(title="进路")
    output_sheet.append(["进路报文解析文件名称", "未初始化进路报文", "应答器编号", "联锁进路编号", "联锁办理按钮", "始端信号机名称", "终端信号机名称", "源文件"])
    for row_data in all_output_data:
        output_sheet.append([row_data[0], row_data[1], row_data[2], row_data[3], row_data[4], row_data[7], row_data[8], row_data[9]])

    ce_tong_sheet = output_workbook.create_sheet(title="侧通")
    ce_tong_sheet.append(["联锁进路编号", "联锁办理按钮", "侧通应答器", "应答器编号", "侧通报文名称", "未初始化侧通报文", "源文件"])
    for row_data in all_ce_tong_data:
        ce_tong_sheet.append(row_data)

    side_area_header = ["应答器编号", "联锁进路编号", "联锁办理按钮", "进路报文解析文件名称", "侧区名称", "限速等级", "侧区限速报文解析文件名称", "进路", "轨道区段", "源文件"]
    xia_xing_ce_qu_sheet = output_workbook.create_sheet(title="下行侧区")
    xia_xing_ce_qu_sheet.append(side_area_header)
    shang_xing_ce_qu_sheet = output_workbook.create_sheet(title="上行侧区")
    shang_xing_ce_qu_sheet.append(side_area_header)
    te_shu_ce_qu_sheet = output_workbook.create_sheet(title="特殊侧区")
    te_shu_ce_qu_sheet.append(side_area_header)

    xia_xing_row_index = 2
    shang_xing_row_index = 2
    te_shu_row_index = 2

    for row_data in all_output_data:
        if any(char.isdigit() for char in row_data[2]):
            gui_dao_qu_duan_raw = row_data[6]
            processed_gui_dao_qu_duan = ""
            if gui_dao_qu_duan_raw:
                items = gui_dao_qu_duan_raw.split(',')
                extracted_names = [item.split('\\')[3] for item in items if len(item.split('\\')) > 3]
                processed_gui_dao_qu_duan = ",".join(extracted_names)
            
            xia_xing_formula = f'=D{xia_xing_row_index}&"_"&E{xia_xing_row_index}&"_"&F{xia_xing_row_index}'
            xia_xing_ce_qu_sheet.append([row_data[2], row_data[3], row_data[4], row_data[0], "侧区3", "45", xia_xing_formula, row_data[5], processed_gui_dao_qu_duan, row_data[9]])
            xia_xing_row_index += 1
            
            shang_xing_formula = f'=D{shang_xing_row_index}&"_"&E{shang_xing_row_index}&"_"&F{shang_xing_row_index}'
            shang_xing_ce_qu_sheet.append([row_data[2], row_data[3], row_data[4], row_data[0], "侧区4", "45", shang_xing_formula, row_data[5], processed_gui_dao_qu_duan, row_data[9]])
            shang_xing_row_index += 1
            
            te_shu_formula = f'=D{te_shu_row_index}&"_"&E{te_shu_row_index}&"_"&F{te_shu_row_index}'
            te_shu_ce_qu_sheet.append([row_data[2], row_data[3], row_data[4], row_data[0], "侧区5", "45", te_shu_formula, row_data[5], processed_gui_dao_qu_duan, row_data[9]])
            te_shu_row_index += 1

    ce_xiang_jin_lu_sheet = output_workbook.create_sheet(title="UU以上进路")
    ce_xiang_jin_lu_sheet.append(["进路报文解析文件名称", "应答器编号", "联锁进路编号", "联锁办理按钮", "始端信号机名称", "终端信号机名称", "轨道区段", "源文件"])
    for row_data in all_output_data:
        generated_string = row_data[0]
        match = re.search(r'\((.*?)\)', generated_string)
        if match and "UU" in match.group(1):
            gui_dao_qu_duan_raw = row_data[6]
            processed_gui_dao_qu_duan = ""
            if gui_dao_qu_duan_raw:
                items = gui_dao_qu_duan_raw.split(',')
                extracted_names = [item.split('\\')[3] for item in items if len(item.split('\\')) > 3]
                processed_gui_dao_qu_duan = ",".join(extracted_names)
            
            ce_xiang_jin_lu_sheet.append([row_data[0], row_data[2], row_data[3], row_data[4], row_data[7], row_data[8], processed_gui_dao_qu_duan, row_data[9]])

    print(f"主数据工作表生成完毕，正在保存到 {output_excel_file_path}...")
    try:
        output_workbook.save(output_excel_file_path)
        print("文件保存成功。" )
    except Exception as e:
        print(f"错误: 保存文件 {output_excel_file_path} 失败: {e}")
        return

    print("\n开始添加附加信息工作表...")
    
    results = {
        "非进路/联锁中断": add_non_route_sheet(output_excel_file_path),
        "车站专属工作表": create_station_sheets_by_transponder(input_files, output_excel_file_path),
        "限速范围": create_speed_limit_range_sheet(output_excel_file_path)
    }
    
    print("\n--- 处理结果摘要 ---")
    successful_tasks = [name for name, success in results.items() if success]
    failed_tasks = [name for name, success in results.items() if not success]

    if successful_tasks:
        print(f"成功完成的任务: {', '.join(successful_tasks)}")
    if failed_tasks:
        print(f"失败的任务: {', '.join(failed_tasks)}")
        print("处理完成，但期间出现一个或多个错误。请检查上面的日志获取详细的错误信息和建议。" )
        input("\n按 Enter 键退出...")
    else:
        print("所有处理任务已成功完成。" )


if __name__ == "__main__":
    main()