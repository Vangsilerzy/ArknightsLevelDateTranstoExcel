import json
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.comments import Comment
import os
import glob

# 定义地形颜色映射
TERRAIN_COLORS = {
    "tile_forbidden": "000000",  # 黑色 - 不可通行
    "tile_start": "FF0000",     # 红色 - 起点
    "tile_floor": "D9D9D9",     # 浅灰色 - 不可部署地面
    "tile_wall": "F79646",      # 深橙色 - 高台
    "tile_road": "FDE9D9",      # 浅橙色 - 道路
    "tile_end": "33CCFF",       # 蓝色 - 终点
    "tile_fence_bound": "FFFF99" # 浅黄色 - 围墙
}

# 公共函数：创建带样式的标题行
def create_header_row(ws, headers, fill_color="DDDDDD", font_color=None):
    ws.append(headers)
    bold_font = Font(bold=True, color=font_color) if font_color else Font(bold=True)
    
    for col in range(1, len(headers) + 1):
        cell = ws.cell(row=ws.max_row, column=col)
        cell.font = bold_font
        cell.fill = PatternFill(start_color=fill_color, end_color=fill_color, fill_type="solid")
        cell.border = Border(
            left=Side(style='thin'), 
            right=Side(style='thin'), 
            top=Side(style='thin'), 
            bottom=Side(style='thin')
        )
    return ws.max_row

# 公共函数：格式化路线信息
def format_route_info(route):
    if not route:
        return "N/A", "N/A", ["路线缺失"]
    
    start_pos = f"({route['startPosition']['row']}, {route['startPosition']['col']})"
    end_pos = f"({route['endPosition']['row']}, {route['endPosition']['col']})"
    
    checkpoints = []
    for cp in route["checkpoints"]:
        if cp["type"] == "MOVE":
            pos = f"({cp['position']['row']}, {cp['position']['col']})"
            checkpoints.append(f"移至 {pos}")
        elif cp["type"] == "WAIT_FOR_SECONDS":
            checkpoints.append(f"等待 {cp['time']}秒")
    
    return start_pos, end_pos, "; ".join(checkpoints)

# 公共函数：生成敌人生成路线工作表
def generate_enemy_route_sheet(wb, sheet_name, data, enemy_replace_map=None, title_style=None):
    ws = wb.create_sheet(sheet_name)
    headers = ["波次", "敌人ID", "敌人名称", "等级", "生成时间点", "起点", "终点", "检查点序列"]
    create_header_row(ws, headers, **title_style)
    
    # 获取敌人数据库引用
    enemy_db = {e["id"]: e["level"] for e in data["enemyDbRefs"]}
    routes = {i: route for i, route in enumerate(data["routes"])}
    total_time = 0.0  # 全局时间线
    
    for wave_idx, wave in enumerate(data["waves"]):
        total_time += wave["preDelay"]  # 波次开始前的延迟
        
        for fragment in wave["fragments"]:
            total_time += fragment["preDelay"]  # 片段开始前的延迟
            max_spawn_time = total_time
            
            for action in fragment["actions"]:
                if action["actionType"] != "SPAWN":
                    continue
                
                for i in range(action["count"]):
                    spawn_time = total_time + action["preDelay"] + i * action["interval"]
                    if spawn_time > max_spawn_time:
                        max_spawn_time = spawn_time
                    
                    # 获取路线信息
                    route = routes.get(action["routeIndex"])
                    start_pos, end_pos, checkpoints = format_route_info(route)
                    
                    # 应用敌人替换规则
                    enemy_id = action["key"]
                    if enemy_replace_map and enemy_id in enemy_replace_map:
                        enemy_id = enemy_replace_map[enemy_id]
                    
                    # 添加数据行
                    enemy_name = enemy_id.split("_", 2)[-1].replace("_", " ").title()
                    ws.append([
                        wave_idx + 1,
                        enemy_id,
                        enemy_name,
                        enemy_db.get(enemy_id, 0),
                        f"{spawn_time:.1f}",
                        start_pos,
                        end_pos,
                        checkpoints
                    ])
            
            total_time = max_spawn_time  # 更新全局时间
        
        total_time += wave["postDelay"]  # 波次结束后的延迟
        
        # 在波次之间添加空行
        if wave_idx < len(data["waves"]) - 1:
            ws.append([])
    
    # 设置列宽和冻结标题行
    col_widths = [8, 25, 25, 8, 12, 12, 12, 60]
    for i, width in enumerate(col_widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = width
    ws.freeze_panes = "A2"
    
    return ws

def parse_json_to_excel(json_path, excel_path):
    # 加载JSON数据
    with open(json_path, 'r', encoding='utf-8') as f:
        data = json.load(f)
    
    # 创建Excel工作簿
    wb = openpyxl.Workbook()
    
    # ====================
    # 工作表1: 地图信息
    # ====================
    ws_map = wb.active
    ws_map.title = "地图信息"
    
    # 获取地图数据
    map_data = data["mapData"]["map"]
    tiles = data["mapData"]["tiles"]
    rows, cols = len(map_data), len(map_data[0]) if map_data else 0
    
    # 反转行顺序（解决行号方向问题）
    reversed_map_data = list(reversed(map_data))
    
    # 创建地图标题
    title_cell = ws_map.cell(row=1, column=1, value=f"关卡地图 ({rows}行×{cols}列)")
    ws_map.merge_cells(start_row=1, start_column=1, end_row=1, end_column=cols+1)
    title_cell.font = Font(bold=True, size=14)
    title_cell.alignment = Alignment(horizontal='center')
    
    # 添加列标题
    col_headers = [f"列 {j}" for j in range(cols)]
    ws_map.append([""] + col_headers)
    
    # 设置列宽为5个字符宽度
    for col in range(1, cols + 2):
        ws_map.column_dimensions[get_column_letter(col)].width = 5
    
    # 填充地图数据
    for i in range(rows):
        actual_row = rows - 1 - i  # 实际行号
        row_num = i + 3
        ws_map.cell(row=row_num, column=1, value=f"行 {actual_row}")
        ws_map.row_dimensions[row_num].height = 30 # 设置行高
        
        for j in range(cols):
            cell = ws_map.cell(row=row_num, column=j+2)
            tile_info = tiles[reversed_map_data[i][j]]
            tile_key = tile_info["tileKey"]
            
            cell.value = f"{actual_row},{j}"
            if tile_key in TERRAIN_COLORS:
                color = TERRAIN_COLORS[tile_key]
                cell.fill = PatternFill(start_color=color, end_color=color, fill_type="solid")
            
            # 添加地形类型提示
            terrain_info = (
                f"类型: {tile_key}\n"
                f"高度: {tile_info['heightType']}\n"
                f"可建造: {tile_info['buildableType']}\n"
                f"通行: {tile_info['passableMask']}"
            )
            cell.comment = Comment(terrain_info, "Terrain Info")
    
    # ====================
    # 工作表2: 核心参数
    # ====================
    ws_params = wb.create_sheet("核心参数")
    
    # 添加标题
    ws_params.append(["关卡核心参数"])
    ws_params.merge_cells('A1:B1')
    ws_params['A1'].font = Font(bold=True, size=14)
    ws_params['A1'].alignment = Alignment(horizontal='center')
    
    # 添加参数
    options = data["options"]
    params = [
        ["角色上限", options["characterLimit"]],
        ["生命值", options["maxLifePoint"]],
        ["初始费用", options["initialCost"]],
        ["最大费用", options["maxCost"]],
        ["费用增长时间", f"{options['costIncreaseTime']}秒"],
        ["移动倍率", options["moveMultiplier"]],
        ["转向启用", "是" if options["steeringEnabled"] else "否"],
        ["训练关卡", "是" if options["isTrainingLevel"] else "否"],
        ["困难训练", "是" if options["isHardTrainingLevel"] else "否"],
        ["预选卡牌", "是" if options["isPredefinedCardsSelectable"] else "否"],
        ["最大时间", "无限制" if options["maxPlayTime"] == -1.0 else f"{options['maxPlayTime']}秒"],
        ["禁用功能", options["functionDisableMask"]],
        ["BGM", data["bgmEvent"]]
    ]
    
    # 安全地添加战争迷雾参数
    war_fog = "禁用"
    if "configBlackBoard" in options and options["configBlackBoard"] is not None:
        # 检查是否有足够的元素
        if len(options["configBlackBoard"]) > 20:
            war_fog = "启用" if options["configBlackBoard"][20]["value"] == 1.0 else "禁用"
    params.insert(12, ["战争迷雾", war_fog])
    
    ws_params.append(["参数名称", "值"])
    for param in params:
        ws_params.append(param)
    
    # 添加突袭难度信息
    ws_params.append([])
    ws_params.append(["突袭难度参数"])
    ws_params.merge_cells(f'A{ws_params.max_row}:B{ws_params.max_row}')
    ws_params.cell(row=ws_params.max_row, column=1).font = Font(bold=True, color="FF0000")
    
    # 收集突袭难度符文
    challenge_runes = [rune for rune in data.get("runes", []) if rune.get("difficultyMask") == "FOUR_STAR"]
    challenge_params = []
    enemy_replace_map = {}
    
    for rune in challenge_runes:
        key = rune["key"]
        if key == "global_lifepoint":
            value = int(rune["blackboard"][0]["value"])
            challenge_params.append(["生命值减少", f"{options['maxLifePoint']} → {value}"])
        elif key == "enemy_attribute_mul":
            attrs = {bb["key"]: bb["value"] for bb in rune["blackboard"]}
            attack_bonus = (attrs.get('atk', 1.0) * 100 - 100)
            defense_bonus = (attrs.get('def', 1.0) * 100 - 100)
            hp_bonus = (attrs.get('max_hp', 1.0) * 100 - 100)
            
            challenge_params.append(["敌人属性增强", 
                f"攻击: +{attack_bonus:.0f}%, "
                f"防御: +{defense_bonus:.0f}%, "
                f"生命: +{hp_bonus:.0f}%"])
        elif key == "level_enemy_replace":
            from_enemy = rune["blackboard"][0]["valueStr"]
            to_enemy = rune["blackboard"][1]["valueStr"]
            challenge_params.append(["敌人替换", f"{from_enemy} → {to_enemy}"])
            enemy_replace_map[from_enemy] = to_enemy
    
    if not challenge_params:
        challenge_params.append(["无突袭难度设置", ""])
    
    for param in challenge_params:
        ws_params.append(param)
    
    # 设置列宽
    ws_params.column_dimensions['A'].width = 20
    ws_params.column_dimensions['B'].width = 30
    
    # ====================
    # 工作表3: 敌人生成路线
    # ====================
    generate_enemy_route_sheet(
        wb, 
        "敌人生成路线", 
        data,
        title_style={"fill_color": "DDDDDD"}
    )
    
    # ====================
    # 工作表4: 敌人生成路线（突袭）
    # ====================
    if enemy_replace_map:  # 只在有突袭敌人替换时创建
        generate_enemy_route_sheet(
            wb, 
            "敌人生成路线（突袭）", 
            data,
            enemy_replace_map,
            title_style={"fill_color": "FFDDDD", "font_color": "FF0000"}
        )
    
    # 保存Excel文件
    wb.save(excel_path)
    print(f"Excel文件已生成: {excel_path}")

# 生成唯一的文件名（避免覆盖）
def get_unique_filename(base_path):
    # 如果文件不存在，直接返回原路径
    if not os.path.exists(base_path):
        return base_path
    
    # 分离文件名和扩展名
    dir_name = os.path.dirname(base_path)
    base_name, ext = os.path.splitext(os.path.basename(base_path))
    
    # 尝试添加序号
    counter = 1
    while True:
        new_name = f"{base_name}_{counter}{ext}"
        new_path = os.path.join(dir_name, new_name)
        if not os.path.exists(new_path):
            return new_path
        counter += 1

# 批量处理JSON文件
def batch_process_json_files(input_dir="input", output_dir="output", pattern="*.json"):
    # 确保输入和输出目录存在
    if not os.path.exists(input_dir):
        os.makedirs(input_dir)
        print(f"创建输入目录: {input_dir}")
    
    if not os.path.exists(output_dir):
        os.makedirs(output_dir)
        print(f"创建输出目录: {output_dir}")
    
    # 构建完整的文件搜索路径
    search_path = os.path.join(input_dir, pattern)
    
    # 获取匹配的文件列表
    json_files = glob.glob(search_path)
    
    if not json_files:
        print(f"未找到匹配的JSON文件: {search_path}")
        return
    
    print(f"找到 {len(json_files)} 个JSON文件待处理...")
    
    # 处理每个文件
    for json_file in json_files:
        # 生成输出文件名
        base_name = os.path.splitext(os.path.basename(json_file))[0]
        excel_name = f"{base_name}_analysis.xlsx"
        excel_path = os.path.join(output_dir, excel_name)
        
        # 确保文件名唯一
        unique_excel_path = get_unique_filename(excel_path)
        
        # 处理文件
        try:
            print(f"处理中: {json_file} → {unique_excel_path}")
            parse_json_to_excel(json_file, unique_excel_path)
        except Exception as e:
            print(f"处理文件 {json_file} 时出错: {str(e)}")



"""
1. 默认设置：
   - 输入文件夹: 当前目录下的 'input' 文件夹
   - 输出文件夹: 当前目录下的 'output' 文件夹
   - 文件模式: 所有JSON文件 (*.json)

2. 使用步骤：
   a) 在脚本同目录下创建 'input' 文件夹（如不存在）
   b) 将JSON关卡文件放入 'input' 文件夹
   c) 运行脚本
   d) 生成的Excel文件将在 'output' 文件夹中

3. 自定义选项：
   batch_process_json_files(
       input_dir="自定义输入路径",   # 指定输入文件夹
       output_dir="自定义输出路径",  # 指定输出文件夹
       pattern="level_*.json"      # 指定文件匹配模式
   )

4. 文件命名：
   - 输入文件: 任意名称的JSON文件
   - 输出文件: [原文件名]_analysis.xlsx
   - 避免覆盖: 自动添加序号（如 analysis_1.xlsx）

5. 示例：
   # 处理所有JSON文件
   batch_process_json_files()
   
   # 只处理以'level_'开头的JSON文件
   batch_process_json_files(pattern="level_*.json")
   
   # 自定义输入输出路径
   batch_process_json_files(
       input_dir="my_levels",
       output_dir="analysis_results"
   )
"""


if __name__ == "__main__":
    # 默认设置：输入文件夹为"input"，输出文件夹为"output"
    batch_process_json_files()