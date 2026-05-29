from flask import Flask, request, jsonify
import json
import os
import tempfile
import urllib.request
import zipfile
from io import BytesIO
from pptx import Presentation

app = Flask(__name__)

def fill_placeholder(shape, instruction):
    """填充一个占位符"""
    if instruction.get("type") == "table":
        table_data = instruction.get("table_data", [])
        if not shape.has_table:
            return 0
        table = shape.table
        rows_fill = min(len(table_data), len(table.rows))
        cols_fill = min(len(table_data[0]) if table_data else 0, len(table.columns))
        filled = 0
        for r in range(rows_fill):
            for c in range(cols_fill):
                cell = table.cell(r, c)
                cell.text = str(table_data[r][c])
                filled += 1
        for r in range(rows_fill, len(table.rows)):
            for c in range(len(table.columns)):
                table.cell(r, c).text = ""
        return filled
    else:
        shape.text = str(instruction.get("text", ""))
        return 1

def generate_single_ppt(template_bytes, data_items, date_str):
    """生成单个PPT文件，返回文件字节和临时路径"""
    template_fd, template_path = tempfile.mkstemp(suffix='.pptx')
    os.close(template_fd)
    with open(template_path, 'wb') as f:
        f.write(template_bytes)
    
    prs = Presentation(template_path)
    
    success_count = 0
    for item in data_items:
        slide_idx = item.get("slide", 0)
        ph_idx = item.get("placeholder", 0)
        try:
            slide = prs.slides[slide_idx]
            shape = slide.placeholders[ph_idx]
            fill_placeholder(shape, item)
            success_count += 1
        except Exception as e:
            print(f"填充失败: {date_str} slide={slide_idx}, ph={ph_idx}, error={e}")
    
    print(f"[{date_str}] 成功填充 {success_count}/{len(data_items)} 个占位符")
    
    output_fd, output_path = tempfile.mkstemp(suffix='.pptx')
    os.close(output_fd)
    prs.save(output_path)
    
    with open(output_path, 'rb') as f:
        ppt_bytes = f.read()
    
    os.unlink(template_path)
    os.unlink(output_path)
    
    return ppt_bytes

def generate_ppt_zip(template_url, data):
    """下载模板，为每天生成PPT，返回ZIP文件字节"""
    # 下载模板
    with urllib.request.urlopen(template_url) as resp:
        template_bytes = resp.read()
    
    # 解析数据
    if isinstance(data, str):
        data = json.loads(data)
    
    zip_buffer = BytesIO()
    
    with zipfile.ZipFile(zip_buffer, 'w', zipfile.ZIP_DEFLATED) as zip_file:
        if isinstance(data, dict):
            # 遍历所有日期（支持1天、5天、任意天数）
            for date_str, items in data.items():
                if isinstance(items, list) and len(items) > 0:
                    print(f"正在生成 {date_str} 的PPT...")
                    ppt_bytes = generate_single_ppt(template_bytes, items, date_str)
                    filename = f"{date_str}_菜单.pptx"
                    zip_file.writestr(filename, ppt_bytes)
                else:
                    print(f"跳过 {date_str}：数据无效")
        elif isinstance(data, list):
            # 单天数据兼容
            ppt_bytes = generate_single_ppt(template_bytes, data, "菜单")
            zip_file.writestr("菜单.pptx", ppt_bytes)
        else:
            raise ValueError("数据格式错误，应为字典或数组")
    
    zip_buffer.seek(0)
    return zip_buffer.getvalue()

@app.route('/health', methods=['GET'])
def health():
    return jsonify({"status": "ok"})

@app.route('/generate', methods=['POST'])
def generate():
    try:
        body = request.get_json()
        template_url = body.get('template_url')
        data = body.get('data')
        
        if not template_url:
            return jsonify({"error": "缺少参数: template_url"}), 400
        if not data:
            return jsonify({"error": "缺少参数: data"}), 400
        
        zip_bytes = generate_ppt_zip(template_url, data)
        
        return zip_bytes, 200, {
            'Content-Type': 'application/zip',
            'Content-Disposition': 'attachment; filename=menus.zip'
        }
    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({"error": str(e)}), 500

if __name__ == '__main__':
    app.run(host='0.0.0.0', port=8080)