import streamlit as st
import openpyxl
import os
import zipfile
from io import BytesIO
from pathlib import Path

# 页面配置
st.set_page_config(
    page_title="Excel图片批量删除工具",
    page_icon="🗑️",
    layout="wide"
)

# 标题与说明
st.title("🗑️ Excel图片批量删除工具")
st.markdown("### 上传Excel文件（支持批量），一键删除所有图片后下载处理后的文件")
st.markdown("✅ 支持.xlsx格式 | ✅ 批量处理 | ✅ 保留原数据 | ✅ 无需本地安装软件")

def remove_images_from_excel(file_bytes, file_name):
    """
    处理单个Excel文件，删除所有图片
    :param file_bytes: 上传的文件字节流
    :param file_name: 文件名
    :return: 处理后的文件字节流、删除的图片数
    """
    try:
        # 加载Excel文件
        wb = openpyxl.load_workbook(BytesIO(file_bytes))
        total_pics_removed = 0
        
        # 遍历所有工作表删除图片
        for ws in wb.worksheets:
            # 删除图片（_images存储嵌入式图片）
            if hasattr(ws, '_images'):
                total_pics_removed += len(ws._images)
                ws._images = []
            # 删除绘图对象（兼容其他图片存储方式）
            if hasattr(ws, '_drawing') and ws._drawing:
                ws._drawing = None
        
        # 保存处理后的文件到字节流
        output = BytesIO()
        wb.save(output)
        output.seek(0)
        wb.close()
        
        return output, total_pics_removed
    except Exception as e:
        st.error(f"处理文件 {file_name} 失败：{str(e)}")
        return None, 0

def zip_files(file_dict):
    """
    将多个处理后的文件打包成ZIP
    :param file_dict: {文件名: 文件字节流}
    :return: ZIP字节流
    """
    zip_buffer = BytesIO()
    with zipfile.ZipFile(zip_buffer, "w", zipfile.ZIP_DEFLATED) as zip_file:
        for file_name, file_bytes in file_dict.items():
            zip_file.writestr(file_name, file_bytes.getvalue())
    zip_buffer.seek(0)
    return zip_buffer

# 上传文件区域
uploaded_files = st.file_uploader(
    "选择要处理的Excel文件（可多选）",
    type=["xlsx"],
    accept_multiple_files=True
)

# 处理逻辑
if uploaded_files:
    st.info(f"已上传 {len(uploaded_files)} 个文件，点击下方按钮开始处理")
    
    if st.button("🚀 开始删除所有图片", type="primary"):
        with st.spinner("正在处理文件，请稍候..."):
            processed_files = {}
            total_pics = 0
            
            # 批量处理每个文件
            for idx, file in enumerate(uploaded_files, 1):
                file_bytes = file.read()
                processed_file, pics_removed = remove_images_from_excel(file_bytes, file.name)
                
                if processed_file:
                    processed_files[file.name] = processed_file
                    total_pics += pics_removed
                    st.success(f"[{idx}/{len(uploaded_files)}] {file.name}：删除了 {pics_removed} 张图片")
            
            # 生成下载链接
            if processed_files:
                # 单个文件直接下载，多个文件打包下载
                if len(processed_files) == 1:
                    file_name, file_bytes = list(processed_files.items())[0]
                    st.download_button(
                        label="📥 下载处理后的文件",
                        data=file_bytes,
                        file_name=file_name,
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                    )
                else:
                    zip_bytes = zip_files(processed_files)
                    st.download_button(
                        label="📥 下载所有处理后的文件（ZIP打包）",
                        data=zip_bytes,
                        file_name="excel_processed_no_images.zip",
                        mime="application/zip"
                    )
                
                st.success(f"\n✅ 全部处理完成！总计删除 {total_pics} 张图片")

# 侧边栏说明
with st.sidebar:
    st.markdown("### 使用说明")
    st.markdown("1. 上传1个/多个.xlsx格式Excel文件")
    st.markdown("2. 点击「开始删除所有图片」按钮")
    st.markdown("3. 下载处理后的文件（批量自动打包）")
    st.markdown("---")
    st.markdown("⚠️ 注意：仅支持.xlsx格式，.xls需先转换")
