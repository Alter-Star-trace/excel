# app.py - Streamlit网页主文件（适配移动端，修复key重复错误）
import streamlit as st
import os
import tempfile
from datetime import datetime
from core_excel import process_excel  # 导入核心数据处理模块

# -------------------------- 页面基础配置（移动端适配关键） --------------------------
st.set_page_config(
    page_title="舟山表格批处理工具",  # 网页标题（移动端浏览器标签显示）
    page_icon="📊",  # 网页图标
    layout="centered",  # 居中布局（适配移动端窄屏）
    initial_sidebar_state="collapsed"  # 折叠侧边栏（移动端更简洁）
)

# -------------------------- 页面标题与说明 --------------------------
st.title("📊 舟山表格批处理工具（移动端适配版）")
st.markdown("---")  # 分隔线（提升移动端可读性）
st.caption("提示：支持上传Excel模板和数据文件，处理完成后可直接下载结果，保留原始格式和公式")

# -------------------------- 1. 模板文件上传（对应桌面端的模板选择） --------------------------
st.subheader("1. 上传模板文件（舟山达成追踪表.xlsx）")
template_file = st.file_uploader(
    label="选择模板文件",
    type=["xlsx"],  # 仅允许上传xlsx文件
    key="template",
    help="请上传「舟山达成追踪表.xlsx」，将保留所有原始格式和公式"
)

# -------------------------- 2. 数据文件上传（对应桌面端的数据选择，支持移动端上传） --------------------------
st.subheader("2. 上传数据文件（浙沪*发货及滞留.xlsx）")
data_file = st.file_uploader(
    label="选择数据文件",
    type=["xlsx"],  # 仅允许上传xlsx文件
    key="data",
    help="请上传「浙沪【日期】发货及滞留.xlsx」，将自动提取舟山区数据"
)

# -------------------------- 3. 结果文件配置（对应桌面端的保存路径选择） --------------------------
st.subheader("3. 结果文件配置")
output_filename = st.text_input(
    label="结果文件名称",
    value="舟山达成追踪表_处理结果.xlsx",  # 默认文件名
    key="output_name",
    help="可修改结果文件名称，后缀保持.xlsx"
)

# 验证文件名后缀（避免用户修改后缀导致错误）
if not output_filename.endswith(".xlsx"):
    output_filename += ".xlsx"
    st.warning("已自动为文件名添加.xlsx后缀")

st.markdown("---")

# -------------------------- 4. 日志输出区域（对应桌面端的日志文本框，实时更新） --------------------------
st.subheader("4. 处理日志")
# 初始化日志容器（用于实时更新日志）
log_container = st.empty()
log_text = ""  # 日志内容存储


# 定义日志更新函数（传给core_excel，实现实时输出）
def update_log(message):
    global log_text
    log_text += f"{message}\n"
    # 移动端适配：设置文本区域高度，自动滚动
    log_container.text_area(
        label="日志内容",
        value=log_text,
        height=300,  # 适配移动端屏幕高度
        # 修正点：移除key="log"，避免重复key冲突，让Streamlit自动生成唯一key
        disabled=True  # 禁止用户编辑日志
    )


# 初始化日志
update_log(f"[{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}] 程序已就绪，请上传文件并点击「开始处理」")

# -------------------------- 5. 开始处理按钮（对应桌面端的开始处理，带禁用逻辑） --------------------------
st.subheader("5. 执行处理")
process_btn = st.button(
    label="🚀 开始处理数据",
    key="process",
    disabled=(template_file is None or data_file is None)  # 未上传两个文件则禁用按钮
)

# -------------------------- 6. 核心处理逻辑（点击按钮后执行） --------------------------
if process_btn:
    # 1. 清空之前的日志
    log_text = ""
    update_log(f"[{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}] 开始执行批处理任务...")

    # 2. 创建临时文件（Streamlit上传的文件是内存文件，需保存为本地临时文件才能被core_excel处理）
    try:
        # 创建临时目录（存放临时文件）
        with tempfile.TemporaryDirectory() as temp_dir:
            # 保存模板文件到临时目录
            template_temp_path = os.path.join(temp_dir, f"temp_template_{datetime.now().strftime('%Y%m%d%H%M%S')}.xlsx")
            with open(template_temp_path, "wb") as f:
                f.write(template_file.getbuffer())

            # 保存数据文件到临时目录
            data_temp_path = os.path.join(temp_dir, f"temp_data_{datetime.now().strftime('%Y%m%d%H%M%S')}.xlsx")
            with open(data_temp_path, "wb") as f:
                f.write(data_file.getbuffer())

            # 保存结果文件到临时目录
            output_temp_path = os.path.join(temp_dir, output_filename)

            # 3. 调用核心处理函数（传入临时文件路径和日志更新函数）
            process_success = process_excel(
                template_path=template_temp_path,
                data_path=data_temp_path,
                save_path=output_temp_path,
                log_callback=update_log
            )

            # 4. 处理成功：提供下载按钮（移动端可直接下载）
            if process_success and os.path.exists(output_temp_path):
                st.markdown("---")
                st.success("✅ 数据处理完成！请下载结果文件")

                # 读取结果文件，提供下载
                with open(output_temp_path, "rb") as f:
                    st.download_button(
                        label="📥 下载处理结果文件",
                        data=f,
                        file_name=output_filename,
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        key="download"  # 这个key唯一，无冲突
                    )
            # 5. 处理失败：提示错误
            else:
                st.markdown("---")
                st.error("❌ 数据处理失败！请查看上方日志获取详细信息")

    # 捕获异常并输出到日志
    except Exception as e:
        error_msg = f"处理过程中出现未知错误：{str(e)}"
        update_log(error_msg)
        st.markdown("---")
        st.error("❌ 数据处理失败！请查看上方日志获取详细信息")