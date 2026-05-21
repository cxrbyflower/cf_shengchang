"""
物流卡自动生成系统 - Streamlit Web 界面
"""
import os
import sys
import time
import zipfile
import tempfile
import shutil
import traceback
from pathlib import Path
from datetime import datetime

import streamlit as st
import pandas as pd

# 将项目根目录加入路径
sys.path.insert(0, str(Path(__file__).parent))

from core.excel_generator import (
    run_generation,
    generate_packing_record_table,
    generate_import_label_table,
)
from core.data_processor import read_production_order, process_data
from core.classifier import get_category, judge_shape, get_cutting_size
from core.usage_tracker import (
    start_session, heartbeat, log_event,
    query_sessions, query_events, query_stats, export_sessions_csv
)
from core.iron_sorter import process_iron_order

# ============================================================
# 页面配置
# ============================================================
st.set_page_config(
    page_title="物流卡自动生成系统",
    page_icon="📦",
    layout="wide",
    initial_sidebar_state="expanded",
)

# ============================================================
# 会话初始化 & 使用记录
# ============================================================
def _get_client_ip() -> str:
    """从 HTTP Headers 获取客户端 IP（兼容反向代理）"""
    try:
        headers = st.context.headers
        for key in ("X-Forwarded-For", "X-Real-IP", "CF-Connecting-IP"):
            val = headers.get(key, "")
            if val:
                return val.split(",")[0].strip()
    except Exception:
        pass
    return "127.0.0.1"


def _get_user_agent() -> str:
    """获取 User-Agent"""
    try:
        return st.context.headers.get("User-Agent", "")
    except Exception:
        return ""


if "session_id" not in st.session_state:
    ip = _get_client_ip()
    ua = _get_user_agent()
    sid = start_session(ip, ua)
    st.session_state["session_id"] = sid
    log_event(sid, "page_visit", "首次访问")
else:
    heartbeat(st.session_state["session_id"])

# ============================================================
# CSS 样式
# ============================================================
st.markdown("""
<style>
    .main-title {
        font-size: 2rem;
        font-weight: bold;
        color: #1a73e8;
        margin-bottom: 0.5rem;
    }
    .subtitle {
        font-size: 1rem;
        color: #666;
        margin-bottom: 2rem;
    }
    .step-card {
        background: #f8f9ff;
        border: 1px solid #d0d7ff;
        border-radius: 10px;
        padding: 1.2rem;
        margin-bottom: 1rem;
    }
    .step-number {
        background: #1a73e8;
        color: white;
        border-radius: 50%;
        width: 28px;
        height: 28px;
        display: inline-flex;
        align-items: center;
        justify-content: center;
        font-weight: bold;
        margin-right: 8px;
    }
    .success-box {
        background: #e8f5e9;
        border: 1px solid #4caf50;
        border-radius: 8px;
        padding: 1rem;
    }
    .error-box {
        background: #ffebee;
        border: 1px solid #f44336;
        border-radius: 8px;
        padding: 1rem;
    }
    .log-line {
        font-family: monospace;
        font-size: 0.85rem;
        line-height: 1.6;
    }
    .stat-card {
        background: white;
        border: 1px solid #e0e0e0;
        border-radius: 8px;
        padding: 1rem;
        text-align: center;
    }
    .stat-number {
        font-size: 2rem;
        font-weight: bold;
        color: #1a73e8;
    }
    .stat-label {
        font-size: 0.85rem;
        color: #666;
    }
</style>
""", unsafe_allow_html=True)


# ============================================================
# 工具函数
# ============================================================

def save_uploaded_file(uploaded_file, save_dir: str) -> str:
    """保存上传的文件到目录，返回路径"""
    save_path = Path(save_dir) / uploaded_file.name
    with open(save_path, 'wb') as f:
        f.write(uploaded_file.getbuffer())
    return str(save_path)


def create_zip(file_paths: list, zip_name: str) -> bytes:
    """将多个文件打包成 zip，返回字节流"""
    import io
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, 'w', zipfile.ZIP_DEFLATED) as zf:
        for fp in file_paths:
            zf.write(fp, Path(fp).name)
    buf.seek(0)
    return buf.read()


def preview_production_data(df: pd.DataFrame) -> pd.DataFrame:
    """预览处理后的数据（全部行）"""
    try:
        processed = process_data(df.copy())
        cols_to_show = ['序号', '模板编号', '宽度', '规格', '长度',
                        '异形标志', '数量', '面积', '加工图号',
                        '_category', '_shape', '_cutting']
        available_cols = [c for c in cols_to_show if c in processed.columns]
        preview = processed[available_cols]

        # 重命名显示列
        rename_map = {
            '_category': '大类',
            '_shape': '标准/异形',
            '_cutting': '开料尺寸',
        }
        preview = preview.rename(columns=rename_map)
        return preview
    except Exception as e:
        st.error(f"预览失败: {e}")
        return pd.DataFrame()


# ============================================================
# 侧边栏
# ============================================================
with st.sidebar:
    st.markdown("## ⚙️ 系统设置")
    st.divider()

    generation_count = st.number_input(
        "生成次数编号",
        min_value=1,
        max_value=99,
        value=1,
        help="用于编号中的第一位，如：1/2-1"
    )

    st.divider()
    st.markdown("### 📋 规则说明")
    with st.expander("大类识别规则", expanded=False):
        st.markdown("""
        - **P板大类**: D, B, BS, BP, BD, W, WR, K, U...
        - **阴角大类**: SL, IC, ICV, SLV, SCE...
        - **压槽大类**: YC, YCX, SYC...
        - **EC大类**: EC, ECT, ECH...
        - **一体型材**: N1-N7, M1-M6, BYZ...
        - **R角大类**: R, RK
        - **飞机板**: BEC（P板+EC组合）
        """)

    with st.expander("标准形/异形判定逻辑", expanded=False):
        st.markdown("""
        判定优先级（从高到低）：
        1. **异形标志**非空 → 异形
        2. 模板编号含 `-YX1`/`-YX2` → 异形
        3. 模板编号尾部含 `R`/`L` → 标准（P板/EC）
        4. **加工图号**非空 → 异形
        5. 按大类专属规则匹配宽度/前缀
        """)

    with st.expander("开料尺寸规则", expanded=False):
        st.markdown("""
        | 条件 | 填写值 |
        |------|--------|
        | SLV/SLVP 无QF后缀 | 4.5mm |
        | SLV/SLVP 含QF后缀 | 10mm |
        | 异形 + 有图号 | 按图加工 |
        | 异形 + 无图号 | 破板生产 |
        | 标准 + 有图号 | 按图加工 |
        | 标准 + 无图号 | 正常尺寸 |
        """)

    st.divider()
    st.markdown("**版本**: v1.0.0")
    st.markdown("**更新**: 2026-04-07")


# ============================================================
# 主界面
# ============================================================
st.markdown('<div class="main-title">📦 物流卡自动生成系统</div>', unsafe_allow_html=True)
st.markdown('<div class="subtitle">上传生产单 + 物流卡模板，一键生成标准物流卡 Excel 文件</div>', unsafe_allow_html=True)

# ============================================================
# Tab 布局
# ============================================================
tab_main, tab_record, tab_label, tab_iron, tab_preview, tab_rules, tab_usage = st.tabs([
    "🚀 生成物流卡",
    "📋 生成打包清单记录表",
    "🏷️ 生成导入标签数据表",
    "🔩 铁件排单",
    "🔍 数据预览",
    "📖 规则查询",
    "👤 使用记录",
])

# ============================================================
# Tab 1: 生成物流卡
# ============================================================
with tab_main:
    col1, col2 = st.columns(2)

    with col1:
        st.markdown("### 📁 第一步：上传文件")
        st.markdown('<div class="step-card">', unsafe_allow_html=True)

        uploaded_production = st.file_uploader(
            "上传生产单 Excel",
            type=['xlsx', 'xls'],
            key='production',
            help="包含序号、类型、模板编号、宽度、规格、长度等字段的生产单"
        )

        if uploaded_production:
            st.success(f"✅ 已上传：{uploaded_production.name}  ({uploaded_production.size/1024:.1f} KB)")

        st.divider()

        uploaded_template = st.file_uploader(
            "上传物流卡模板 Excel",
            type=['xlsx', 'xls'],
            key='template',
            help="物流卡格式模板，表头表尾样式将保留"
        )

        if uploaded_template:
            st.success(f"✅ 已上传：{uploaded_template.name}  ({uploaded_template.size/1024:.1f} KB)")

        st.markdown('</div>', unsafe_allow_html=True)

    with col2:
        st.markdown("### ⚡ 第二步：生成物流卡")
        st.markdown('<div class="step-card">', unsafe_allow_html=True)

        ready = uploaded_production is not None and uploaded_template is not None
        if not ready:
            st.info("👆 请先在左侧上传生产单和模板文件")

        generate_btn = st.button(
            "🚀 一键生成物流卡",
            type="primary",
            disabled=not ready,
            width='stretch',
        )

        st.markdown('</div>', unsafe_allow_html=True)

    # ---- 生成执行 ----
    if generate_btn and ready:
        # 使用固定输出目录（不用 tempfile.TemporaryDirectory，避免文件被自动删除）
        output_base = Path(__file__).parent / "outputs" / f"gen_{datetime.now().strftime('%Y%m%d_%H%M%S')}"
        output_base.mkdir(parents=True, exist_ok=True)

        # 保存上传文件
        production_path = save_uploaded_file(uploaded_production, str(output_base))
        template_path = save_uploaded_file(uploaded_template, str(output_base))
        output_dir = str(output_base / "result")
        os.makedirs(output_dir, exist_ok=True)

        # 执行生成
        progress_placeholder = st.empty()
        progress_bar = st.progress(0, text="⚙️ 正在处理数据，请稍候...")
        progress_placeholder.info("⚙️ 正在处理数据，请稍候（约20-30秒）...")

        start_time = time.time()
        output_files = []
        logs = []
        
        # 使用线程设置超时，防止处理时间过长
        import threading
        from queue import Queue
        
        result_queue = Queue()
        error_queue = Queue()
        
        def run_generation_thread():
            try:
                sys.stdout.write(f"[DEBUG] Starting generation\n")
                sys.stdout.flush()
                output_files, logs = run_generation(
                    production_file=production_path,
                    template_file=template_path,
                    output_dir=output_dir,
                    generation_count=generation_count,
                )
                sys.stdout.write(f"[DEBUG] Generation completed: {len(output_files)} files\n")
                sys.stdout.flush()
                result_queue.put((output_files, logs))
            except Exception as e:
                sys.stderr.write(f"[ERROR] Generation failed: {e}\n")
                sys.stderr.flush()
                error_queue.put((f"❌ 生成异常: {e}", traceback.format_exc()))
        
        # 启动线程
        thread = threading.Thread(target=run_generation_thread)
        thread.daemon = True
        thread.start()
        
        # 等待线程完成，设置120秒超时（缩短超时时间，加快反馈）
        thread.join(timeout=120)
        
        if thread.is_alive():
            # 线程超时，强制停止
            logs = ["❌ 处理超时！生成过程超过120秒", 
                   "可能原因：", 
                   "1. 数据量过大（建议分批处理）", 
                   "2. Excel模板过于复杂", 
                   "3. 系统资源不足", 
                   "请尝试上传较小规模的数据文件或简化模板"]
            output_files = []
        elif not error_queue.empty():
            error_msg, traceback_text = error_queue.get()
            logs = [error_msg, traceback_text]
            output_files = []
        elif not result_queue.empty():
            output_files, logs = result_queue.get()
        else:
            logs = ["❌ 未知错误：生成过程异常中断"]
            output_files = []
            
        elapsed = time.time() - start_time

        progress_bar.progress(100, text="✅ 处理完成")
        time.sleep(0.5)  # 短暂显示完成状态
        progress_bar.empty()
        progress_placeholder.empty()


        # 显示日志（使用容器避免emoji编码问题）
        st.markdown("#### 📋 处理日志")
        try:
            # 安全处理日志文本
            log_text = "\n".join(logs)
            # 确保是有效的UTF-8字符串
            if isinstance(log_text, bytes):
                log_text = log_text.decode('utf-8', errors='replace')
            st.text_area("", log_text, height=200, key="log_output")
        except Exception as log_err:
            # 如果text_area失败，使用markdown显示
            st.warning(f"日志显示异常: {str(log_err)}")
            for line in logs[-10:]:  # 只显示最后10条
                st.text(line)

        if output_files:
            st.markdown(f"#### ✅ 生成成功！耗时 {elapsed:.1f} 秒")

            # 记录操作事件
            log_event(
                st.session_state["session_id"],
                "gen_cards",
                f"生成物流卡，文件数={len(output_files)}，总Sheet数={sum(1 for _ in output_files)}",
                file_name=Path(production_path).name,
                elapsed_sec=elapsed,
            )

            # 文件列表预览（帮助用户确认）
            st.markdown("##### 📁 生成的文件列表：")
            for fp in output_files:
                st.markdown(f"- `{Path(fp).name}`")

            # 统计
            num_files = len(output_files)
            stat_col1, stat_col2, stat_col3 = st.columns(3)
            with stat_col1:
                st.metric("生成文件数", f"{num_files} 个")
            with stat_col2:
                import openpyxl
                total_sheets = 0
                for fp in output_files:
                    try:
                        wb = openpyxl.load_workbook(fp)
                        total_sheets += len(wb.sheetnames)
                    except Exception:
                        pass
                st.metric("总 Sheet 数", f"{total_sheets} 个")
            with stat_col3:
                st.metric("处理耗时", f"{elapsed:.1f} 秒")

            # 统计每个物流卡的 数量 和 面积
            import openpyxl
            logistics_card_stats = []
            for fp in output_files:
                try:
                    wb = openpyxl.load_workbook(fp)
                    for sheet_name in wb.sheetnames:
                        ws = wb[sheet_name]
                        card_name = sheet_name  # 默认用Sheet名称

                        # 尝试从A4单元格获取物流卡名称
                        a4_val = ws.cell(row=4, column=1).value
                        if a4_val:
                            card_name = str(a4_val).strip()

                        # 扫描数据区域，查找"数量"和"面积"列
                        qty_sum = 0
                        area_sum = 0.0
                        qty_col = None
                        area_col = None
                        data_start_row = None

                        # 查找表头行
                        for row_idx in range(1, 15):
                            for col_idx in range(1, 20):
                                cell_val = ws.cell(row=row_idx, column=col_idx).value
                                if cell_val:
                                    val_str = str(cell_val).strip()
                                    if '数量' in val_str:
                                        qty_col = col_idx
                                    elif '面积' in val_str or '单件面积' in val_str:
                                        area_col = col_idx
                            if qty_col is not None or area_col is not None:
                                data_start_row = row_idx + 1
                                break

                        # 汇总数据
                        if data_start_row:
                            for row_idx in range(data_start_row, ws.max_row + 1):
                                # 跳过空行或标题行
                                first_cell = ws.cell(row=row_idx, column=1).value
                                if first_cell is None:
                                    continue
                                first_str = str(first_cell).strip()
                                if first_str in ('', '序号', '规格名称', '图号'):
                                    continue

                                if qty_col:
                                    val = ws.cell(row=row_idx, column=qty_col).value
                                    if val is not None:
                                        try:
                                            qty_sum += float(val)
                                        except (ValueError, TypeError):
                                            pass

                                if area_col:
                                    val = ws.cell(row=row_idx, column=area_col).value
                                    if val is not None:
                                        try:
                                            area_sum += float(val)
                                        except (ValueError, TypeError):
                                            pass

                        logistics_card_stats.append({
                            '物流卡名称': card_name,
                            '数量合计': int(qty_sum),
                            '面积合计': round(area_sum, 2),
                        })
                    wb.close()
                except Exception as e:
                    pass

            # 保存到 session_state，供"数据预览"Tab使用
            st.session_state['logistics_card_stats'] = logistics_card_stats

            # 显示统计表格
            if logistics_card_stats:
                st.markdown("#### 📊 物流卡统计")
                stats_df = pd.DataFrame(logistics_card_stats)
                st.dataframe(stats_df, use_container_width=True)

            st.markdown("#### 📥 第三步：下载文件")

            if num_files == 1:
                # 单文件直接下载
                fp = output_files[0]
                with open(fp, 'rb') as f:
                        st.download_button(
                            label=f"⬇️ 下载 {Path(fp).name}",
                            data=f.read(),
                            file_name=Path(fp).name,
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                            type="primary",
                            width='stretch',
                        )
            else:
                # 多文件打包下载
                zip_data = create_zip(output_files, "物流卡_批量.zip")
                st.download_button(
                    label=f"⬇️ 下载全部（ZIP，{num_files}个文件）",
                    data=zip_data,
                    file_name=f"物流卡_{datetime.now().strftime('%Y%m%d_%H%M%S')}.zip",
                    mime="application/zip",
                    type="primary",
                    use_container_width=True,
                )

                # 也提供单个文件下载
                with st.expander("或单独下载每个文件"):
                    for fp in output_files:
                        with open(fp, 'rb') as f:
                            st.download_button(
                                label=f"⬇️ {Path(fp).name}",
                                data=f.read(),
                                file_name=Path(fp).name,
                                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                key=f"dl_{Path(fp).name}",
                            )
        else:
            st.markdown("""
            <div style="background-color: #ffebee; border: 2px solid #f44336; border-radius: 8px; padding: 20px; margin: 10px 0;">
                <h3 style="color: #f44336; margin-top: 0;">❌ 没有生成任何文件</h3>
                <p>请查看上方日志排查问题。常见原因：</p>
                <ul>
                    <li>处理超时（数据量过大）</li>
                    <li>生产单数据格式不正确</li>
                    <li>模板文件损坏</li>
                </ul>
            </div>
            """, unsafe_allow_html=True)
            # 强制展开日志区域
            st.warning("👆 请向上滚动查看详细错误日志")


# ============================================================
# Tab 2: 生成打包清单记录表
# ============================================================
with tab_record:
    st.markdown('<div class="main-title">📋 打包清单记录表生成</div>', unsafe_allow_html=True)
    st.markdown('<div class="subtitle">上传已生成的物流卡文件 + 对应的打包清单，一键生成打包清单记录表</div>', unsafe_allow_html=True)
    
    col1, col2 = st.columns(2)
    
    with col1:
        st.markdown("### 📁 第一步：上传文件")
        st.markdown('<div class="step-card">', unsafe_allow_html=True)
        
        uploaded_packing_for_record = st.file_uploader(
            "上传打包清单 Excel",
            type=['xlsx', 'xls'],
            key='packing_for_record',
            help="需要与物流卡对应的打包清单文件"
        )
        
        if uploaded_packing_for_record:
            st.success(f"✅ 已上传打包清单：{uploaded_packing_for_record.name}")
        
        st.divider()
        
        uploaded_logistics_cards = st.file_uploader(
            "上传物流卡文件（可多选）",
            type=['xlsx', 'xls'],
            key='logistics_cards',
            accept_multiple_files=True,
            help="已生成的物流卡文件，支持多选"
        )
        
        if uploaded_logistics_cards:
            st.success(f"✅ 已上传 {len(uploaded_logistics_cards)} 个物流卡文件")
            for f in uploaded_logistics_cards:
                st.caption(f"  • {f.name}")
        
        st.markdown('</div>', unsafe_allow_html=True)
    
    with col2:
        st.markdown("### ⚡ 第二步：生成打包清单记录表")
        st.markdown('<div class="step-card">', unsafe_allow_html=True)
        
        ready_record = (
            uploaded_packing_for_record is not None and 
            len(uploaded_logistics_cards) > 0
        )
        
        if not ready_record:
            st.info("👆 请先在左侧上传打包清单和物流卡文件")
        
        generate_record_btn = st.button(
            "🚀 生成打包清单记录表",
            type="primary",
            disabled=not ready_record,
            use_container_width=True,
        )
        
        st.markdown('</div>', unsafe_allow_html=True)
    
    # ---- 生成执行 ----
    if generate_record_btn and ready_record:
        with tempfile.TemporaryDirectory() as tmpdir:
            # 保存打包清单
            packing_path = save_uploaded_file(uploaded_packing_for_record, tmpdir)
            
            # 保存物流卡文件
            logistics_card_paths = []
            for uploaded_file in uploaded_logistics_cards:
                path = save_uploaded_file(uploaded_file, tmpdir)
                logistics_card_paths.append(path)
            
            progress_placeholder = st.empty()
            progress_bar = st.progress(0)
            progress_placeholder.info("⚙️ 正在提取物流卡信息并生成打包清单记录表...\n（数据量大可能需要几分钟，请耐心等待）")
            
            # 模拟进度动画
            import threading
            def update_progress():
                for i in range(1, 101):
                    time.sleep(3)  # 每3秒更新一次
                    progress_bar.progress(min(i, 99) / 100)
            
            progress_thread = threading.Thread(target=update_progress, daemon=True)
            progress_thread.start()

            start_time = time.time()

            # 使用线程设置超时，防止处理时间过长（与Tab1保持一致）
            import threading
            from queue import Queue

            result_queue = Queue()
            error_queue = Queue()

            def run_packing_table_thread():
                try:
                    output_path = generate_packing_record_table(
                        packing_file=packing_path,
                        logistics_card_files=logistics_card_paths,
                        output_dir=tmpdir,
                    )
                    result_queue.put(output_path)
                except Exception as e:
                    error_queue.put((f"❌ 生成异常: {e}", traceback.format_exc()))

            # 启动线程
            thread = threading.Thread(target=run_packing_table_thread)
            thread.daemon = True
            thread.start()

            # 等待线程完成，设置300秒超时
            thread.join(timeout=300)

            elapsed = time.time() - start_time

            if thread.is_alive():
                # 线程超时
                progress_placeholder.empty()
                progress_bar.empty()
                st.error("❌ 处理超时！生成过程超过300秒。可能原因：\n"
                         "1. 物流卡数据量过大\n"
                         "2. 打包清单与物流卡模板编号匹配失败（建议检查数据）\n"
                         "3. 系统资源不足")
            elif not error_queue.empty():
                error_msg, traceback_text = error_queue.get()
                progress_placeholder.empty()
                progress_bar.empty()
                st.error(error_msg)
                st.code(traceback_text)
            else:
                output_path = result_queue.get()
                st.success("✅ 打包清单记录表已生成")
                progress_placeholder.empty()
                progress_bar.empty()
                st.markdown(f"#### ✅ 生成成功！耗时 {elapsed:.1f} 秒")

                # 记录操作事件
                log_event(
                    st.session_state["session_id"],
                    "gen_record",
                    f"生成打包清单记录表，物流卡文件数={len(logistics_card_paths)}",
                    file_name=Path(packing_path).name,
                    elapsed_sec=elapsed,
                )
                
                # 下载按钮
                st.markdown("#### 📥 下载打包清单记录表")
                with open(output_path, 'rb') as f:
                    st.download_button(
                        label="⬇️ 下载打包清单记录表.xlsx",
                        data=f.read(),
                        file_name="打包清单记录表.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        type="primary",
                        use_container_width=True,
                    )




# ============================================================
# Tab 3: 生成导入标签系统数据表
# ============================================================
with tab_label:
    st.markdown('<div class="main-title">🏷️ 导入标签系统数据表生成</div>', unsafe_allow_html=True)
    st.markdown('<div class="subtitle">上传打包清单记录表，一键生成可直接导入标签系统的数据表</div>', unsafe_allow_html=True)

    col_l1, col_l2 = st.columns(2)

    with col_l1:
        st.markdown("### 📁 第一步：上传文件")
        st.markdown('<div class="step-card">', unsafe_allow_html=True)

        uploaded_packing_record_for_label = st.file_uploader(
            "上传打包清单记录表 Excel",
            type=['xlsx', 'xls'],
            key='packing_record_for_label',
            help='由"生成打包清单记录表"功能输出的打包清单记录表文件'
        )
        if uploaded_packing_record_for_label:
            st.success(f"✅ 已上传打包清单记录表：{uploaded_packing_record_for_label.name}")

        st.markdown('</div>', unsafe_allow_html=True)

        # 字段说明
        with st.expander("📌 输出字段说明", expanded=False):
            st.markdown("""
            | 字段 | 数据来源 |
            |------|---------|
            | 打印序号 | 自动递增（从1开始） |
            | 规格名称 | 打包清单记录表 → 模板编号 |
            | 宽度 | 打包清单记录表 → 宽度 |
            | 类型 | 打包清单记录表 → 规格 |
            | 长度 | 打包清单记录表 → 长度 |
            | 备注 | 打包清单记录表 → 异形标志 |
            | 主板 | 不填充 |
            | 数量 | 打包清单记录表 → 数量 |
            | 图号 | 固定填写"新" |
            | 开料尺寸 | 不填充 |
            | 异形标准 | 不填充 |
            | 单件面积 | 打包清单记录表 → 单件面积 |
            | 总面积 | 打包清单记录表 → 面积 |
            | 单件重量 | 不填充 |
            | 总重量 | 不填充 |
            | 工程名称 | 打包清单记录表 A5 → "项目："后的内容 |
            | 模板类型 | 打包清单记录表 → 记录 |
            | 清单原始序号 | 打包清单记录表 → 序号 |
            | 部位 | 打包清单记录表 E6 → "清单号："后的内容 |
            | 安装编号 | 打包清单记录表 → 安装编号 |
            """)

    with col_l2:
        st.markdown("### ⚡ 第二步：生成数据表")
        st.markdown('<div class="step-card">', unsafe_allow_html=True)

        ready_label = uploaded_packing_record_for_label is not None

        if not ready_label:
            st.info("👆 请先在左侧上传打包清单记录表文件")

        generate_label_btn = st.button(
            "🏷️ 一键生成导入标签数据表",
            type="primary",
            disabled=not ready_label,
            use_container_width=True,
        )

        st.markdown('</div>', unsafe_allow_html=True)

    # ---- 生成执行 ----
    if generate_label_btn and ready_label:
        with tempfile.TemporaryDirectory() as tmpdir:
            # 保存上传文件
            packing_record_path = save_uploaded_file(uploaded_packing_record_for_label, tmpdir)

            label_progress = st.empty()
            label_progress.info("⚙️ 正在处理数据，请稍候...")

            try:
                start_time = time.time()

                output_path, stats = generate_import_label_table(
                    packing_record_file=packing_record_path,
                    output_dir=tmpdir,
                )

                elapsed = time.time() - start_time
                label_progress.empty()

                st.markdown(f"#### ✅ 生成成功！耗时 {elapsed:.1f} 秒")

                # 记录操作事件
                log_event(
                    st.session_state["session_id"],
                    "gen_label",
                    f"生成导入标签数据表，行数={stats.get('total_rows', 0)}，工程={stats.get('project_name', '')}",
                    file_name=Path(packing_record_path).name,
                    elapsed_sec=elapsed,
                )

                # 统计卡片
                s_c1, s_c2 = st.columns(2)
                with s_c1:
                    st.metric("总行数", f"{stats['total_rows']} 条")
                with s_c2:
                    st.metric("工程信息", f"{stats['project_name']}")

                # 工程信息
                st.info(f"📌 工程名称：**{stats['project_name']}**　|　部位：**{stats['location']}**")

                # ── 数量校验提示 ────────────────────────────────────────
                packing_qty = stats.get('packing_total_qty', 0)
                label_qty   = stats.get('label_total_qty',   0)
                miss_count  = stats.get('missing_count', 0)
                if miss_count > 0:
                    diff = packing_qty - label_qty
                    st.warning(
                        f"⚠️ **数量不一致**：打包清单数量 = **{packing_qty}**，"
                        f"标签表数量 = **{label_qty}**，"
                        f"差值 = **{diff}**。"
                        f"已自动将 {miss_count} 条缺失记录追加到标签表末尾，"
                        f"并生成明细文件供下载。"
                    )
                else:
                    st.success(f"✅ 数量校验通过：打包清单={packing_qty}，标签表={label_qty}，完全一致。")

                # 下载按钮
                st.markdown("#### 📥 下载导入标签系统数据表")
                with open(output_path, 'rb') as f:
                    st.download_button(
                        label="⬇️ 下载 导入标签系统数据表.xlsx",
                        data=f.read(),
                        file_name="导入标签系统数据表.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        type="primary",
                        use_container_width=True,
                    )

                # ── 缺失数据明细下载 ───────────────────────────────────
                if miss_count > 0 and stats.get('missing_file'):
                    st.markdown("#### 📋 缺失数据明细（可手动核对）")
                    # 预览缺失记录
                    miss_rows = stats.get('missing_rows', [])
                    if miss_rows:
                        miss_df = pd.DataFrame(miss_rows, columns=['清单原始序号','安装编号','规格名称（模板编号）','数量','宽度','类型','长度'])
                        st.dataframe(miss_df, use_container_width=True, hide_index=True)
                    with open(stats['missing_file'], 'rb') as f:
                        st.download_button(
                            label=f"⬇️ 下载 缺失数据明细.xlsx（共 {miss_count} 条）",
                            data=f.read(),
                            file_name="缺失数据明细.xlsx",
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                            use_container_width=True,
                        )

                # 预览
                with st.expander("🔍 预览前20行数据"):
                    import openpyxl as _opx
                    _wb = _opx.load_workbook(output_path)
                    _ws = _wb.active
                    preview_rows = []
                    headers = [_ws.cell(row=1, column=c).value for c in range(1, _ws.max_column + 1)]
                    for r in range(2, min(_ws.max_row + 1, 22)):
                        preview_rows.append(
                            [_ws.cell(row=r, column=c).value for c in range(1, _ws.max_column + 1)]
                        )
                    _wb.close()
                    preview_df = pd.DataFrame(preview_rows, columns=headers)
                    st.dataframe(preview_df, use_container_width=True)

            except Exception as e:
                label_progress.empty()
                st.error(f"❌ 生成失败: {e}")
                st.code(traceback.format_exc())





# ============================================================
# Tab 4: 铁件排单
# ============================================================
with tab_iron:
    st.markdown('<div class="main-title">🔩 铁件排单</div>', unsafe_allow_html=True)
    st.markdown('<div class="subtitle">上传铁件生产清单，自动识别大类和部位，生成带排单标识的铁件完成单</div>', unsafe_allow_html=True)

    col_i1, col_i2 = st.columns(2)

    with col_i1:
        st.markdown("### 📁 第一步：上传铁件清单")
        st.markdown('<div class="step-card">', unsafe_allow_html=True)

        st.markdown("""
        **文件命名规范（用于自动识别大类和部位）：**
        - 背楞类：文件名含 **"背楞"** + 部位名，如：
          - `墙背楞生产清单.xlsx`
          - `楼梯T1背楞清单.xlsx`
          - `K板背楞打包单.xlsx`
          - `节点背楞生产单.xlsx`
        - 吊模类：文件名含 **"铁件吊模"** 或 **"吊模"**，如：
          - `铁件吊模打包单.xlsx`
        """)

        st.divider()

        uploaded_iron_files = st.file_uploader(
            "上传铁件清单 Excel（可多选）",
            type=['xlsx', 'xls'],
            key='iron_files',
            accept_multiple_files=True,
            help="支持背楞和吊模铁件清单，可同时上传多个文件批量处理"
        )

        if uploaded_iron_files:
            st.success(f"✅ 已上传 {len(uploaded_iron_files)} 个文件")
            for f in uploaded_iron_files:
                st.caption(f"  • {f.name}")

        st.markdown('</div>', unsafe_allow_html=True)

        # 规则说明
        with st.expander("📌 排单规则说明", expanded=False):
            st.markdown("""
**背楞规格分类：**
| 规格 | 类别 | 分组方式 |
|------|------|---------|
| WL | 标准形 | 独立分组 |
| WLC / WLCE | 异形 | 合并为同一分组 |
| WLU / WLUE / WLZ / WLZE / KWL / SWL | 异形 | 各自独立分组 |

**墙背楞标识格式：** `#墙背楞A区-1`（按区号自然排序，先标准后异形）

**其他背楞标识格式：** `K板背楞-1` / `楼梯T1背楞-2` / `节点背楞-3`（先标准后异形）

**吊模铁件标识格式：** `吊模铁件-1`（先标准后异形）

**异形判断标准：**
1. 背楞名称（B列）含 "YX" → 异形
2. 规格属于异形规格集合（WLC/WLCE/WLU 等）→ 异形
            """)

    with col_i2:
        st.markdown("### ⚡ 第二步：生成排单完成单")
        st.markdown('<div class="step-card">', unsafe_allow_html=True)

        ready_iron = uploaded_iron_files is not None and len(uploaded_iron_files) > 0

        if not ready_iron:
            st.info("👆 请先在左侧上传铁件清单文件")

        generate_iron_btn = st.button(
            "🔩 一键生成排单完成单",
            type="primary",
            disabled=not ready_iron,
            use_container_width=True,
        )

        st.markdown('</div>', unsafe_allow_html=True)

    # ---- 生成执行 ----
    if generate_iron_btn and ready_iron:
        with tempfile.TemporaryDirectory() as tmpdir:
            iron_output_dir = os.path.join(tmpdir, 'iron_output')
            os.makedirs(iron_output_dir, exist_ok=True)

            all_output_files = []
            all_logs = []
            has_error = False

            iron_progress = st.empty()
            iron_progress.info(f"⚙️ 正在处理 {len(uploaded_iron_files)} 个文件，请稍候...")

            start_time = time.time()

            for idx, uploaded_file in enumerate(uploaded_iron_files):
                st.markdown(f"---\n**[{idx + 1}/{len(uploaded_iron_files)}] {uploaded_file.name}**")
                file_logs = []

                try:
                    # 保存上传文件
                    iron_input_path = save_uploaded_file(uploaded_file, tmpdir)

                    # 处理
                    output_path, file_logs = process_iron_order(iron_input_path, iron_output_dir)
                    all_output_files.append(output_path)

                    # 显示该文件日志
                    for log_line in file_logs:
                        st.markdown(f"&nbsp;&nbsp;{log_line}", unsafe_allow_html=True)

                except Exception as e:
                    st.error(f"❌ 处理失败：{e}")
                    has_error = True

                all_logs.extend(file_logs)

            elapsed = time.time() - start_time
            iron_progress.empty()

            if all_output_files:
                st.markdown(f"#### ✅ 完成！耗时 {elapsed:.1f} 秒，成功处理 {len(all_output_files)} 个文件")

                # 记录事件
                log_event(
                    st.session_state["session_id"],
                    "gen_iron",
                    f"铁件排单，文件数={len(all_output_files)}",
                    file_name=uploaded_iron_files[0].name,
                    elapsed_sec=elapsed,
                )

                st.markdown("#### 📥 下载排单完成单")
                if len(all_output_files) == 1:
                    fp = all_output_files[0]
                    with open(fp, 'rb') as f:
                        st.download_button(
                            label=f"⬇️ 下载 {Path(fp).name}",
                            data=f.read(),
                            file_name=Path(fp).name,
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                            type="primary",
                            use_container_width=True,
                        )
                else:
                    zip_data = create_zip(all_output_files, "铁件排单_批量.zip")
                    st.download_button(
                        label=f"⬇️ 下载全部（ZIP，{len(all_output_files)} 个文件）",
                        data=zip_data,
                        file_name=f"铁件排单_{datetime.now().strftime('%Y%m%d_%H%M%S')}.zip",
                        mime="application/zip",
                        type="primary",
                        use_container_width=True,
                    )
                    with st.expander("或单独下载每个文件"):
                        for fp in all_output_files:
                            with open(fp, 'rb') as f:
                                st.download_button(
                                    label=f"⬇️ {Path(fp).name}",
                                    data=f.read(),
                                    file_name=Path(fp).name,
                                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                    key=f"iron_dl_{Path(fp).name}",
                                )
            elif not has_error:
                st.warning("⚠️ 没有成功生成任何文件，请检查文件名是否符合命名规范。")


with tab_preview:
    st.markdown("### 🔍 数据预览与验证")
    st.info("上传生产单后，在这里可以预览数据处理结果（大类识别、标准/异形判定、开料尺寸）")

    if uploaded_production:
        with tempfile.TemporaryDirectory() as tmpdir:
            production_path = save_uploaded_file(uploaded_production, tmpdir)
            try:
                raw_df = read_production_order(production_path)
                preview_df = preview_production_data(raw_df)

                st.markdown(f"**共 {len(raw_df)} 条数据，以下显示全部处理结果：**")

                if not preview_df.empty:
                    # 用颜色高亮标准/异形
                    def highlight_shape(val):
                        if val == '标准':
                            return 'background-color: #e8f5e9; color: #2e7d32'
                        elif val == '异形':
                            return 'background-color: #fff3e0; color: #e65100'
                        return ''

                    styled = preview_df.style.map(
                        highlight_shape, subset=['标准/异形'] if '标准/异形' in preview_df.columns else []
                    )
                    st.dataframe(styled, width='stretch', height=500)

                    # 统计分布
                    st.markdown("#### 📊 数据统计")
                    processed_full = process_data(raw_df.copy())

                    # 大类拼音→中文映射
                    CATEGORY_CN = {
                        'p_board': 'P板',
                        'ec': 'EC',
                        'yiti': '一体型材',
                        'yinjiao': '阴角',
                        'yacao': '压槽',
                        'r_angle': 'R角',
                        'accessories': '配件',
                        'airplane': '飞机板',
                        'unknown': '未知',
                    }
                    processed_full['大类'] = processed_full['_category'].map(CATEGORY_CN).fillna(processed_full['_category'])

                    col_a, col_b = st.columns(2)
                    with col_a:
                        st.markdown("**按大类统计：**")
                        cat_count = processed_full.groupby('大类')['数量'].sum().reset_index()
                        cat_count.columns = ['大类', '总数量']
                        st.dataframe(cat_count, use_container_width=True)

                    with col_b:
                        st.markdown("**按标准/异形统计：**")
                        shape_count = processed_full.groupby(['大类', '_shape']).size().reset_index()
                        shape_count.columns = ['大类', '形类', '条目数']
                        st.dataframe(shape_count, use_container_width=True)

                # 显示物流卡统计（如果有）
                if 'logistics_card_stats' in st.session_state and st.session_state['logistics_card_stats']:
                    st.markdown("#### 📦 物流卡统计")
                    st.info("以下统计来自最近一次生成的物流卡")

                    stats_df = pd.DataFrame(st.session_state['logistics_card_stats'])

                    # 计算总计
                    total_qty = stats_df['数量合计'].sum()
                    total_area = stats_df['面积合计'].sum()

                    # 显示统计表格
                    st.dataframe(stats_df, use_container_width=True)

                    # 显示汇总数据
                    st.markdown("#### 📊 汇总")
                    col_sum1, col_sum2, col_sum3 = st.columns(3)
                    with col_sum1:
                        st.metric("物流卡总数", f"{len(stats_df)} 张")
                    with col_sum2:
                        st.metric("**总数量合计**", f"{int(total_qty)} 件")
                    with col_sum3:
                        area_str = f"{total_area:.2f} m²" if total_area < 10000 else f"{total_area:.0f} m²"
                        st.metric("**总面积合计**", area_str)

            except Exception as e:
                st.error(f"预览失败: {e}")
                st.code(traceback.format_exc())
    else:
        st.warning("请先在「生成物流卡」标签页上传生产单文件")


# ============================================================
# Tab 3: 规则查询
# ============================================================
with tab_rules:
    st.markdown("### 📖 规则快速查询")

    query_col1, query_col2 = st.columns(2)

    with query_col1:
        st.markdown("#### 🔎 单条数据判定测试")
        test_spec = st.text_input("规格代码（如 IC, W, SL, BEC）", value="IC")
        test_template = st.text_input("模板编号（如 1510 IC 400）", value="1510 IC 400")
        test_width = st.number_input("宽度（mm）", value=1510, min_value=0)
        test_yx_flag = st.text_input("异形标志", value="")
        test_drawing = st.text_input("加工图号", value="")

        if st.button("🧪 判定", type="primary"):
            row = {
                '规格': test_spec,
                '模板编号': test_template,
                '宽度': test_width,
                '异形标志': test_yx_flag,
                '加工图号': test_drawing,
            }
            category = get_category(test_spec)
            shape = judge_shape(row)
            cutting = get_cutting_size(row, shape)

            st.markdown("**判定结果：**")
            result_cols = st.columns(3)
            with result_cols[0]:
                st.metric("大类", category)
            with result_cols[1]:
                color = "🟢" if shape == "标准" else "🟠"
                st.metric("标准/异形", f"{color} {shape}")
            with result_cols[2]:
                st.metric("开料尺寸", cutting)

    with query_col2:
        st.markdown("#### 📋 最大包件数查询")
        from core.data_processor import get_max_qty

        mq_spec = st.text_input("规格代码", value="W", key="mq_spec")
        mq_width = st.number_input("宽度（mm）", value=200, min_value=0, key="mq_width")

        if st.button("🔍 查询最大包件数"):
            mq_result = get_max_qty(mq_spec, mq_width)
            if mq_result >= 99999:
                st.info(f"规格 **{mq_spec}** / 宽度 **{mq_width}mm** → 按清单数量放一起（不限制）")
            else:
                st.success(f"规格 **{mq_spec}** / 宽度 **{mq_width}mm** → 最大包件数：**{mq_result}**")

    st.divider()

    st.markdown("#### 📊 完整最大包件数表")
    max_pkg_data = {
        '规格': ['W/WR/D', 'W/WR/D', 'W/WR/D', 'W/WR/D', 'WEC/WREC', 'WA/KA',
                 'EC', 'YC', 'SC/SCE', 'IC/SL', 'SLY', 'B/BS/BD', 'B/BS/BD', 'B/BS/BD', 'B/BS/BD',
                 'BP', 'K', 'BV/BA', 'DB/GY/SP/DP/BB', '飞机板/BEC'],
        '宽度范围': ['50-250mm', '300-350mm', '400-450mm', '500-600mm', '100/150/200mm', '200mm',
                   '不限', '不限', '不限', '1010-1519mm', '1010-1519mm',
                   '50-250mm', '300-350mm', '400-450mm', '500-600mm',
                   '50-250mm', '50-250mm', '不限', '不限', '不限'],
        '最大包件数': ['100', '84', '64', '40', '100', '70',
                    '300', '150', '60', '100', '60',
                    '100', '84', '64', '40',
                    '260', '100', '100', '按清单', '按清单'],
    }
    st.dataframe(pd.DataFrame(max_pkg_data), width='stretch')


# ============================================================
# Tab 6: 使用记录
# ============================================================
with tab_usage:
    st.markdown("### 👤 使用记录")

    # 简单密码保护
    ADMIN_PWD = "admin2026"
    if "usage_authed" not in st.session_state:
        st.session_state["usage_authed"] = False

    if not st.session_state["usage_authed"]:
        with st.form("auth_form"):
            pwd = st.text_input("请输入管理员密码", type="password")
            submitted = st.form_submit_button("验证")
            if submitted:
                if pwd == ADMIN_PWD:
                    st.session_state["usage_authed"] = True
                    st.rerun()
                else:
                    st.error("密码错误")
    else:
        # ── 统计摘要 ─────────────────────────────────────────
        stats_days = st.selectbox("统计周期", [7, 14, 30, 90], index=2, format_func=lambda x: f"最近 {x} 天")
        stats = query_stats(days=stats_days)

        m1, m2, m3, m4, m5, m6 = st.columns(6)
        m1.metric("总会话数", stats["total_sessions"])
        m2.metric("独立IP数", stats["unique_ips"])
        m3.metric("今日活跃", stats["active_today"])
        m4.metric("生成物流卡", stats["gen_cards_count"])
        m5.metric("生成清单记录表", stats["gen_record_count"])
        m6.metric("生成标签数据表", stats["gen_label_count"])

        st.divider()

        # ── 会话列表 ─────────────────────────────────────────
        tab_s, tab_e = st.tabs(["🖥️ 会话列表", "📋 操作事件"])

        with tab_s:
            col_s1, col_s2 = st.columns([3, 1])
            with col_s1:
                s_days = st.slider("显示最近 N 天", 1, 90, 30, key="s_days")
            with col_s2:
                st.markdown("<br>", unsafe_allow_html=True)
                if st.button("🔄 刷新", key="refresh_sessions"):
                    st.rerun()

            sessions = query_sessions(days=s_days, limit=200)
            if not sessions:
                st.info("暂无访问记录")
            else:
                df_s = pd.DataFrame(sessions)
                # 整理列名
                df_s = df_s.rename(columns={
                    "session_id": "会话ID",
                    "ip": "IP 地址",
                    "user_agent": "浏览器/客户端",
                    "start_time": "首次访问时间",
                    "last_seen": "最后活跃时间",
                    "duration_min": "在线时长(分钟)",
                    "event_count": "操作次数",
                })
                # 缩短会话ID显示
                df_s["会话ID"] = df_s["会话ID"].str[:8] + "..."
                # 截断 User-Agent
                df_s["浏览器/客户端"] = df_s["浏览器/客户端"].str[:60]

                st.dataframe(df_s, use_container_width=True, hide_index=True,
                             column_config={
                                 "在线时长(分钟)": st.column_config.NumberColumn(format="%.1f"),
                             })

                # 导出
                csv_data = export_sessions_csv()
                st.download_button(
                    "⬇️ 导出会话记录 CSV",
                    data=csv_data.encode("utf-8-sig"),
                    file_name=f"会话记录_{datetime.now().strftime('%Y%m%d')}.csv",
                    mime="text/csv",
                )

        with tab_e:
            col_e1, col_e2, col_e3 = st.columns(3)
            with col_e1:
                e_days = st.slider("显示最近 N 天", 1, 30, 7, key="e_days")
            with col_e2:
                e_type = st.selectbox("操作类型", [
                    "全部", "page_visit", "gen_cards", "gen_record", "gen_label"
                ], key="e_type")
            with col_e3:
                st.markdown("<br>", unsafe_allow_html=True)
                if st.button("🔄 刷新", key="refresh_events"):
                    st.rerun()

            etype_filter = None if e_type == "全部" else e_type
            events = query_events(days=e_days, event_type=etype_filter, limit=500)

            # 事件类型中文映射
            EVENT_CN = {
                "page_visit": "📖 页面访问",
                "gen_cards": "📦 生成物流卡",
                "gen_record": "📋 生成清单记录表",
                "gen_label": "🏷️ 生成标签数据表",
                "download": "⬇️ 下载文件",
                "rule_query": "🔍 规则查询",
            }

            if not events:
                st.info("暂无操作记录")
            else:
                df_e = pd.DataFrame(events)
                df_e["event_type"] = df_e["event_type"].map(lambda x: EVENT_CN.get(x, x))
                df_e = df_e.rename(columns={
                    "id": "序号",
                    "session_id": "会话ID",
                    "ip": "IP 地址",
                    "event_type": "操作类型",
                    "event_detail": "操作详情",
                    "file_name": "文件名",
                    "elapsed_sec": "耗时(秒)",
                    "created_at": "操作时间",
                })
                df_e["会话ID"] = df_e["会话ID"].str[:8] + "..."
                st.dataframe(df_e, use_container_width=True, hide_index=True,
                             column_config={
                                 "耗时(秒)": st.column_config.NumberColumn(format="%.1f"),
                             })

        st.divider()
        if st.button("🔒 退出管理"):
            st.session_state["usage_authed"] = False
            st.rerun()


# ============================================================
# 底部信息
# ============================================================
st.divider()
st.markdown(
    '<div style="text-align:center;color:#aaa;font-size:0.8rem;">物流卡自动生成系统 v1.0 | 快速原型工程师构建</div>',
    unsafe_allow_html=True
)
