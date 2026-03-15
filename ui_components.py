import streamlit as st
import time

def inject_custom_css():
    st.markdown("""
<style>
    .block-container {
        padding-top: 2rem;
        padding-bottom: 2rem;
        max-width: 1000px;
    }
    
    h1, h2, h3 {
        font-family: 'Times New Roman', serif;
        color: #333;
    }
    
    /* Custom success/error badges */
    .status-badge {
        padding: 4px 12px;
        border-radius: 12px;
        font-size: 0.85em;
        font-weight: 500;
        display: inline-block;
        margin: 2px 0;
    }
    .status-success {
        background-color: #e6f4ea;
        color: #1e8e3e;
    }
    .status-error {
        background-color: #fce8e6;
        color: #c5221f;
    }
    
    /* Beautiful HTML table */
    .proposal-table {
        display: none;
    }
    
    .stCheckbox {
        margin-top: 5px;
    }
</style>
""", unsafe_allow_html=True)

@st.dialog("欢迎使用论文格式校准工具 👋", width="large")
def show_welcome_modal():
    st.markdown("""
    ### ✨ 核心功能
    本工具专为学术论文排版优化设计，支持以下自动化校准：
    - **页面设置**：一键调整页边距
    - **标题体系**：自动识别并统一各级标题格式（字体/字号/对齐）
    - **正文排版**：统一中西文字体（宋体）、行距与缩进
    - **图表规范**：自动居中图题与表题

    ### 🔒 数据安全承诺
    该Demo深知论文数据的敏感性，因此采取了严格的安全措施：
    1. **临时存储**：文件仅在您当前的会话期间临时存储
    2. **自动销毁**：
       - 关闭页面即刻删除
       - 超过 **5分钟** 无操作自动清除
       - 刷新页面立即重置
    3. **隔离机制**：每个用户的操作环境完全隔离，互不干扰
    
    *请放心使用，您的知识产权受到绝对保护。*
    """)
    if st.button("我已了解，开始使用", type="primary", use_container_width=True):
        st.session_state.has_seen_welcome = True
        st.rerun()

def render_review_ui(proposals, missing_sections):
    """
    Renders the review interface and returns (selected_indices, page_setup_checked, confirm_clicked).
    If confirm_clicked is False, other return values might be partial/current state.
    """
    st.success(f"分析完成！")
    
    if missing_sections:
        st.warning("⚠️ 发现文档可能缺少以下部分或标题格式不规范：")
        for item in missing_sections:
            st.write(f"- {item}")
        st.markdown("---")
        
    st.subheader(f"共发现 {len(proposals)} 处可优化格式")
    
    st.subheader("1. 页面设置")
    page_setup = st.checkbox("应用标准页面边距 (上25mm, 下/左/右20mm, 无装订线)", value=True, key="page_setup")
    
    st.subheader("2. 内容格式建议")
    
    # Filter options
    headings = [p for p in proposals if p['role'] not in ['Body', 'Reference Content', 'Figure Caption', 'Table Caption']]
    body = [p for p in proposals if p['role'] == 'Body']
    captions = [p for p in proposals if p['role'] in ['Figure Caption', 'Table Caption']]
    references = [p for p in proposals if p['role'] == 'Reference Content']
    
    selected_indices = []
    
    # Module 1: Headings & Metadata
    if headings:
        st.subheader("2.1 标题与元数据")
        
        # Header Row
        cols = st.columns([0.8, 1.2, 5, 3])
        cols[0].markdown("**应用**")
        cols[1].markdown("**页码**")
        cols[2].markdown("**内容 / 格式详情**")
        cols[3].markdown("**状态**")
        st.divider()
        
        for p in headings:
            with st.container():
                cols = st.columns([0.8, 1.2, 5, 3])
                
                # Checkbox
                with cols[0]:
                    is_checked = st.checkbox("应用", value=True, key=f"chk_h_{p['index']}", label_visibility="collapsed")
                    if is_checked:
                        selected_indices.append(p['index'])
                
                # Page
                with cols[1]:
                    st.caption(f"P.{p['page']}")
                
                # Content
                with cols[2]:
                    st.markdown(f"**{p['text']}**")
                    st.caption(f"Current: {p['current_format']} → New: {p['proposed_format']}")
                
                # Status Badge
                with cols[3]:
                    notes = []
                    if 'warning' in p: notes.append(p['warning'])
                    if not p['is_compliant'] and p['reason']: notes.append(p['reason'])
                    
                    if not notes and p['is_compliant']:
                        st.markdown('<span class="status-badge status-success">Passed</span>', unsafe_allow_html=True)
                    else:
                        for note in notes:
                            st.markdown(f'<span class="status-badge status-error">{note}</span>', unsafe_allow_html=True)
                
                st.divider()

    # Module 2: Body Text
    if body:
        st.subheader("2.2 正文")
        
        body_issues = [p for p in body if not p['is_compliant']]
        body_ok = [p for p in body if p['is_compliant']]
        
        if body_issues:
            st.warning(f"发现 {len(body_issues)} 个格式问题")
            
            # Header
            cols = st.columns([0.8, 1.2, 5, 3])
            cols[0].markdown("**应用**")
            cols[1].markdown("**页码**")
            cols[2].markdown("**内容预览**")
            cols[3].markdown("**问题**")
            st.divider()
 
            for p in body_issues:
                with st.container():
                    cols = st.columns([0.8, 1.2, 5, 3])
                    
                    with cols[0]:
                        is_checked = st.checkbox("应用", value=True, key=f"chk_b_{p['index']}", label_visibility="collapsed")
                        if is_checked:
                            selected_indices.append(p['index'])
                    
                    with cols[1]:
                        st.caption(f"P.{p['page']}")
                    
                    with cols[2]:
                        content = p['text']
                        if len(content) > 80:
                            st.text(content[:80] + "...")
                            with st.expander("展开全文"):
                                st.write(content)
                        else:
                            st.text(content)
                    
                    with cols[3]:
                        st.markdown(f'<span class="status-badge status-error">{p["reason"]}</span>', unsafe_allow_html=True)
                        st.caption(f"建议: {p['proposed_format']}")
                    
                    st.divider()
        else:
            st.success("✅ 正文格式检查通过")
 
        if body_ok:
            with st.expander(f"查看已通过检查的段落 ({len(body_ok)})"):
                for p in body_ok:
                    st.text(f"P.{p['page']}: {p['text'][:50]}...")

    # Module 3: Figures and Tables
    if captions:
        st.subheader("2.3 图表题目与注释")
        
        # Header
        cols = st.columns([0.8, 1.2, 5, 3])
        cols[0].markdown("**应用**")
        cols[1].markdown("**页码**")
        cols[2].markdown("**内容 / 建议**")
        cols[3].markdown("**状态**")
        st.divider()
 
        for p in captions:
            with st.container():
                cols = st.columns([0.8, 1.2, 5, 3])
                
                with cols[0]:
                    is_checked = st.checkbox("应用", value=True, key=f"chk_c_{p['index']}", label_visibility="collapsed")
                    if is_checked:
                        selected_indices.append(p['index'])
                
                with cols[1]:
                    st.caption(f"P.{p['page']}")
                
                with cols[2]:
                    st.markdown(f"**{p['text']}**")
                    st.caption(f"New: {p['proposed_format']}")
                
                with cols[3]:
                    notes = []
                    if 'warning' in p: notes.append(p['warning'])
                    if not p['is_compliant'] and p['reason']: notes.append(p['reason'])
                    
                    if not notes and p['is_compliant']:
                        st.markdown('<span class="status-badge status-success">Passed</span>', unsafe_allow_html=True)
                    else:
                        for note in notes:
                            st.markdown(f'<span class="status-badge status-error">{note}</span>', unsafe_allow_html=True)
                        
                st.divider()
 
    # Module 4: References
    if references:
        st.subheader("2.4 参考文献")
        
        # Header
        cols = st.columns([0.8, 1.2, 5, 3])
        cols[0].markdown("**应用**")
        cols[1].markdown("**页码**")
        cols[2].markdown("**内容**")
        cols[3].markdown("**状态**")
        st.divider()
 
        for p in references:
            with st.container():
                cols = st.columns([0.8, 1.2, 5, 3])
                
                with cols[0]:
                    is_checked = st.checkbox("应用", value=True, key=f"chk_r_{p['index']}", label_visibility="collapsed")
                    if is_checked:
                        selected_indices.append(p['index'])
                
                with cols[1]:
                    st.caption(f"P.{p['page']}")
                
                with cols[2]:
                    content = p['text']
                    if len(content) > 80:
                        st.text(content[:80] + "...")
                        with st.expander("展开全文"):
                            st.write(content)
                    else:
                        st.text(content)
                    st.caption(f"建议: {p['proposed_format']}")
                
                with cols[3]:
                    notes = []
                    if 'warning' in p: notes.append(p['warning'])
                    if not p['is_compliant'] and p['reason']: notes.append(p['reason'])
                    
                    if not notes and p['is_compliant']:
                        st.markdown('<span class="status-badge status-success">Passed</span>', unsafe_allow_html=True)
                    else:
                        for note in notes:
                            st.markdown(f'<span class="status-badge status-error">{note}</span>', unsafe_allow_html=True)
                
                st.divider()
    
    if st.button("确认并应用修改"):
        return selected_indices, page_setup, True
    
    return selected_indices, page_setup, False

def render_download_ui(processed_data, download_name, md_report, report_name, on_cleanup_callback):
    st.download_button(
        label="📥 下载校准后的文档",
        data=processed_data,
        file_name=download_name,
        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        on_click=on_cleanup_callback
    )
    st.caption("提示：下载校准后的文档将自动清理当前会话的缓存数据。")
    
    st.download_button(
        label="📋 下载修改报告 (.md)",
        data=md_report,
        file_name=report_name,
        mime="text/markdown"
    )
    st.caption("提示：下载修改报告不会清理缓存数据。")
    
    if st.button("处理新文档"):
        on_cleanup_callback()
        st.rerun()
