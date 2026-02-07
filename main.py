import streamlit as st
import json
import os
import shutil
from datetime import datetime
from core.rule_manager import (
    load_rules, save_rules, get_rule_count,
    SPECIALTIES, MATERIAL_TYPES, init_rules
)
from core.data_extractor import extract_document_fields, extract_table_data
from core.auditor import MaterialAuditor
from utils.file_handler import (
    save_uploaded_file, save_uploaded_folder, clean_temp_files,
    export_excel_report, export_word_report, get_all_supported_files,
    UPLOAD_FOLDER, RULES_DIR
)
from utils.ui_utils import (
    set_page_config, add_custom_css, create_card,
    format_error_list
)
from utils.rule_form_utils import render_completeness_form, render_logic_form, render_format_form

# 初始化配置
set_page_config()
add_custom_css()
init_rules()

def get_templates_for_specialty(material_type, specialty):
    """获取指定专业和材料类型的所有模板"""
    templates = []
    template_path = os.path.join(RULES_DIR, material_type, specialty, f"{specialty}_rules.json")
    if os.path.exists(template_path):
        try:
            with open(template_path, "r", encoding="utf-8") as f:
                template_content = json.load(f)
            
            # 获取模板名称（如果存在）
            template_name = template_content.get("模板名称", f"{material_type}-{specialty}")
            
            templates.append({
                "material_type": material_type,
                "specialty": specialty,
                "template_name": template_name,
                "path": template_path,
                "rule_count": get_rule_count(template_content)
            })
        except Exception as e:
            # 如果读取失败，使用默认名称
            templates.append({
                "material_type": material_type,
                "specialty": specialty,
                "template_name": f"{material_type}-{specialty}",
                "path": template_path,
                "rule_count": 0
            })
    return templates

# 侧边栏配置
with st.sidebar:
    st.markdown("<h2 style='text-align:center;color:#2d3748;margin-bottom:20px;'>⚙️ 审核配置</h2>", unsafe_allow_html=True)
    st.markdown("---")
    
    # 专业选择
    selected_specialty = st.selectbox(
        "🔧 审核专业",
        SPECIALTIES,
        index=SPECIALTIES.index("无线700M宏站") if "无线700M宏站" in SPECIALTIES else 0,
        help="选择需要审核的专业领域"
    )
    
    # 材料类型选择
    selected_material_type = st.selectbox(
        "📄 材料类型",
        MATERIAL_TYPES,
        help="支持普通设计和设计变更材料，审核时会自动识别并适配对应规则"
    )
    
    # 模板操作
    template_action = st.radio(
        "📜 审核模板管理",
        ["选择现有模板", "创建模板"],
        index=0,
        help="选择现有审核模板或创建新模板"
    )
    
    # 获取当前专业的所有可用模板
    available_templates = []
    for material_type in MATERIAL_TYPES:
        templates = get_templates_for_specialty(material_type, selected_specialty)
        available_templates.extend(templates)
    
    # 显示模板选择下拉框（仅在"选择现有模板"时显示）
    selected_template = None
    if template_action == "选择现有模板":
        if available_templates:
            # 生成模板选项
            template_options = [f"{t['material_type']} - {t['template_name']} ({t['rule_count']}条规则)" for t in available_templates]
            selected_template_idx = st.selectbox(
                "📋 选择模板",
                range(len(available_templates)),
                format_func=lambda x: template_options[x],
                help="选择要使用的审核模板"
            )
            selected_template = available_templates[selected_template_idx]
            
            # 显示选中模板的简要信息
            st.info(f"**选中的模板**: {selected_template['template_name']}  \n"
                   f"**材料类型**: {selected_template['material_type']}  \n"
                   f"**规则数量**: {selected_template['rule_count']}条")
        else:
            st.warning("⚠️ 当前专业暂无可用模板，请先创建模板")

    # 将选中的模板信息存储到session_state中，以便右侧使用
    if selected_template:
        st.session_state.selected_template = selected_template
    else:
        # 如果没有选择模板，使用第一个可用模板
        st.session_state.selected_template = available_templates[0] if available_templates else None


    st.markdown("---")
    st.markdown("<p style='text-align:center;color:#666;font-size:0.9rem;'>📌 所有文件仅本地处理<br>无数据上传风险</p>", unsafe_allow_html=True)

# 主界面标题
st.markdown("<h1 class='main-title'>📋 设计批复材料审核工具</h1>", unsafe_allow_html=True)
st.markdown("---")

# 文件上传区（新增文件夹上传选项）
st.markdown("<h3 style='color:#2d3748;margin-bottom:15px;'>📤 上传审核材料</h3>", unsafe_allow_html=True)

# 上传方式选择
upload_mode = st.radio(
    "上传方式",
    ["单文件上传", "文件夹上传"],
    index=0,
    help="支持单个文件上传或整个文件夹批量上传（自动筛选支持的格式）"
)

doc_file = None
table_files = []
folder_files = []

if upload_mode == "单文件上传":
    col1, col2 = st.columns(2, gap="large")
    with col1:
        create_card(
            content="""
            <p style='color:#666;margin-bottom:10px;'>支持Word/PDF格式，需包含项目名称、日期等核心信息</p>
            """,
            title="📄 文档上传"
        )
        doc_file = col1.file_uploader(
            "", type=["docx", "pdf"], accept_multiple_files=False, key="doc_upload", label_visibility="collapsed"
        )

    with col2:
        create_card(
            content="""
            <p style='color:#666;margin-bottom:10px;'>支持Excel/CSV格式，可上传多个表格文件</p>
            """,
            title="📊 表格上传"
        )
        table_files = col2.file_uploader(
            "", type=["xlsx", "xls", "csv"], accept_multiple_files=True, key="table_upload", label_visibility="collapsed"
        )
else:
    # 文件夹上传
    create_card(
        content="""
        <p style='color:#666;margin-bottom:10px;'>支持上传整个文件夹，自动识别Word/PDF/Excel/CSV格式文件</p>
        <p style='color:#999;font-size:0.9rem;'>提示：文件夹内可包含子目录，会自动递归查找所有支持文件</p>
        """,
        title="📂 文件夹上传"
    )
    folder_files = st.file_uploader(
        "", accept_multiple_files=True, key="folder_upload", label_visibility="collapsed"
    )

# 显示已上传文件列表
st.markdown("---")
st.markdown("<h4 style='color:#2d3748;'>📋 已上传文件</h4>", unsafe_allow_html=True)

# 保存上传文件并获取路径
doc_paths = []
table_paths = []
uploaded_files_info = []

if upload_mode == "单文件上传":
    # 保存单文件上传的文件
    if doc_file:
        doc_path = save_uploaded_file(doc_file)
        if doc_path:
            doc_paths.append(doc_path)
            uploaded_files_info.append(f"📄 {doc_file.name}")
    for file in table_files:
        table_path = save_uploaded_file(file)
        if table_path:
            table_paths.append(table_path)
            uploaded_files_info.append(f"📊 {file.name}")
else:
    # 保存文件夹上传的文件
    if folder_files:
        folder_file_paths = save_uploaded_folder(folder_files)
       # 自动筛选支持的文件
        doc_paths, table_paths = get_all_supported_files(UPLOAD_FOLDER)
        # 生成已上传文件信息
        for path in doc_paths:
            rel_path = os.path.relpath(path, UPLOAD_FOLDER)
            uploaded_files_info.append(f"📄 {rel_path}")
        for path in table_paths:
            rel_path = os.path.relpath(path, UPLOAD_FOLDER)
            uploaded_files_info.append(f"📊 {rel_path}")

# 显示已上传文件
if uploaded_files_info:
    create_card("<br>".join(uploaded_files_info), title=f"共上传 {len(uploaded_files_info)} 个文件")
else:
    create_card("<p style='color:#999;'>暂无上传文件</p>", title="文件列表")

# 审核按钮（只有上传了文件才启用）
st.markdown("---")
col_btn1, col_btn2, col_btn3 = st.columns([1, 2, 1])
with col_btn2:
    audit_btn = st.button(
        "🚀 开始审核", 
        type="primary", 
        use_container_width=True,
        disabled=len(doc_paths) == 0  # 至少需要一个文档文件
    )

# 审核流程
if audit_btn:
    if len(doc_paths) == 0:
        st.error("❌ 未找到支持的文档文件（Word/PDF格式）！", icon="❌")
        st.stop()

    # 1. 解析文件（支持多文档合并提取）
    with st.spinner("📥 正在解析材料..."):
        # 提取字段（多文档合并）
        fields = extract_document_fields(doc_paths)
        # 提取表格数据（多表格合并）
        table_datas = extract_table_data(table_paths) if table_paths else {}
        
        # 自动更新材料类型（同步识别结果）
        auto_material_type = fields["材料类型"]
        if auto_material_type != selected_material_type:
            st.warning(f"⚠️ 自动识别材料类型为【{auto_material_type}】，已同步更新选择！")
            selected_material_type = auto_material_type

    # 2. 加载规则
    with st.spinner(f"📜 正在加载{selected_material_type}-{selected_specialty}专业规则..."):
        audit_rules = load_rules(selected_material_type, selected_specialty)
        rule_count = get_rule_count(audit_rules)

    # 3. 执行审核
    with st.spinner("🔍 正在执行审核，请稍候..."):
        auditor = MaterialAuditor(audit_rules)
        errors = auditor.audit(fields, table_datas)

    # 4. 展示审核结果
    st.markdown("---")
    st.markdown("<h2 style='color:#2d3748;margin-bottom:20px;'>✅ 审核结果</h2>", unsafe_allow_html=True)
    
    # 结果卡片
    audit_info = {
        "material_type": selected_material_type,
        "specialty": selected_specialty,
        "audit_time": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "project_name": fields.get("项目名称", "未知项目")
    }
    result_html = format_error_list(errors)
    create_card(
        result_html,
        title=f"审核概况：{selected_material_type} - {selected_specialty}专业（共{rule_count}条规则）"
    )

    # 核心信息展开栏
    with st.expander("📋 材料核心信息（可展开核对）", expanded=False):
        col_info1, col_info2 = st.columns(2, gap="large")
        with col_info1:
            st.write("### 基础信息")
            st.write(f"• 材料类型：{selected_material_type}")
            st.write(f"• 审核专业：{selected_specialty}")
            st.write(f"• 审核时间：{audit_info['audit_time']}")
            st.write(f"• 项目名称：{fields.get('项目名称', '未提取到')}")
            st.write(f"• 项目编号：{fields.get('项目编号', '未提取到')}")
            st.write(f"• 已解析文档数：{len(doc_paths)}")
            st.write(f"• 已解析表格数：{len(table_paths)}")
        with col_info2:
            st.write("### 核心字段")
            for key, value in fields.items():
                if key not in ["材料类型", "项目名称", "项目编号"]:
                    st.write(f"• {key}：{value if value else '未提取到'}")

    # 报告导出
    st.markdown("---")
    st.markdown("<h3 style='color:#2d3748;margin-bottom:15px;'>📤 导出报告</h3>", unsafe_allow_html=True)
    col_export1, col_export2 = st.columns(2, gap="large")
    with col_export1:
        create_card(
            content="""
            <p style='color:#666;margin-bottom:10px;'>包含基础信息、审核结果、核心字段</p>
            """,
            title="Excel报告导出"
        )
        if st.button("下载Excel报告", use_container_width=True):
            excel_path = export_excel_report(audit_info, errors, fields)
            with open(excel_path, "rb") as f:
                st.download_button(
                    "📥 点击下载",
                    f,
                    file_name=excel_path.split("/")[-1],
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True
                )
            st.success(f"✅ 报告已保存至：{excel_path}")
    with col_export2:
        create_card(
            content="""
            <p style='color:#666;margin-bottom:10px;'>标准Word格式，可直接用于汇报归档</p>
            """,
            title="Word报告导出"
        )
        if st.button("下载Word报告", use_container_width=True):
            word_path = export_word_report(audit_info, errors, fields)
            with open(word_path, "rb") as f:
                st.download_button(
                    "📥 点击下载",
                    f,
                    file_name=word_path.split("/")[-1],
                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                    use_container_width=True
                )
            st.success(f"✅ 报告已保存至：{word_path}")

# 模板管理功能
st.markdown("---")

# 根据模板操作类型显示不同界面
if template_action == "创建模板":
    st.markdown("<h2 style='color:#2d3748;margin-bottom:20px;'>✨ 创建新模板</h2>", unsafe_allow_html=True)
    
    # 新建模板表单
    create_col1, create_col2 = st.columns(2, gap="large")
    with create_col1:
        create_material_type = st.selectbox(
            "材料类型",
            MATERIAL_TYPES,
            help="选择要创建模板的材料类型"
        )
    with create_col2:
        create_specialty = st.selectbox(
            "专业类型",
            SPECIALTIES,
            help="选择要创建模板的专业类型"
        )
    
    create_template_name = st.text_input(
        "模板名称",
        value=f"{create_material_type}-{create_specialty}",
        help="为新模板设置一个易于识别的名称"
    )
    
    # 检查模板是否已存在
    existing_template_path = os.path.join(RULES_DIR, create_material_type, create_specialty, f"{create_specialty}_rules.json")
    if os.path.exists(existing_template_path):
        st.warning(f"⚠️ 该专业模板已存在！将覆盖现有模板。")
    
    # 创建按钮
    create_btn = st.button("🚀 创建模板", type="primary", use_container_width=True)
    
    if create_btn:
        # 创建新模板结构
        new_template = {
            "模板名称": create_template_name,
            "完整性规则": [],
            "逻辑性规则": [],
            "格式规则": []
        }
        
        # 保存新模板
        save_rules(create_material_type, create_specialty, new_template)
        
        # 更新session_state中的模板信息
        st.session_state.selected_template = {
            "material_type": create_material_type,
            "specialty": create_specialty,
            "template_name": create_template_name,
            "path": existing_template_path,
            "rule_count": 0
        }
        
        st.success(f"✅ 模板创建成功！已创建：{create_material_type} - {create_template_name}")
        st.rerun()
else:
    # 当前专业模板编辑功能
    st.markdown("<h2 style='color:#2d3748;margin-bottom:20px;'>📝 当前专业模板编辑</h2>", unsafe_allow_html=True)
    
    # 获取当前专业类型的所有模板
    templates = []
    for material_type in MATERIAL_TYPES:
        templates.extend(get_templates_for_specialty(material_type, selected_specialty))
    
    # 使用session_state中的模板信息，确保与侧边栏选择同步
    
    if st.session_state.selected_template:
        selected_template = st.session_state.selected_template
        
        # 显示当前编辑的模板信息
        st.markdown(f"**当前编辑模板**: {selected_template['material_type']} - {selected_template['template_name']}")
        st.markdown(f"**专业类型**: {selected_template['specialty']}")
        st.markdown(f"**规则数量**: {selected_template['rule_count']}条")
        
        # 加载选中的模板规则
        current_rules = load_rules(selected_template['material_type'], selected_template['specialty'])
        
        # 显示模板名称编辑
        template_name = st.text_input("模板名称", value=current_rules.get("模板名称", f"{selected_template['material_type']}-{selected_template['specialty']}"), 
                                     help="为当前专业模板设置一个易于识别的名称")
        
        # 更新规则中的模板名称
        if template_name != current_rules.get("模板名称", ""):
            current_rules["模板名称"] = template_name
        
        # 规则类型选择
        rule_type = st.selectbox(
            "选择规则类型",
            ["完整性规则", "逻辑性规则", "格式规则"],
            help="选择需要新增/修改的规则类型"
        )
        
        # 规则操作：新增 / 修改 / 删除
        col_op1, col_op2, col_op3 = st.columns(3, gap="large")
        with col_op1:
            st.subheader("操作")
            add_rule = st.button("➕ 新增规则", use_container_width=True)
        with col_op2:
            st.subheader("选择规则")
            # 生成规则选项（显示字段名称+错误提示）
            current_type_rules = current_rules.get(rule_type, [])
            rule_options = []
            for rule in current_type_rules:
                rule_name = rule["字段"] if "字段" in rule else rule.get("字段1", "未命名规则")
                rule_desc = rule["错误提示"][:25] + "..." if len(rule["错误提示"]) > 25 else rule["错误提示"]
                rule_options.append(f"{rule_name} - {rule_desc}")
            selected_rule_idx = st.selectbox(
                "",
                range(len(current_type_rules)),
                format_func=lambda x: rule_options[x] if rule_options else "无规则可选择",
                disabled=len(current_type_rules) == 0,
                help="选择需要修改或删除的规则"
            ) if current_type_rules else None
        with col_op3:
            st.subheader("删除规则")
            delete_rule = st.button("🗑️ 删除选中规则", use_container_width=True, disabled=len(current_type_rules) == 0)
        
        # 渲染对应规则表单
        st.markdown("---")
        form_container = st.container()
        new_rule = None
        with form_container:
            if rule_type == "完整性规则":
                new_rule = render_completeness_form(current_type_rules[selected_rule_idx] if selected_rule_idx is not None else None)
            elif rule_type == "逻辑性规则":
                new_rule = render_logic_form(current_type_rules[selected_rule_idx] if selected_rule_idx is not None else None)
            else:  # 格式规则
                new_rule = render_format_form(current_type_rules[selected_rule_idx] if selected_rule_idx is not None else None)
        
        # 保存规则
        st.markdown("---")
        col_save, col_cancel = st.columns([1, 4])
        with col_save:
            save_btn = st.button("💾 保存规则", type="primary", use_container_width=True)
        
        if save_btn:
            if delete_rule and selected_rule_idx is not None:
                # 删除规则
                current_type_rules.pop(selected_rule_idx)
                current_rules[rule_type] = current_type_rules
                # 更新模板名称
                if template_name:
                    current_rules["模板名称"] = template_name
                save_rules(selected_template['material_type'], selected_template['specialty'], current_rules)
                st.success("✅ 规则删除成功！", icon="✅")
                st.rerun()
            elif new_rule:
                if add_rule:
                    # 新增规则
                    current_type_rules.append(new_rule)
                else:
                    # 修改规则
                    if selected_rule_idx is None:
                        st.warning("❌ 请选择要修改的规则！", icon="⚠️")
                        st.stop()
                    current_type_rules[selected_rule_idx] = new_rule
                current_rules[rule_type] = current_type_rules
                # 更新模板名称
                if template_name:
                    current_rules["模板名称"] = template_name
                save_rules(selected_template['material_type'], selected_template['specialty'], current_rules)
                st.success("✅ 规则保存成功！", icon="✅")
                st.rerun()
            else:
                st.warning("❌ 请填写完整规则信息！", icon="⚠️")
        
        # 预览当前规则
        st.markdown("---")
        st.markdown("<h3 style='color:#2d3748;margin-bottom:15px;'>🔍 当前规则预览</h3>", unsafe_allow_html=True)
        
        preview_col1, preview_col2 = st.columns(2)
        with preview_col1:
            st.markdown("**完整性规则**")
            completeness_rules = current_rules.get("完整性规则", [])
            if completeness_rules:
                for i, rule in enumerate(completeness_rules):
                    st.caption(f"{i+1}. {rule['字段']} ({'必填' if rule['必填'] else '非必填'}) - {rule['错误提示']}")
            else:
                st.caption("暂无完整性规则")
        
        with preview_col2:
            st.markdown("**逻辑性规则**")
            logic_rules = current_rules.get("逻辑性规则", [])
            if logic_rules:
                for i, rule in enumerate(logic_rules):
                    st.caption(f"{i+1}. {rule.get('字段1', '')} - {rule['校验逻辑']} - {rule['错误提示']}")
            else:
                st.caption("暂无逻辑性规则")
        
        st.markdown("**格式规则**")
        format_rules = current_rules.get("格式规则", [])
        if format_rules:
            for i, rule in enumerate(format_rules):
                st.caption(f"{i+1}. {rule['字段']} ({rule['格式']}) - {rule['错误提示']}")
        else:
            st.caption("暂无格式规则")
    else:
        st.info("当前专业暂无可用模板，请先创建模板")



# 底部说明
st.markdown("---")
st.markdown("""
📌 **使用说明**：
1. 选择上传方式（单文件/文件夹），支持Word/PDF/Excel/CSV格式
2. 侧边栏选择审核专业和材料类型（支持自动识别设计变更）
3. 点击「开始审核」，自动完成多文档/多表格的完整性/逻辑性/格式校验
4. 支持导出Excel/Word报告，规则可通过可视化表单自定义修改
⚠️ 安全提示：所有文件仅在本地处理，临时文件可手动清理，无数据泄露风险！
""")

# 版权信息
st.markdown("---")
st.markdown("""
©️ **版权信息**：
本工具由CMDI设计开发，仅用于内部审核，不涉及任何商业用途。有任何修改和建议请联系QQ：4270432
""")