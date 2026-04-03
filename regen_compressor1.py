import streamlit as st
import pandas as pd
import numpy as np
from io import BytesIO
from docx import Document
import datetime

# ========== 页面配置 ==========
st.set_page_config(page_title="再生系统计算工具", layout="wide")
st.title("🔥 再生风量与压缩机功率计算工具")
st.markdown("本工具用于计算催化剂再生过程中焦炭燃烧所需风量、反应产物组成，并计算压缩机功率。")

# ========== 侧边栏：用户输入 ==========
with st.sidebar:
    st.header("📥 基本参数输入")
    
    # 1. 再生工艺参数
    st.subheader("再生工艺")
    N2_flow = st.number_input("氮气流量 (Nm³/h)", value=5000.0, step=100.0, format="%.2f")
    air_flow = st.number_input("净化风流量 (Nm³/h)", value=10000.0, step=100.0, format="%.2f")
    O2_percent = st.number_input("净化风中氧气摩尔分率 (%)", value=21.0, step=0.5, format="%.1f") / 100.0
    
    regen_days = st.number_input("再生天数 (天)", value=7.0, step=1.0, format="%.1f")
    catalyst_load = st.number_input("催化剂装填量 (kg)", value=100000.0, step=1000.0, format="%.0f")
    coke_rate = st.number_input("结焦率 (%, 焦炭质量占催化剂比例)", value=16.0, step=0.5, format="%.2f") / 100.0
    
    # 实际反应条件（用于体积折算）
    st.subheader("反应条件 (体积折算)")
    react_temp = st.number_input("实际反应温度 (°C)", value=650.0, step=10.0, format="%.1f")
    react_press = st.number_input("实际反应压力 (kPa, 绝压)", value=200.0, step=10.0, format="%.1f")
    
    st.subheader("⚙️ 反应分配比例")
    st.markdown("**碳的两种反应路径比例**")
    f1 = st.slider("C + O₂ → CO₂ 的碳占比 (%)", min_value=0, max_value=100, value=95, step=1) / 100.0
    f2 = 1 - f1
    st.info(f"C + CO₂ → 2CO 的碳占比: {f2*100:.1f}%")
    st.caption("合理性注释：在常规催化裂化再生器中，氧气充足时主要生成CO₂，占比通常90~98%；局部缺氧或高温下可能发生CO₂气化反应（C+CO₂），占比一般不超过10%。该比例影响耗氧量和反应热，用户可根据实际工艺调整。")
    
    st.subheader("🔄 压缩机效率 (默认经验值)")
    eff_poly = st.number_input("多变效率 η_poly", value=0.80, min_value=0.5, max_value=0.95, step=0.01,
                                help="等熵效率的替代，反映气体压缩过程不可逆程度，工业离心压缩机常用0.75~0.85。")
    eff_mech = st.number_input("机械效率 η_mech", value=0.97, min_value=0.9, max_value=0.99, step=0.01,
                                help="轴承、齿轮等机械损失，一般0.95~0.98。")
    eff_motor = st.number_input("电机效率 η_motor", value=0.95, min_value=0.9, max_value=0.99, step=0.01,
                                help="电动机效率，大型电机通常0.92~0.96。")
    st.caption("效率说明：上述效率为推荐默认值，适用于初步能耗估算。实际值需根据设备选型确定。")

# ========== 核心计算函数 ==========
def calculate_carbon_and_oxygen(coke_rate, catalyst_load, regen_days, N2_flow, air_flow, O2_percent, f1, f2, react_temp, react_press):
    """
    计算焦炭总量、碳摩尔流量、所需氧气流量、产物组成等
    返回：结果字典
    """
    # 总焦炭量 (kg)
    total_coke = catalyst_load * coke_rate
    # 碳的摩尔流量 (kmol/h) —— 假设焦炭全部为碳
    C_kmol_total = total_coke / 12.0   # kmol
    # 所需除碳速率 (kmol/h)
    C_kmol_per_hour = C_kmol_total / (regen_days * 24.0)
    
    # 单位时间总气体摩尔流量 (kmol/h) 标况下 1 kmol = 22.414 Nm³
    N2_molar = N2_flow / 22.414
    air_molar = air_flow / 22.414
    O2_molar_in_air = air_molar * O2_percent
    N2_molar_in_air = air_molar * (1 - O2_percent)
    total_inert_N2 = N2_molar + N2_molar_in_air
    total_O2_supply = O2_molar_in_air
    
    # 理论需氧量：只有 C+O2 反应消耗氧，需氧摩尔流量 = f1 * C_kmol_per_hour
    O2_required = f1 * C_kmol_per_hour
    
    # 判断氧气是否充足
    oxygen_sufficient = total_O2_supply >= O2_required - 1e-6
    if not oxygen_sufficient:
        return {"error": "氧气供应不足，无法完全燃烧焦炭！请增加净化风量或降低结焦率/延长再生天数。",
                "oxygen_sufficient": False}
    
    # 完全反应后产物计算 (单位时间，kmol/h)
    O2_consumed = O2_required
    O2_remaining = total_O2_supply - O2_consumed
    CO2_generated_from_O2 = f1 * C_kmol_per_hour
    CO_generated_from_CO2 = 2 * f2 * C_kmol_per_hour
    CO2_consumed = f2 * C_kmol_per_hour
    CO2_net = CO2_generated_from_O2 - CO2_consumed
    
    # 最终气体组分（每小时）
    final_components = {
        "N2": total_inert_N2,
        "O2": O2_remaining,
        "CO2": CO2_net,
        "CO": CO_generated_from_CO2
    }
    total_molar_final = sum(final_components.values())
    mole_fractions = {comp: val/total_molar_final for comp, val in final_components.items()}
    
    # 反应热计算 (每小时)
    heat_O2 = C_kmol_per_hour * f1 * (-393.5)   # kJ/h
    heat_CO2 = C_kmol_per_hour * f2 * 172.5     # kJ/h
    heat_total_hour = heat_O2 + heat_CO2        # kJ/h
    
    # 实际工况体积流量（每小时）
    T_std = 273.15
    P_std = 101.325
    T_react = react_temp + 273.15
    P_react = react_press
    total_vol_std_h = N2_flow + air_flow
    actual_vol_h = total_vol_std_h * (T_react / T_std) * (P_std / P_react)
    
    # 返回结果
    result = {
        "oxygen_sufficient": True,
        "total_coke_kg": total_coke,
        "C_kmol_total": C_kmol_total,
        "C_kmol_per_hour": C_kmol_per_hour,
        "O2_supply_kmol_h": total_O2_supply,
        "O2_required_kmol_h": O2_required,
        "final_components": final_components,
        "total_molar_final_kmol_h": total_molar_final,
        "mole_fractions": mole_fractions,
        "heat_reaction_O2_kJ_h": heat_O2,
        "heat_reaction_CO2_kJ_h": heat_CO2,
        "heat_reaction_total_kJ_h": heat_total_hour,
        "heat_power_MW": heat_total_hour / 3600 / 1000,
        "actual_vol_flow_m3h": actual_vol_h,
        "N2_flow_std": N2_flow,
        "air_flow_std": air_flow,
        "f1": f1, "f2": f2,
        "regen_days": regen_days,
        "catalyst_load": catalyst_load,
        "coke_rate": coke_rate,
    }
    return result

def compressor_power(components_molar_kmol_h, mole_frac, inlet_pressure_kPa, outlet_pressure_kPa,
                     inlet_temp_C, eff_poly, eff_mech, eff_motor, pressure_type="绝压"):
    """
    计算压缩机功率
    """
    # 压力转换
    atm_p = 101.325
    if pressure_type == "表压":
        p1 = inlet_pressure_kPa + atm_p
        p2 = outlet_pressure_kPa + atm_p
    else:
        p1 = inlet_pressure_kPa
        p2 = outlet_pressure_kPa
    
    # 平均分子量
    mol_weight = {"N2": 28.0134, "O2": 31.9988, "CO2": 44.0095, "CO": 28.0101}
    M_avg = sum(mole_frac[comp] * mol_weight[comp] for comp in mole_frac if comp in mol_weight)
    
    # 质量流量
    total_molar_kmol_h = components_molar_kmol_h
    mass_flow_kg_h = total_molar_kmol_h * M_avg
    mass_flow_kg_s = mass_flow_kg_h / 3600.0
    
    T1 = inlet_temp_C + 273.15
    
    # 绝热指数
    k_vals = {"N2":1.4, "O2":1.4, "CO2":1.3, "CO":1.4}
    k_avg = sum(mole_frac[comp] * k_vals.get(comp, 1.4) for comp in mole_frac if comp in k_vals)
    rp = p2 / p1
    
    # 多变指数
    temp = (k_avg - 1) / (k_avg * eff_poly)
    if temp >= 1:
        n = 1e6
    else:
        n = 1 / (1 - temp)
    
    R_univ = 8.314  # kJ/(kmol·K)
    R_specific = R_univ / M_avg
    exponent = (n-1)/n
    if rp > 1:
        power_shaft = mass_flow_kg_s * R_specific * T1 * (n/(n-1)) * (rp**exponent - 1) / eff_poly
    else:
        power_shaft = 0.0
    
    power_actual = power_shaft / (eff_mech * eff_motor)
    
    return {
        "power_shaft_kW": power_shaft,
        "power_actual_kW": power_actual,
        "M_avg": M_avg,
        "mass_flow_kg_h": mass_flow_kg_h,
        "k_avg": k_avg,
        "n": n,
        "p1_abs_kPa": p1,
        "p2_abs_kPa": p2,
        "rp": rp,
        "inlet_temp_C": inlet_temp_C,
        "eff_poly": eff_poly,
        "eff_mech": eff_mech,
        "eff_motor": eff_motor,
    }

# ========== 主界面 ==========
tab1, tab2 = st.tabs(["📊 再生反应计算", "⚙️ 压缩机功率计算"])

with tab1:
    st.header("焦炭燃烧与产物组成")
    res = calculate_carbon_and_oxygen(coke_rate, catalyst_load, regen_days, N2_flow, air_flow, O2_percent, f1, f2, react_temp, react_press)
    
    if "error" in res:
        st.error(res["error"])
    else:
        col1, col2 = st.columns(2)
        with col1:
            st.subheader("🔢 焦炭与氧气平衡")
            st.metric("总焦炭量", f"{res['total_coke_kg']:.1f} kg")
            st.metric("碳总摩尔量", f"{res['C_kmol_total']:.1f} kmol")
            st.metric("所需除碳速率", f"{res['C_kmol_per_hour']:.2f} kmol/h")
            st.metric("净化风供氧量", f"{res['O2_supply_kmol_h']:.2f} kmol/h")
            st.metric("理论需氧量 (C+O₂反应)", f"{res['O2_required_kmol_h']:.2f} kmol/h")
            if res['oxygen_sufficient']:
                st.success("✅ 氧气供应充足，焦炭可完全燃烧")
            else:
                st.error("❌ 氧气不足，请调整参数")
        
        with col2:
            st.subheader("🔥 反应热")
            st.metric("C + O₂ → CO₂ 放热量", f"{res['heat_reaction_O2_kJ_h']:,.0f} kJ/h", delta="放热")
            st.metric("C + CO₂ → 2CO 吸热量", f"{res['heat_reaction_CO2_kJ_h']:,.0f} kJ/h", delta="吸热")
            st.metric("总反应热 (净放热)", f"{res['heat_reaction_total_kJ_h']:,.0f} kJ/h")
            st.metric("热功率", f"{res['heat_power_MW']:.2f} MW")
            st.caption(f"注：C+O₂反应放热 -393.5 kJ/mol C，C+CO₂吸热 +172.5 kJ/mol C，当前比例 f1={f1:.2f}, f2={f2:.2f}")
            
            st.metric("实际工况体积流量", f"{res['actual_vol_flow_m3h']:.1f} m³/h")
            st.caption(f"基于温度 {react_temp}°C，压力 {react_press} kPa (绝压) 折算")
        
        st.subheader("📦 反应后气体组成 (单位时间)")
        df_comp = pd.DataFrame({
            "组分": list(res['final_components'].keys()),
            "摩尔流量 (kmol/h)": list(res['final_components'].values()),
            "摩尔分率 (%)": [v*100 for v in res['mole_fractions'].values()]
        })
        st.dataframe(df_comp, use_container_width=True)
        
        st.metric("总气体摩尔流量 (kmol/h)", f"{res['total_molar_final_kmol_h']:.2f}")
        st.metric("总标况体积流量 (Nm³/h)", f"{res['total_molar_final_kmol_h'] * 22.414:.1f}")
        
        st.subheader("🔍 单独产物流量 (CO, CO₂, 剩余O₂)")
        product_flows = {k:v for k,v in res['final_components'].items() if k in ['CO','CO₂','O₂']}
        df_prod = pd.DataFrame(product_flows.items(), columns=["组分", "kmol/h"])
        st.dataframe(df_prod)
        
        # 导出按钮
        if st.button("📄 导出反应计算结果为 Word"):
            doc = Document()
            doc.add_heading('再生反应计算结果', 0)
            doc.add_paragraph(f'生成时间：{datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")}')
            doc.add_heading('输入参数', level=1)
            p = doc.add_paragraph()
            p.add_run(f'氮气流量: {N2_flow} Nm³/h\n')
            p.add_run(f'净化风流量: {air_flow} Nm³/h (氧含量 {O2_percent*100:.1f}%)\n')
            p.add_run(f'再生天数: {regen_days} 天\n')
            p.add_run(f'催化剂装填量: {catalyst_load} kg\n')
            p.add_run(f'结焦率: {coke_rate*100:.2f}%\n')
            p.add_run(f'反应温度: {react_temp} °C, 压力: {react_press} kPa (绝压)\n')
            p.add_run(f'反应分配: C+O₂→CO₂占比 {f1*100:.1f}%, C+CO₂→2CO占比 {f2*100:.1f}%\n')
            
            doc.add_heading('计算结果', level=1)
            doc.add_paragraph(f'总焦炭量: {res["total_coke_kg"]:.1f} kg')
            doc.add_paragraph(f'所需除碳速率: {res["C_kmol_per_hour"]:.2f} kmol/h')
            doc.add_paragraph(f'供氧量: {res["O2_supply_kmol_h"]:.2f} kmol/h, 需氧量: {res["O2_required_kmol_h"]:.2f} kmol/h')
            doc.add_paragraph(f'C+O₂放热量: {res["heat_reaction_O2_kJ_h"]:,.0f} kJ/h')
            doc.add_paragraph(f'C+CO₂吸热量: {res["heat_reaction_CO2_kJ_h"]:,.0f} kJ/h')
            doc.add_paragraph(f'总反应热（每小时）: {res["heat_reaction_total_kJ_h"]:,.0f} kJ/h')
            doc.add_paragraph(f'热功率: {res["heat_power_MW"]:.2f} MW')
            doc.add_paragraph(f'实际体积流量: {res["actual_vol_flow_m3h"]:.1f} m³/h')
            
            doc.add_heading('最终气体组成 (摩尔流量 kmol/h)', level=2)
            table = doc.add_table(rows=1, cols=3)
            hdr_cells = table.rows[0].cells
            hdr_cells[0].text = '组分'
            hdr_cells[1].text = '摩尔流量 (kmol/h)'
            hdr_cells[2].text = '摩尔分率 (%)'
            for comp, flow in res['final_components'].items():
                row_cells = table.add_row().cells
                row_cells[0].text = comp
                row_cells[1].text = f'{flow:.2f}'
                row_cells[2].text = f'{res["mole_fractions"][comp]*100:.2f}'
            
            doc.add_paragraph('注：产物组成为单位时间（每小时）流量。')
            bio = BytesIO()
            doc.save(bio)
            st.download_button(label="下载 Word 文档", data=bio.getvalue(), file_name="再生反应结果.docx", mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document")

with tab2:
    st.header("压缩机功率计算")
    if 'res' in locals() and res and 'error' not in res:
        final_components = res['final_components']
        total_molar = res['total_molar_final_kmol_h']
        mole_frac = res['mole_fractions']
        
        st.subheader("压缩机进口条件")
        col1, col2 = st.columns(2)
        with col1:
            inlet_temp = st.number_input("进口温度 (°C)", value=40.0, step=5.0, format="%.1f")
            pressure_type = st.radio("压力输入方式", ["绝压", "表压"], horizontal=True)
        with col2:
            inlet_p = st.number_input("进口压力 (kPa)", value=101.3, step=10.0, format="%.1f")
            outlet_p = st.number_input("出口压力 (kPa)", value=500.0, step=50.0, format="%.1f")
        
        comp_res = compressor_power(total_molar, mole_frac, inlet_p, outlet_p, inlet_temp,
                                     eff_poly, eff_mech, eff_motor, pressure_type)
        
        st.subheader("📈 压缩机性能参数")
        col3, col4 = st.columns(2)
        with col3:
            st.metric("平均分子量", f"{comp_res['M_avg']:.3f} kg/kmol")
            st.metric("质量流量", f"{comp_res['mass_flow_kg_h']:.1f} kg/h")
            st.metric("绝热指数 k", f"{comp_res['k_avg']:.3f}")
            st.metric("多变指数 n", f"{comp_res['n']:.3f}")
        with col4:
            st.metric("压缩比", f"{comp_res['rp']:.3f}")
            st.metric("进口绝对压力", f"{comp_res['p1_abs_kPa']:.1f} kPa")
            st.metric("出口绝对压力", f"{comp_res['p2_abs_kPa']:.1f} kPa")
            st.metric("进口温度", f"{comp_res['inlet_temp_C']:.1f} °C")
        
        st.subheader("⚡ 功率计算结果")
        col5, col6 = st.columns(2)
        with col5:
            st.metric("轴功率 (压缩机轴功率)", f"{comp_res['power_shaft_kW']:.2f} kW")
            st.caption("该功率为压缩机轴所需功率，反映气体压缩的直接能耗。")
        with col6:
            st.metric("实际功率 (电机输入功率)", f"{comp_res['power_actual_kW']:.2f} kW")
            st.caption("该功率考虑了机械效率和电机效率，是整体能耗参考值。")
        st.info("💡 **能耗参考建议**：初步计算能耗时，应使用**实际功率**（电机输入功率），因为它包含了电机和机械传动损失，更接近实际耗电量。")
        
        st.write("**效率设定**")
        eff_df = pd.DataFrame({
            "效率类型": ["多变效率 η_poly", "机械效率 η_mech", "电机效率 η_motor"],
            "数值": [comp_res['eff_poly'], comp_res['eff_mech'], comp_res['eff_motor']],
            "说明": ["反映气体压缩过程不可逆程度", "轴承/齿轮等机械损失", "电动机效率"]
        })
        st.dataframe(eff_df, use_container_width=True)
        
        if st.button("📄 导出压缩机计算结果为 Word"):
            doc2 = Document()
            doc2.add_heading('压缩机功率计算结果', 0)
            doc2.add_paragraph(f'生成时间：{datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")}')
            doc2.add_heading('进口气体组成 (来自再生反应)', level=1)
            table2 = doc2.add_table(rows=1, cols=2)
            hdr = table2.rows[0].cells
            hdr[0].text = '组分'
            hdr[1].text = '摩尔分率 (%)'
            for comp, mf in mole_frac.items():
                row = table2.add_row().cells
                row[0].text = comp
                row[1].text = f'{mf*100:.2f}'
            doc2.add_paragraph(f'总摩尔流量: {total_molar:.2f} kmol/h')
            doc2.add_paragraph(f'质量流量: {comp_res["mass_flow_kg_h"]:.1f} kg/h')
            doc2.add_heading('压缩机工况', level=1)
            doc2.add_paragraph(f'进口压力: {comp_res["p1_abs_kPa"]:.1f} kPa (绝压)')
            doc2.add_paragraph(f'出口压力: {comp_res["p2_abs_kPa"]:.1f} kPa (绝压)')
            doc2.add_paragraph(f'进口温度: {comp_res["inlet_temp_C"]:.1f} °C')
            doc2.add_heading('效率参数', level=1)
            doc2.add_paragraph(f'多变效率 η_poly = {comp_res["eff_poly"]:.3f}')
            doc2.add_paragraph(f'机械效率 η_mech = {comp_res["eff_mech"]:.3f}')
            doc2.add_paragraph(f'电机效率 η_motor = {comp_res["eff_motor"]:.3f}')
            doc2.add_heading('功率结果', level=1)
            doc2.add_paragraph(f'轴功率: {comp_res["power_shaft_kW"]:.2f} kW')
            doc2.add_paragraph(f'实际功率 (电机输入): {comp_res["power_actual_kW"]:.2f} kW')
            doc2.add_paragraph('能耗参考：初步计算应使用实际功率。')
            bio2 = BytesIO()
            doc2.save(bio2)
            st.download_button(label="下载压缩机结果 Word 文档", data=bio2.getvalue(), file_name="压缩机功率结果.docx", mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document")
    else:
        st.warning("请先在「再生反应计算」选项卡中确保参数有效（氧气充足），才能进行压缩机功率计算。")

st.markdown("---")
st.caption("本工具基于热力学和反应计量学，默认值及经验公式适用于初步工程估算。实际项目请结合工艺包和厂家数据进行校核。")
