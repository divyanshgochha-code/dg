import streamlit as st
import pandas as pd
import plotly.graph_objects as go
import os
import random

# Set page configuration
st.set_page_config(
    page_title="Smart Diet & Client Macro Analyzer",
    page_icon="🥗",
    layout="wide",
    initial_sidebar_state="expanded"
)

# Custom CSS for Premium Design
st.markdown("""
<style>
    @import url('https://fonts.googleapis.com/css2?family=Outfit:wght@300;400;500;600;700;800&family=Plus+Jakarta+Sans:wght@300;400;500;600;700;800&display=swap');

    html, body, [class*="css"], .stApp {
        font-family: 'Outfit', 'Plus Jakarta Sans', -apple-system, BlinkMacSystemFont, sans-serif;
    }

    /* Main Container Styles */
    .block-container {
        padding-top: 2rem;
        padding-bottom: 2rem;
    }

    /* Glassmorphic header card */
    .header-container {
        background: linear-gradient(135deg, rgba(26, 36, 57, 0.9) 0%, rgba(15, 23, 42, 0.95) 100%);
        padding: 2.2rem;
        border-radius: 20px;
        border: 1px solid rgba(255, 255, 255, 0.08);
        box-shadow: 0 10px 30px rgba(0, 0, 0, 0.3);
        margin-bottom: 2rem;
        position: relative;
        overflow: hidden;
    }
    
    .header-container::before {
        content: "";
        position: absolute;
        top: 0;
        left: 0;
        width: 100%;
        height: 4px;
        background: linear-gradient(90deg, #10b981, #06b6d4, #6366f1);
    }

    .header-title {
        font-size: 2.4rem;
        font-weight: 800;
        margin: 0;
        background: linear-gradient(120deg, #ffffff 40%, #a5b4fc 100%);
        -webkit-background-clip: text;
        -webkit-text-fill-color: transparent;
    }

    .header-subtitle {
        color: #94a3b8;
        font-size: 1.05rem;
        margin-top: 0.5rem;
        font-weight: 400;
    }

    /* Premium Metric Card Grid */
    .metric-grid {
        display: grid;
        grid-template-columns: repeat(auto-fit, minmax(130px, 1fr));
        gap: 1rem;
        margin-top: 1rem;
        margin-bottom: 1.5rem;
    }

    .metric-card {
        background: rgba(30, 41, 59, 0.45);
        backdrop-filter: blur(10px);
        -webkit-backdrop-filter: blur(10px);
        border: 1px solid rgba(255, 255, 255, 0.06);
        border-radius: 16px;
        padding: 1.2rem;
        text-align: center;
        transition: all 0.3s cubic-bezier(0.4, 0, 0.2, 1);
        box-shadow: 0 4px 6px -1px rgba(0, 0, 0, 0.1);
    }

    .metric-card:hover {
        transform: translateY(-4px);
        border-color: rgba(255, 255, 255, 0.15);
        box-shadow: 0 10px 15px -3px rgba(0, 0, 0, 0.2);
    }

    .metric-card.calories { border-left: 4px solid #f59e0b; }
    .metric-card.protein { border-left: 4px solid #06b6d4; }
    .metric-card.carbs { border-left: 4px solid #10b981; }
    .metric-card.fat { border-left: 4px solid #ef4444; }

    .metric-val {
        font-size: 1.6rem;
        font-weight: 800;
        margin-top: 0.25rem;
        color: #f8fafc;
    }

    .metric-lbl {
        font-size: 0.75rem;
        color: #94a3b8;
        font-weight: 600;
        text-transform: uppercase;
        letter-spacing: 0.05em;
    }

    /* Section Headings */
    .section-title {
        font-size: 1.3rem;
        font-weight: 700;
        color: #f8fafc;
        margin-top: 1rem;
        margin-bottom: 1rem;
        border-left: 4px solid #06b6d4;
        padding-left: 0.6rem;
        letter-spacing: 0.02em;
    }

    /* Sub-stats for detailed items */
    .sub-stat-grid {
        display: grid;
        grid-template-columns: repeat(3, 1fr);
        gap: 0.5rem;
        margin-top: 0.8rem;
    }
    .sub-stat-item {
        background: rgba(30, 41, 59, 0.25);
        border: 1px solid rgba(255, 255, 255, 0.03);
        border-radius: 10px;
        padding: 0.5rem;
        text-align: center;
    }
    .sub-stat-val {
        font-size: 1rem;
        font-weight: 700;
        color: #f1f5f9;
    }
    .sub-stat-lbl {
        font-size: 0.7rem;
        color: #94a3b8;
    }

    /* Info text */
    .metadata-text {
        font-size: 0.85rem;
        color: #64748b;
        margin-top: 0.8rem;
    }

    /* Custom styled buttons */
    div.stButton > button {
        background: linear-gradient(135deg, #06b6d4 0%, #0891b2 100%) !important;
        color: white !important;
        border: none !important;
        padding: 0.5rem 1.5rem !important;
        border-radius: 10px !important;
        font-weight: 600 !important;
        box-shadow: 0 4px 6px rgba(6, 182, 212, 0.2) !important;
        transition: all 0.2s ease !important;
    }
    div.stButton > button:hover {
        transform: translateY(-2px) !important;
        box-shadow: 0 6px 12px rgba(6, 182, 212, 0.4) !important;
        background: linear-gradient(135deg, #0891b2 0%, #0e7490 100%) !important;
    }

    /* Clear log styling */
    div.stButton > button[key="clear_log_btn"] {
        background: linear-gradient(135deg, #ef4444 0%, #dc2626 100%) !important;
        box-shadow: 0 4px 6px rgba(239, 68, 68, 0.2) !important;
    }
    div.stButton > button[key="clear_log_btn"]:hover {
        background: linear-gradient(135deg, #dc2626 0%, #b91c1c 100%) !important;
        box-shadow: 0 6px 12px rgba(239, 68, 68, 0.4) !important;
    }
</style>
""", unsafe_allow_html=True)


# --- DATA LOADING ---
@st.cache_data
def load_food_data():
    file_path = "MACROS.xlsx"
    if not os.path.exists(file_path):
        st.error(f"Error: {file_path} not found in the workspace.")
        return pd.DataFrame()
    df_loaded = pd.read_excel(file_path)
    df_loaded.columns = df_loaded.columns.str.strip()
    return df_loaded

@st.cache_data
def load_client_data():
    file_path = "healthy_diet_calorie_intake.csv"
    if not os.path.exists(file_path):
        st.error(f"Error: {file_path} not found in the workspace.")
        return pd.DataFrame()
    df_loaded = pd.read_csv(file_path)
    df_loaded.columns = df_loaded.columns.str.strip()
    return df_loaded

# Load databases
food_df = load_food_data()
client_df = load_client_data()

# Ensure variables are initialized in session state
if 'added_foods' not in st.session_state:
    st.session_state.added_foods = []
if 'curr_person_id' not in st.session_state:
    st.session_state.curr_person_id = "P0001"
if 'prev_person_id' not in st.session_state:
    st.session_state.prev_person_id = None

# Render banner image
if os.path.exists("banner.png"):
    st.image("banner.png", width="stretch")

# Application Header Card
st.markdown("""
<div class="header-container">
    <h1 class="header-title">🥗 Smart Diet & Client Macro Analyzer</h1>
    <div class="header-subtitle">Analyze daily calorie intakes, target goals, search food macros, and calculate customized nutritional plans.</div>
</div>
""", unsafe_allow_html=True)


# --- SIDEBAR INTERFACE ---
st.sidebar.markdown("### ⚙️ Application Mode")
app_mode = st.sidebar.radio(
    "Select Operating Mode:",
    ["Independent Food Tracker", "Client Diet Analysis"],
    help="Independent: Standard manual tracker. Client Diet Analysis: Load intake profiles and targets from the 6,000-person database."
)

st.sidebar.markdown("---")

# Setup values depending on mode
if app_mode == "Client Diet Analysis":
    st.sidebar.markdown("### 👥 Client Selector")
    
    # Person ID text lookup
    person_id_input = st.sidebar.text_input(
        "Search Person ID (P0001 - P6000)",
        value=st.session_state.curr_person_id,
        help="Type a valid ID to pull up client metrics."
    ).strip().upper()
    
    # Check ID exists
    if not client_df.empty and person_id_input in client_df['Person_ID'].values:
        st.session_state.curr_person_id = person_id_input
    else:
        st.sidebar.warning(f"⚠️ ID '{person_id_input}' not found. Defaulting to P0001.")
        st.session_state.curr_person_id = "P0001"
        
    # Pick random client button
    if st.sidebar.button("🎲 Random Client Profile"):
        random_id = f"P{random.randint(1, 6000):04d}"
        st.session_state.curr_person_id = random_id
        st.rerun()
        
    curr_person_id = st.session_state.curr_person_id
    
    # Reset added foods if client changes
    if st.session_state.prev_person_id != curr_person_id:
        st.session_state.added_foods = []
        st.session_state.prev_person_id = curr_person_id
        
    # Get client data record
    client_data = client_df[client_df['Person_ID'] == curr_person_id].iloc[0]
    
    # Extract client specs
    bmi = round(client_data['BMI'], 1)
    weight = client_data['Weight_kg']
    height = client_data['Height_cm']
    age = client_data['Age']
    gender = client_data['Gender']
    health_status = client_data['Health_Status']
    diet_type = client_data['Diet_Type']
    activity = client_data['Activity_Level']
    
    # Status badges
    badge_color = "#10b981" # Healthy
    if health_status == "Overweight":
        badge_color = "#f59e0b"
    elif health_status == "Obese":
        badge_color = "#ef4444"
    elif health_status == "Underweight":
        badge_color = "#3b82f6"

    # Display Sidebar Profile Card
    st.sidebar.markdown(f"""
    <div style="background: rgba(30, 41, 59, 0.5); padding: 1.2rem; border-radius: 16px; border: 1px solid rgba(255,255,255,0.06); margin-bottom: 1rem;">
        <div style="font-size: 0.8rem; color: #94a3b8; font-weight: 600; text-transform: uppercase; letter-spacing: 0.05em; margin-bottom: 0.5rem;">Client Details</div>
        <div style="font-size: 1.4rem; font-weight: 800; color: #f8fafc; display: flex; justify-content: space-between; align-items: center; margin-bottom: 0.8rem;">
            <span>👤 {curr_person_id}</span>
            <span style="background: {badge_color}; color: #0f172a; font-size: 0.75rem; font-weight: 800; padding: 0.25rem 0.6rem; border-radius: 9999px; text-transform: uppercase;">{health_status}</span>
        </div>
        <div style="display: grid; grid-template-columns: 1fr 1fr; gap: 0.6rem; font-size: 0.85rem; color: #cbd5e1; line-height: 1.4;">
            <div><b>Age:</b> {age} yrs</div>
            <div><b>Gender:</b> {gender}</div>
            <div><b>Weight:</b> {weight} kg</div>
            <div><b>Height:</b> {height} cm</div>
            <div><b>BMI:</b> {bmi}</div>
            <div><b>Diet:</b> {diet_type}</div>
        </div>
        <div style="margin-top: 0.8rem; font-size: 0.85rem; color: #cbd5e1; border-top: 1px solid rgba(255,255,255,0.08); padding-top: 0.6rem;">
            <b>Activity Level:</b><br/>
            <span style="color: #38bdf8; font-weight: 600;">⚡ {activity}</span>
        </div>
    </div>
    """, unsafe_allow_html=True)
    
    # Calculate target ratios based on Diet Type
    # Ratios represent: (Protein%, Carbs%, Fat%) by calories
    diet_ratios = {
        'Keto': (0.15, 0.05, 0.80),
        'Vegan': (0.15, 0.65, 0.20),
        'High Protein': (0.35, 0.40, 0.25),
        'Balanced': (0.25, 0.50, 0.25),
        'Mediterranean': (0.20, 0.45, 0.35),
        'Vegetarian': (0.20, 0.55, 0.25)
    }
    p_pct, c_pct, f_pct = diet_ratios.get(diet_type, (0.20, 0.55, 0.25))
    
    # Client requirements
    client_target_cal = int(client_data['Daily_Calorie_Requirement'])
    client_target_p = round((client_target_cal * p_pct) / 4.0, 1)
    client_target_c = round((client_target_cal * c_pct) / 4.0, 1)
    client_target_f = round((client_target_cal * f_pct) / 9.0, 1)
    client_target_water = round(float(client_data['Water_Intake_Liters']), 1)
    
    # Client baseline actual consumption
    base_cal = int(client_data['Daily_Calorie_Consumed'])
    base_protein = round(float(client_data['Protein_Intake_g']), 1)
    base_carbs = round(float(client_data['Carbohydrate_Intake_g']), 1)
    base_fat = round(float(client_data['Fat_Intake_g']), 1)
    base_water = round(float(client_data['Water_Intake_Liters']), 1)
else:
    # Reset client parameters
    st.session_state.prev_person_id = None
    client_target_cal = 2000
    client_target_p = 130.0
    client_target_c = 220.0
    client_target_f = 65.0
    client_target_water = 3.0
    
    base_cal = 0
    base_protein = 0.0
    base_carbs = 0.0
    base_fat = 0.0
    base_water = 0.0

# Sidebar Food Filters
st.sidebar.markdown("### 🥗 Food Database Filters")
search_query = st.sidebar.text_input(
    "Search Food Item", 
    placeholder="e.g. Chicken, Rice, Egg...",
    help="Type food names to filter the calculator options."
)

categories = st.sidebar.multiselect(
    "Filter by Food Category", 
    options=sorted(food_df['Category'].unique()) if not food_df.empty else [],
    help="Choose categories to filter options."
)

# Apply filters to food dataframe
filtered_food_df = food_df.copy()
if categories:
    filtered_food_df = filtered_food_df[filtered_food_df['Category'].isin(categories)]
if search_query:
    filtered_food_df = filtered_food_df[filtered_food_df['Food Name'].str.contains(search_query, case=False, na=False)]


# --- MAIN PAGE TABS ---
tab_calculator, tab_log, tab_database = st.tabs([
    "🥗 Search & Calculator", 
    "📊 Daily Log & Goals", 
    "📋 Browse Databases"
])


# ==================== TAB 1: SEARCH & CALCULATOR ====================
with tab_calculator:
    if filtered_food_df.empty:
        st.warning("⚠️ No food items match your search filters in the sidebar. Try resetting them.")
    else:
        selected_food_name = st.selectbox(
            "🎯 Select Food Product to Analyze:",
            options=filtered_food_df['Food Name'].tolist(),
            index=0
        )
        
        # Get food metrics
        item = food_df[food_df['Food Name'] == selected_food_name].iloc[0]
        
        col_calc, col_viz = st.columns([1, 1], gap="large")
        
        with col_calc:
            st.markdown('<div class="section-title">Portion Calculator</div>', unsafe_allow_html=True)
            
            # Slider
            base_serving = float(item['Serving Size (g)'])
            serving_size = st.slider(
                "Adjust Portion Size (grams):",
                min_value=10.0,
                max_value=1000.0,
                value=base_serving,
                step=10.0,
                help=f"Base sheet serving size is {base_serving}g"
            )
            
            # Scale macros
            factor = serving_size / base_serving
            cal = round(float(item['Calories']) * factor, 1)
            protein = round(float(item['Protein (g)']) * factor, 1)
            carbs = round(float(item['Carbs (g)']) * factor, 1)
            fat = round(float(item['Fat (g)']) * factor, 1)
            fiber = round(float(item['Fiber (g)']) * factor, 1)
            sugar = round(float(item['Sugar (g)']) * factor, 1)
            sodium = round(float(item['Sodium (mg)']) * factor, 1)
            
            # Display Metric Cards
            st.markdown(f"""
            <div class="metric-grid">
                <div class="metric-card calories">
                    <div class="metric-lbl">Energy</div>
                    <div class="metric-val">{cal} kcal</div>
                </div>
                <div class="metric-card protein">
                    <div class="metric-lbl">Protein</div>
                    <div class="metric-val">{protein}g</div>
                </div>
                <div class="metric-card carbs">
                    <div class="metric-lbl">Carbs</div>
                    <div class="metric-val">{carbs}g</div>
                </div>
                <div class="metric-card fat">
                    <div class="metric-lbl">Fats</div>
                    <div class="metric-val">{fat}g</div>
                </div>
            </div>
            """, unsafe_allow_html=True)
            
            # Sub Stats Grid
            st.markdown(f"""
            <div class="sub-stat-grid">
                <div class="sub-stat-item">
                    <div class="sub-stat-val">{fiber}g</div>
                    <div class="sub-stat-lbl">Fiber</div>
                </div>
                <div class="sub-stat-item">
                    <div class="sub-stat-val">{sugar}g</div>
                    <div class="sub-stat-lbl">Sugar</div>
                </div>
                <div class="sub-stat-item">
                    <div class="sub-stat-val">{sodium}mg</div>
                    <div class="sub-stat-lbl">Sodium</div>
                </div>
            </div>
            <div class="metadata-text">
                💡 <b>Category:</b> {item['Category']} | <b>Reference sheet values:</b> {base_serving}g base serving
            </div>
            """, unsafe_allow_html=True)
            
            st.markdown("<div style='height: 15px;'></div>", unsafe_allow_html=True)
            if st.button("➕ Add to Daily Log", use_container_width=True):
                st.session_state.added_foods.append({
                    "Food Name": selected_food_name,
                    "Category": item['Category'],
                    "Serving Size (g)": serving_size,
                    "Calories": cal,
                    "Protein (g)": protein,
                    "Carbs (g)": carbs,
                    "Fat (g)": fat,
                    "Fiber (g)": fiber,
                    "Sugar (g)": sugar,
                    "Sodium (mg)": sodium
                })
                st.toast(f"✅ Added {serving_size}g of {selected_food_name} to log!", icon="🥗")
                
        with col_viz:
            st.markdown('<div class="section-title">Portion Weight Breakdown</div>', unsafe_allow_html=True)
            
            total_macros = protein + carbs + fat
            if total_macros > 0:
                # Plotly portion chart
                labels = ['Protein', 'Carbohydrates', 'Fats']
                values = [protein, carbs, fat]
                colors = ['#06b6d4', '#10b981', '#ef4444']
                
                fig = go.Figure(data=[go.Pie(
                    labels=labels,
                    values=values,
                    hole=.55,
                    marker=dict(colors=colors, line=dict(color='#0f172a', width=2.5)),
                    hoverinfo='label+value+percent',
                    textinfo='percent',
                    textfont_size=13,
                )])
                fig.update_layout(
                    paper_bgcolor='rgba(0,0,0,0)',
                    plot_bgcolor='rgba(0,0,0,0)',
                    font=dict(color='#94a3b8', family='Outfit'),
                    showlegend=True,
                    legend=dict(orientation="h", yanchor="bottom", y=-0.1, xanchor="center", x=0.5),
                    margin=dict(t=10, b=20, l=10, r=10),
                    height=300
                )
                st.plotly_chart(fig, width="stretch", config={'displayModeBar': False})
            else:
                st.info("ℹ️ Portioned item has 0g of protein, carbs, and fat.")


# ==================== TAB 2: DAILY LOG & GOALS ====================
with tab_log:
    # Check if there's anything logged or client base is present
    has_baseline = (app_mode == "Client Diet Analysis")
    has_added = len(st.session_state.added_foods) > 0
    
    if not has_baseline and not has_added:
        st.info("📋 Your daily log is empty. Search for foods under the 'Search & Calculator' tab and click 'Add to Daily Log' to track your day.")
    else:
        # Sum totals
        total_cal = base_cal
        total_protein = base_protein
        total_carbs = base_carbs
        total_fat = base_fat
        total_water = base_water
        
        total_fiber = 0.0
        total_sugar = 0.0
        total_sodium = 0.0
        
        # Add food totals
        for f in st.session_state.added_foods:
            total_cal += f['Calories']
            total_protein += f['Protein (g)']
            total_carbs += f['Carbs (g)']
            total_fat += f['Fat (g)']
            total_fiber += f['Fiber (g)']
            total_sugar += f['Sugar (g)']
            total_sodium += f['Sodium (mg)']
            
        total_cal = round(total_cal, 1)
        total_protein = round(total_protein, 1)
        total_carbs = round(total_carbs, 1)
        total_fat = round(total_fat, 1)
        total_water = round(total_water, 1)
        total_fiber = round(total_fiber, 1)
        total_sugar = round(total_sugar, 1)
        total_sodium = round(total_sodium, 1)

        # 2 Column layout: Left = Entries, Right = Visualizations/Progress
        col_list, col_goals = st.columns([1.2, 0.8], gap="large")
        
        with col_list:
            st.markdown('<div class="section-title">Daily Meal Log Entries</div>', unsafe_allow_html=True)
            
            # 1. Display Client Baseline (if active)
            if has_baseline:
                st.markdown(f"""
                <div style="background: rgba(6, 182, 212, 0.1); padding: 0.9rem 1.2rem; border-radius: 12px; border: 1px dashed rgba(6, 182, 212, 0.3); margin-bottom: 0.8rem; display: flex; justify-content: space-between; align-items: center;">
                    <div>
                        <span style="font-weight: 700; color: #38bdf8; font-size: 1rem;">👥 Client {curr_person_id} Baseline Intake</span> 
                        <span style="color: #64748b; font-size: 0.85rem; margin-left: 4px;">(Recorded in Profile)</span>
                    </div>
                    <div style="font-size: 0.88rem; font-family: 'Outfit';">
                        <span style="color: #f59e0b; font-weight: 700; margin-right: 12px;">🔥 {base_cal} kcal</span>
                        <span style="color: #06b6d4; font-weight: 600; margin-right: 8px;">P: {base_protein}g</span>
                        <span style="color: #10b981; font-weight: 600; margin-right: 8px;">C: {base_carbs}g</span>
                        <span style="color: #ef4444; font-weight: 600;">F: {base_fat}g</span>
                    </div>
                </div>
                """, unsafe_allow_html=True)
            
            # 2. Display added foods
            if has_added:
                for idx, entry in enumerate(st.session_state.added_foods):
                    card_col, del_col = st.columns([8, 1], gap="small")
                    with card_col:
                        st.markdown(f"""
                        <div style="background: rgba(30,41,59,0.3); padding: 0.9rem 1.2rem; border-radius: 12px; border: 1px solid rgba(255,255,255,0.04); margin-bottom: 0.5rem; display: flex; justify-content: space-between; align-items: center;">
                            <div>
                                <span style="font-weight: 700; color: #f8fafc; font-size: 1rem;">{entry['Food Name']}</span> 
                                <span style="color: #64748b; font-size: 0.85rem; margin-left: 4px;">({entry['Serving Size (g)']}g)</span>
                            </div>
                            <div style="font-size: 0.88rem; font-family: 'Outfit';">
                                <span style="color: #f59e0b; font-weight: 700; margin-right: 12px;">🔥 {entry['Calories']} kcal</span>
                                <span style="color: #06b6d4; font-weight: 600; margin-right: 8px;">P: {entry['Protein (g)']}g</span>
                                <span style="color: #10b981; font-weight: 600; margin-right: 8px;">C: {entry['Carbs (g)']}g</span>
                                <span style="color: #ef4444; font-weight: 600;">F: {entry['Fat (g)']}g</span>
                            </div>
                        </div>
                        """, unsafe_allow_html=True)
                    with del_col:
                        if st.button("🗑️", key=f"del_{idx}", help=f"Remove {entry['Food Name']}"):
                            st.session_state.added_foods.pop(idx)
                            st.rerun()
                            
            # Clear button row
            st.write("")
            if st.button("🗑️ Clear Log Additions", key="clear_log_btn", help="Clear only custom additions"):
                st.session_state.added_foods = []
                st.rerun()

        with col_goals:
            st.markdown('<div class="section-title">Daily Summary & Targets</div>', unsafe_allow_html=True)
            
            # Budget overrides or inputs
            st.markdown("##### 🎯 Daily Goals & Budgets:")
            budget_cal = st.number_input("Calories Budget (kcal)", min_value=1, value=int(client_target_cal), step=100)
            
            b_col1, b_col2, b_col3 = st.columns(3)
            with b_col1:
                budget_p = st.number_input("Protein (g)", min_value=1.0, value=float(client_target_p), step=5.0)
            with b_col2:
                budget_c = st.number_input("Carbs (g)", min_value=1.0, value=float(client_target_c), step=5.0)
            with b_col3:
                budget_f = st.number_input("Fat (g)", min_value=1.0, value=float(client_target_f), step=5.0)
                
            st.markdown("---")
            
            # 1. Calories Gauge Chart
            fig_cal = go.Figure(go.Indicator(
                mode="gauge+number+delta",
                value=total_cal,
                domain={'x': [0, 1], 'y': [0, 1]},
                title={'text': "Total Calories Consumed", 'font': {'size': 16, 'color': '#f8fafc', 'family': 'Outfit'}},
                delta={'reference': budget_cal, 'increasing': {'color': "#ef4444"}, 'decreasing': {'color': "#10b981"}},
                gauge={
                    'axis': {'range': [None, max(budget_cal * 1.5, total_cal * 1.2)], 'tickwidth': 1, 'tickcolor': "#94a3b8"},
                    'bar': {'color': "#f59e0b"},
                    'bgcolor': "rgba(30, 41, 59, 0.3)",
                    'borderwidth': 2,
                    'bordercolor': "rgba(255,255,255,0.1)",
                    'steps': [
                        {'range': [0, budget_cal], 'color': 'rgba(16, 185, 129, 0.08)'},
                        {'range': [budget_cal, budget_cal * 1.2], 'color': 'rgba(245, 158, 11, 0.12)'},
                        {'range': [budget_cal * 1.2, max(budget_cal * 1.5, total_cal * 1.2)], 'color': 'rgba(239, 68, 68, 0.12)'}
                    ],
                    'threshold': {
                        'line': {'color': "#ef4444", 'width': 4},
                        'thickness': 0.75,
                        'value': budget_cal
                    }
                }
            ))
            fig_cal.update_layout(
                paper_bgcolor='rgba(0,0,0,0)',
                font=dict(color='#94a3b8', family='Outfit'),
                margin=dict(t=30, b=10, l=30, r=30),
                height=220
            )
            st.plotly_chart(fig_cal, width="stretch", config={'displayModeBar': False})
            
            # 2. Macros Comparison Grouped Bar Chart
            fig_macros = go.Figure()
            fig_macros.add_trace(go.Bar(
                x=['Protein', 'Carbohydrates', 'Fats'],
                y=[budget_p, budget_c, budget_f],
                name='Target Budget',
                marker=dict(
                    color='rgba(255, 255, 255, 0.12)',
                    line=dict(
                        color='rgba(255, 255, 255, 0.25)',
                        width=1.5
                    )
                )
            ))
            fig_macros.add_trace(go.Bar(
                x=['Protein', 'Carbohydrates', 'Fats'],
                y=[total_protein, total_carbs, total_fat],
                name='Current Intake',
                marker=dict(
                    color=['#06b6d4', '#10b981', '#ef4444']
                )
            ))
            fig_macros.update_layout(
                barmode='group',
                paper_bgcolor='rgba(0,0,0,0)',
                plot_bgcolor='rgba(0,0,0,0)',
                font=dict(color='#94a3b8', family='Outfit'),
                legend=dict(orientation="h", yanchor="bottom", y=-0.3, xanchor="center", x=0.5),
                margin=dict(t=10, b=10, l=10, r=10),
                height=220,
                xaxis=dict(showgrid=False),
                yaxis=dict(gridcolor='rgba(255, 255, 255, 0.05)', title='Grams (g)')
            )
            st.plotly_chart(fig_macros, width="stretch", config={'displayModeBar': False})
            
            # 3. Water and other sub-elements
            water_pct = min(100.0, (total_water / client_target_water) * 100.0) if client_target_water > 0 else 0
            st.markdown(f"""
            <div style="background: rgba(30, 41, 59, 0.2); padding: 1.1rem; border-radius: 12px; margin-top: 1rem; border: 1px solid rgba(255, 255, 255, 0.03);">
                <div style="font-size: 0.8rem; color: #94a3b8; font-weight: bold; margin-bottom: 0.6rem; text-transform: uppercase; letter-spacing: 0.05em;">💧 Water Intake Goal:</div>
                <div style="display: flex; justify-content: space-between; font-size: 0.9rem; color: #f1f5f9; margin-bottom: 0.4rem;">
                    <span>Current: <b>{total_water} L</b></span>
                    <span>Target: <b>{client_target_water} L</b></span>
                </div>
                <div class="goal-bar-bg" style="height: 10px; background: rgba(59, 130, 246, 0.08);">
                    <div class="goal-bar-fill" style="width: {water_pct}%; background-color: #3b82f6;"></div>
                </div>
                
                <div style="font-size: 0.8rem; color: #94a3b8; font-weight: bold; margin-top: 1rem; margin-bottom: 0.5rem; text-transform: uppercase; letter-spacing: 0.05em; border-top: 1px solid rgba(255,255,255,0.05); padding-top: 0.6rem;">Other Nutrients Logged (Additions):</div>
                <div style="display: flex; justify-content: space-between; font-size: 0.9rem; color: #f1f5f9;">
                    <span>🌾 Fiber: <strong>{total_fiber}g</strong></span>
                    <span>🍬 Sugar: <strong>{total_sugar}g</strong></span>
                    <span>🧂 Sodium: <strong>{total_sodium}mg</strong></span>
                </div>
            </div>
            """, unsafe_allow_html=True)


# ==================== TAB 3: BROWSE DATABASES ====================
with tab_database:
    sub_tab_foods, sub_tab_clients = st.tabs(["🥗 Food Reference Database", "👥 Client Profiles Directory"])
    
    with sub_tab_foods:
        st.markdown('<div class="section-title">Food Macro Reference Database</div>', unsafe_allow_html=True)
        st.markdown("Browse all products, categories, and nutrient listings. Sort by any column to search or rank foods by protein, lower carbs, calories, etc.")
        
        # Styled interactive table with configurations
        st.dataframe(
            food_df,
            width="stretch",
            column_config={
                "Food ID": st.column_config.TextColumn("ID", disabled=True),
                "Food Name": st.column_config.TextColumn("Product Name", disabled=True),
                "Category": st.column_config.TextColumn("Category", disabled=True),
                "Serving Size (g)": st.column_config.NumberColumn("Serving Size", format="%d g"),
                "Calories": st.column_config.ProgressColumn(
                    "Energy (kcal)",
                    min_value=0,
                    max_value=700,
                    format="%d kcal"
                ),
                "Protein (g)": st.column_config.NumberColumn("Protein", format="%.1f g"),
                "Carbs (g)": st.column_config.NumberColumn("Carbs", format="%.1f g"),
                "Fat (g)": st.column_config.NumberColumn("Fat", format="%.1f g"),
                "Fiber (g)": st.column_config.NumberColumn("Fiber", format="%.1f g"),
                "Sugar (g)": st.column_config.NumberColumn("Sugar", format="%.1f g"),
                "Sodium (mg)": st.column_config.NumberColumn("Sodium", format="%d mg")
            },
            hide_index=True
        )

    with sub_tab_clients:
        st.markdown('<div class="section-title">Client Profiles Directory</div>', unsafe_allow_html=True)
        st.markdown("Browse the directory of the 6,000 recorded client profiles. Analyze heights, weights, BMIs, activity levels, diet types, and health outcomes.")
        
        # Styled client table
        st.dataframe(
            client_df,
            width="stretch",
            column_config={
                "Person_ID": st.column_config.TextColumn("Person ID", disabled=True),
                "Age": st.column_config.NumberColumn("Age", format="%d yrs"),
                "Gender": st.column_config.TextColumn("Gender"),
                "Height_cm": st.column_config.NumberColumn("Height (cm)", format="%.1f cm"),
                "Weight_kg": st.column_config.NumberColumn("Weight (kg)", format="%.1f kg"),
                "BMI": st.column_config.ProgressColumn(
                    "Body Mass Index (BMI)",
                    min_value=10,
                    max_value=45,
                    format="%.1f"
                ),
                "Activity_Level": st.column_config.TextColumn("Activity"),
                "Daily_Calorie_Requirement": st.column_config.NumberColumn("Req. Calories", format="%d kcal"),
                "Daily_Calorie_Consumed": st.column_config.NumberColumn("Consumed", format="%d kcal"),
                "Protein_Intake_g": st.column_config.NumberColumn("Protein (g)", format="%.1f g"),
                "Carbohydrate_Intake_g": st.column_config.NumberColumn("Carbs (g)", format="%.1f g"),
                "Fat_Intake_g": st.column_config.NumberColumn("Fat (g)", format="%.1f g"),
                "Water_Intake_Liters": st.column_config.NumberColumn("Water (L)", format="%.1f L"),
                "Diet_Type": st.column_config.TextColumn("Diet"),
                "Health_Status": st.column_config.TextColumn("Status")
            },
            hide_index=True
        )
