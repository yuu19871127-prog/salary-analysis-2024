import streamlit as st
import pandas as pd
import altair as alt

# --- 行数制限解除 ---
alt.data_transformers.disable_max_rows()

# --- ページ設定 ---
st.set_page_config(
    page_title="賃金構造基本統計調査（2024年）",
    page_icon="💰",
    layout="wide"
)

st.title('📊 賃金構造基本統計調査（2024年）')

# --- データの読み込み ---
@st.cache_data
def load_data():
    file_name = '2024年_賃金構造基本統計調査v3.xlsx'
    sheet_name = 'データベース'
    
    try:
        # Excel読み込み
        df = pd.read_excel(file_name, sheet_name=sheet_name, engine='openpyxl')
        
        # ---------------------------------------------------------
        # ★クリーニング処理
        # ---------------------------------------------------------
        
        # 1. 文字列化と空白除去
        for col in df.columns:
            if df[col].dtype == object:
                df[col] = df[col].astype(str).str.strip()
        df.columns = df.columns.astype(str).str.strip()

        # 2. 品目の誤字修正（まずは標準的な名前に統一）
        if '品目' in df.columns:
            replacements = [
                (r'.*指定.*社内.*', '所定内実労働時間数'),
                (r'.*社内.*実労働.*', '所定内実労働時間数'),
                (r'.*申請内.*', '所定内給与額'),
                (r'.*今.*支給.*', 'きまって支給する現金給与額'),
                (r'.*現金給与額.*', 'きまって支給する現金給与額'),
                (r'.*年間賞与.*特別.*', '年間賞与その他特別給与額'),
            ]
            
            for pattern, correct_val in replacements:
                df['品目'] = df['品目'].replace(pattern, correct_val, regex=True)

            # ★修正ポイント1：単位付きの名称に変換
            unit_mapping = {
                '勤続年数': '勤続年数（年）',
                '所定内給与額': '所定内給与額（千円）',
                'きまって支給する現金給与額': 'きまって支給する現金給与額（千円）',
                '年間賞与その他特別給与額': '年間賞与その他特別給与額（千円）',
                '労働者数': '労働者数（十人）'
                # '所定内実労働時間数' と '超過実労働時間数' はそのまま
            }
            df['品目'] = df['品目'].replace(unit_mapping)

            # 3. ゴミデータの削除
            df = df[~df['品目'].str.lower().isin(['nan', 'none', ''])]
            df = df.dropna(subset=['品目'])

        # 4. 数値列の変換
        if '値' in df.columns:
            df['値'] = pd.to_numeric(df['値'], errors='coerce')
        
        # 5. 並び順の強制固定（カテゴリ型変換）
        rank_order = ['部長級', '課長級', '係長級', '職長級', '非役職', '役職計']
        
        available_ranks = [r for r in rank_order if r in df['階層'].unique()]
        other_ranks = [r for r in df['階層'].unique() if r not in rank_order]
        final_rank_order = available_ranks + other_ranks
        
        df['階層'] = pd.Categorical(df['階層'], categories=final_rank_order, ordered=True)

        return df, None

    except Exception as e:
        return None, str(e)

df, error_msg = load_data()

# --- エラーチェック ---
if error_msg:
    st.error(f"データの読み込みエラー: {error_msg}")
    st.stop()
if df is None or df.empty:
    st.error("データが空です。")
    st.stop()

# --- サイドバー設定 ---
st.sidebar.header('🔍 表示設定')

industry_list = df['業種'].unique()
selected_industry = st.sidebar.selectbox('業種を選択', industry_list)

if '性別' in df.columns:
    gender_list = df['性別'].unique()
    selected_gender = st.sidebar.selectbox('性別を選択', gender_list)
else:
    selected_gender = None

if '企業規模' in df.columns:
    size_list = df['企業規模'].unique()
    selected_size = st.sidebar.selectbox('企業規模を選択', size_list)
else:
    selected_size = None

# ★修正ポイント2：品目の並び順を指定
if '品目' in df.columns:
    # 指定の並び順
    desired_order = [
        '勤続年数（年）',
        '所定内実労働時間数',
        '超過実労働時間数',
        '所定内給与額（千円）',
        'きまって支給する現金給与額（千円）',
        '年間賞与その他特別給与額（千円）',
        '労働者数（十人）'
    ]
    
    # データに存在する項目を取得
    existing_items = df['品目'].unique().tolist()
    
    # 指定順にあるものはその順序で、それ以外（もしあれば）は後ろに追加
    item_list = [item for item in desired_order if item in existing_items]
    others = [item for item in existing_items if item not in desired_order]
    item_list.extend(sorted(others))
    
    # デフォルト選択（名前が変わったので修正）
    target_item = '所定内給与額（千円）'
    if target_item in item_list:
        default_idx = item_list.index(target_item)
    else:
        default_idx = 0
        
    selected_item = st.sidebar.radio('表示する項目（Y軸）', item_list, index=default_idx)
else:
    selected_item = None


# --- データの抽出 ---
condition = (df['業種'] == selected_industry)
if selected_gender:
    condition &= (df['性別'] == selected_gender)
if selected_size:
    condition &= (df['企業規模'] == selected_size)
if selected_item:
    condition &= (df['品目'] == selected_item)

filtered_df = df[condition].copy()


# --- メインコンテンツ ---
st.markdown(f"**{selected_industry}** / **{selected_gender}** におけるデータの推移")

if filtered_df.empty:
    st.warning("⚠️ 選択された条件に該当するデータがありません。")
else:
    if '年代' in filtered_df.columns:
        chart_df = filtered_df[filtered_df['年代'].astype(str) != '全年齢'].copy()
    else:
        chart_df = filtered_df.copy()

    chart_df = chart_df.dropna(subset=['値'])

    age_order = [
        '～１９歳', '２０～２４歳', '２５～２９歳', '３０～３４歳', 
        '３５～３９歳', '４０～４４歳', '４５～４９歳', '５０～５４歳', 
        '５５～５９歳', '６０～６４歳', '６５～６９歳', '７０歳～'
    ]
    
    # 色の定義（視認性重視）
    rank_order = ['部長級', '課長級', '係長級', '職長級', '非役職', '役職計']
    rank_colors = [
        '#FF0000', # 部長級：赤
        '#FF8C00', # 課長級：オレンジ
        '#32CD32', # 係長級：緑
        '#1E90FF', # 職長級：青
        '#808080', # 非役職：グレー
        '#000000'  # 役職計：黒
    ]

    if chart_df.empty:
        st.warning("グラフ用データがありません。")
    else:
        try:
            base = alt.Chart(chart_df).encode(
                x=alt.X('年代', sort=age_order, title='年齢階級'),
                
                # Y軸（オートスケール）
                y=alt.Y('値', 
                        title=selected_item, 
                        scale=alt.Scale(zero=False)
                ),
                
                # 色分けの設定
                color=alt.Color('階層', 
                    title='役職・階層', 
                    sort=rank_order,
                    scale=alt.Scale(domain=rank_order, range=rank_colors)
                ),
                tooltip=['業種', '階層', '年代', '値']
            )

            line = base.mark_line(point=True)
            text = base.mark_text(dy=-15, fontSize=11, fontWeight='bold').encode(
                text=alt.Text('値', format=',.0f')
            )

            st.altair_chart((line + text).properties(height=500), use_container_width=True)

        except Exception as e:
            st.error(f"グラフ描画エラー: {e}")

    with st.expander("詳細データを見る"):
        if not filtered_df.empty:
            try:
                pivot_df = filtered_df.pivot_table(index='年代', columns='階層', values='値', aggfunc='sum')
                
                valid_ages = [a for a in age_order if a in pivot_df.index]
                if '全年齢' in pivot_df.index: valid_ages.append('全年齢')
                pivot_df = pivot_df.reindex(index=valid_ages)
                
                # 階層ソート
                sorted_cols = sorted(pivot_df.columns, key=lambda x: df['階層'].cat.categories.get_loc(x) if x in df['階層'].cat.categories else 999)
                pivot_df = pivot_df.reindex(columns=sorted_cols)
                
                st.dataframe(pivot_df)
            except:
                st.dataframe(filtered_df)