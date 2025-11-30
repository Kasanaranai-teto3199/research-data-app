import streamlit as st
import pandas as pd
import scipy.stats as stats
import matplotlib.pyplot as plt
import seaborn as sns
from pptx import Presentation
from pptx.util import Inches
from io import BytesIO
import datetime

# ==========================================
# 🛠️ 部品エリア（ここはいじらなくてOK！）
# ==========================================

def perform_stats(df, group_col, value_col):
    """
    統計解析を行う関数
    （データを渡すと、検定結果の文章を返してくれます）
    """
    # 2つのグループに分ける
    groups = df[group_col].unique()
    group1 = df[df[group_col] == groups[0]][value_col]
    group2 = df[df[group_col] == groups[1]][value_col]

    # 1. 正規性のチェック（データが釣り鐘型になっているか？）
    # p > 0.05 なら「正規分布」とみなす
    is_normal = (stats.shapiro(group1)[1] > 0.05) and (stats.shapiro(group2)[1] > 0.05)

    # 2. 等分散性のチェック（バラつき具合が同じか？）
    is_equal_var = True
    if is_normal:
        is_equal_var = stats.bartlett(group1, group2)[1] > 0.05

    # 3. 自動で検定を選ぶ
    if is_normal and is_equal_var:
        # 両方OKなら「Studentのt検定」
        p_val = stats.ttest_ind(group1, group2, equal_var=True)[1]
        method_name = "Student's t-test (正規・等分散)"
    elif is_normal:
        # バラつきが違うなら「Welchのt検定」
        p_val = stats.ttest_ind(group1, group2, equal_var=False)[1]
        method_name = "Welch's t-test (正規・不等分散)"
    else:
        # 正規分布じゃないなら「U検定」
        p_val = stats.mannwhitneyu(group1, group2)[1]
        method_name = "Mann-Whitney U test (非正規)"

    # 4. 星をつける (* p<0.05)
    significance = "有意差なし (n.s.)"
    if p_val < 0.01: significance = "** (p < 0.01)"
    elif p_val < 0.05: significance = "* (p < 0.05)"

    # 結果の文章をまとめて返す
    result_text = f"検定手法: {method_name}\nP値: {p_val:.5f}\n判定: {significance}"
    return result_text, groups


def create_pptx(exp_title, researcher, memo, result_text, graph_image):
    """
    パワーポイントを作る関数
    （文字や画像を渡すと、pptxファイルを返してくれます）
    """
    prs = Presentation()

    # --- 1枚目：表紙 ---
    slide = prs.slides.add_slide(prs.slide_layouts[0]) # タイトルスライド
    slide.shapes.title.text = exp_title
    slide.placeholders[1].text = f"実施者: {researcher}\n作成日: {datetime.date.today()}"

    # --- 2枚目：サマリー ---
    slide = prs.slides.add_slide(prs.slide_layouts[1]) # コンテンツスライド
    slide.shapes.title.text = "解析結果サマリー"
    tf = slide.shapes.placeholders[1].text_frame
    tf.text = "■ 統計解析結果"
    
    p = tf.add_paragraph()
    p.text = result_text # さっきの結果文章を入れる
    p.font.bold = True
    
    p = tf.add_paragraph()
    p.text = f"\n■ 考察メモ:\n{memo}"

    # --- 3枚目：グラフ ---
    slide = prs.slides.add_slide(prs.slide_layouts[5]) # 空白スライド
    slide.shapes.title.text = "結果グラフ"
    # 画像を貼り付ける（左から1インチ、上から2インチの位置）
    slide.shapes.add_picture(graph_image, Inches(1), Inches(2), width=Inches(8))

    # できたファイルを保存用に変換して返す
    ppt_stream = BytesIO()
    prs.save(ppt_stream)
    ppt_stream.seek(0)
    return ppt_stream


# ==========================================
# 📱 メイン画面エリア（ここが実行されます）
# ==========================================

def main():
    # ページ設定
    st.set_page_config(page_title="実験解析アプリ", layout="wide")
    st.title('🧬 実験データ自動解析 ➡ PPT生成アプリ')

    # --- サイドバー（入力欄） ---
    st.sidebar.header("📝 実験情報の入力")
    title_input = st.sidebar.text_input("実験タイトル", "イネ生育試験")
    name_input = st.sidebar.text_input("実施者", "Bot開発者")
    memo_input = st.sidebar.text_area("考察メモ", "処理区で有意な差が見られた。")

    # --- ファイルアップロード ---
    uploaded_file = st.file_uploader("エクセルファイルをアップロード", type=['xlsx'])

    if uploaded_file is not None:
        # 1. データを読み込む
        df = pd.read_excel(uploaded_file)
        
        # 2. 列を選ばせる
        cols = df.columns.tolist()
        c1, c2 = st.columns(2)
        group_col = c1.selectbox("グループ列", cols, index=0)
        value_col = c2.selectbox("数値列", cols, index=1)

        # 3. 解析を実行（部品を呼び出す！）
        st.subheader("📊 解析結果")
        try:
            # さっき作った perform_stats 関数にお任せする
            result_text, groups = perform_stats(df, group_col, value_col)
            st.success(result_text)

            # 4. グラフを描く
            fig, ax = plt.subplots(figsize=(6, 4))
            sns.boxplot(x=group_col, y=value_col, data=df, ax=ax, palette="Set2")
            sns.stripplot(x=group_col, y=value_col, data=df, color='black', alpha=0.5, ax=ax)
            st.pyplot(fig)

            # 5. パワポ作成
            st.divider()
            
            # まずグラフを画像データに変換する
            img_stream = BytesIO()
            fig.savefig(img_stream, format="png", dpi=150)
            img_stream.seek(0)

            # create_pptx 関数にお任せする
            ppt_data = create_pptx(title_input, name_input, memo_input, result_text, img_stream)

            # ダウンロードボタンを表示
            st.download_button(
                label="📥 PowerPointをダウンロード",
                data=ppt_data,
                file_name="report.pptx"
            )

        except Exception as e:
            st.error("エラー！データが「2群比較（Control vs Treated）」になっているか確認してね。")
            st.write(e)

# メイン関数を実行！
if __name__ == "__main__":
    main()