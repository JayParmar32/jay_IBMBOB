import streamlit as st
import pandas as pd
from sklearn.feature_extraction.text import TfidfVectorizer
from sklearn.metrics.pairwise import cosine_similarity

# ── Page config ──────────────────────────────────────────────────────────────
st.set_page_config(
    page_title="🎬 Movie Recommender",
    page_icon="🎬",
    layout="wide",
)

# ── Load & cache data ─────────────────────────────────────────────────────────
@st.cache_data
def load_data():
    df = pd.read_csv("movies.csv")
    # Combine genres + overview into a single feature string for TF-IDF
    df["features"] = df["genres"].fillna("") + " " + df["overview"].fillna("")
    return df


@st.cache_data
def build_similarity(df):
    tfidf = TfidfVectorizer(stop_words="english")
    tfidf_matrix = tfidf.fit_transform(df["features"])
    sim_matrix = cosine_similarity(tfidf_matrix, tfidf_matrix)
    return sim_matrix


def get_recommendations(title, df, sim_matrix, top_n=5):
    idx = df.index[df["title"] == title].tolist()
    if not idx:
        return pd.DataFrame()
    idx = idx[0]
    scores = list(enumerate(sim_matrix[idx]))
    scores = sorted(scores, key=lambda x: x[1], reverse=True)
    # Exclude the selected movie itself
    scores = [s for s in scores if s[0] != idx][:top_n]
    rec_indices = [s[0] for s in scores]
    result = df.iloc[rec_indices][["title", "genres", "overview"]].copy()
    result["similarity"] = [round(scores[i][1] * 100, 1) for i in range(len(scores))]
    result = result.reset_index(drop=True)
    result.index += 1
    return result


# ── Load ──────────────────────────────────────────────────────────────────────
df = load_data()
sim_matrix = build_similarity(df)

# ── UI ────────────────────────────────────────────────────────────────────────
st.title("🎬 Movie Recommendation System")
st.markdown(
    "Select a movie below and get the **top 5 most similar movies** "
    "powered by **TF-IDF + Cosine Similarity**."
)

st.divider()

col_left, col_right = st.columns([1, 2])

with col_left:
    selected_movie = st.selectbox(
        "🎥 Choose a movie",
        options=df["title"].tolist(),
        index=0,
    )

    # Show selected movie details
    sel = df[df["title"] == selected_movie].iloc[0]
    st.markdown("#### Selected Movie")
    st.markdown(f"**Title:** {sel['title']}")
    st.markdown(f"**Genres:** `{sel['genres']}`")
    st.markdown(f"**Overview:**  \n{sel['overview']}")

with col_right:
    st.markdown("#### Top 5 Recommendations")
    recs = get_recommendations(selected_movie, df, sim_matrix)

    if recs.empty:
        st.warning("No recommendations found.")
    else:
        for rank, row in recs.iterrows():
            with st.container(border=True):
                c1, c2 = st.columns([3, 1])
                with c1:
                    st.markdown(f"**{rank}. {row['title']}**")
                    st.markdown(f"🎭 `{row['genres']}`")
                    st.caption(row["overview"])
                with c2:
                    st.metric("Similarity", f"{row['similarity']}%")

st.divider()
st.caption("Built with Streamlit · TF-IDF Vectorizer · Cosine Similarity")
