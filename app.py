from flask import Flask, request, jsonify
from flask_cors import CORS
import psycopg2
import hashlib
import pandas as pd 
import os
from functools import lru_cache

app = Flask(__name__)
CORS(app)


# --------------------------------------
# FILE PATH (ONLY ONE)
# --------------------------------------
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
MLA_FILE = os.path.join(BASE_DIR, "data", "MLA_Result_List.xlsx")

# --------------------------------------
# MLA DISTRICTS
# --------------------------------------
@app.route("/mla/districts/<year>")
def mla_districts(year):

    df = pd.read_excel(MLA_FILE)

    df.columns = df.columns.str.strip().str.replace(" ", "_").str.upper()

    df["DISTRICT"] = df["DISTRICT"].astype(str).str.strip().str.upper()

    year_col = [col for col in df.columns if "YEAR" in col][0]

    df[year_col] = df[year_col].astype(str).str.replace(".0", "", regex=False).str.strip()

    df_year = df[df[year_col] == str(year)]

    districts = sorted(df_year["DISTRICT"].unique().tolist())

    return jsonify(districts)





# --------------------------------------
# MLA CONSTITUENCIES
# --------------------------------------
@app.route("/mla/constituencies/<year>/<district>")
def mla_constituencies(year, district):

    df = pd.read_excel(MLA_FILE)

    df.columns = df.columns.str.strip().str.replace(" ", "_").str.upper()

    df["DISTRICT"] = df["DISTRICT"].astype(str).str.strip().str.upper()
    df["CONSTITUENCY"] = df["CONSTITUENCY"].astype(str).str.strip()

    # 🔥 SAFE YEAR FIX
    df["YEAR"] = df["YEAR"].astype(str).str.replace(".0", "", regex=False).str.strip()

    district = district.strip().upper()

    df_year = df[
        (df["YEAR"] == str(year)) &
        (df["DISTRICT"] == district)
    ]

    cons = sorted(df_year["CONSTITUENCY"].unique().tolist())

    return jsonify(cons)



# --------------------------------------
# MLA RESULT
# --------------------------------------
# -----------------------------
# GET MLA RESULT
# -----------------------------
@app.route("/mla/result")
def mla_result():

    district = request.args.get("district")
    constituency = request.args.get("constituency")
    year = request.args.get("year")

    if not district or not constituency or not year:
        return jsonify({"success": False, "message": "Missing parameters"})

    df = pd.read_excel(MLA_FILE)

    # CLEAN COLUMN NAMES
    df.columns = df.columns.str.strip().str.replace(" ", "_").str.upper()

    # CLEAN VALUES
    df["DISTRICT"] = df["DISTRICT"].astype(str).str.strip().str.upper()
    df["CONSTITUENCY"] = df["CONSTITUENCY"].astype(str).str.strip()
    df["YEAR"] = df["YEAR"].astype(str).str.replace(".0","", regex=False).str.strip()

    district = district.strip().upper()
    constituency = constituency.strip()

    row = df[
        (df["DISTRICT"] == district) &
        (df["CONSTITUENCY"] == constituency) &
        (df["YEAR"] == str(year))
    ]

    if row.empty:
        return jsonify({"success": False, "message": "Result not found"})

    r = row.iloc[0]

    return jsonify({
        "success": True,
        "year": r["YEAR"],
        "district": r["DISTRICT"],
        "constituency": r["CONSTITUENCY"],
        "winner": r["MLA_NAME"],
        "winner_votes": int(r["WINNER_VOTES"]),
        "party": r["PARTY"],
        "majority": int(r["MAJORITY"]),
        "runner": r["RUNNER_UP_NAME"],
        "runner_votes": int(r["RUNNER_VOTES"]),
        "runner_party": r["RUNNER_PARTY"],
        "total_votes": int(r["TOTAL_VOTES"])
    })
@app.route("/mla/summary/<year>")
def mla_summary(year):

    df = pd.read_excel(MLA_FILE)

    df.columns = df.columns.str.strip().str.replace(" ", "_").str.upper()
    df["YEAR"] = df["YEAR"].astype(str).str.replace(".0","",regex=False).str.strip()
    df["PARTY"] = df["PARTY"].astype(str).str.strip().str.upper()

    df_year = df[df["YEAR"] == str(year)]

    if df_year.empty:
        return jsonify({"success": False})

    party_counts = df_year["PARTY"].value_counts().to_dict()
    ruling_party = max(party_counts, key=party_counts.get)

    return jsonify({
        "success": True,
        "seats": party_counts,
        "ruling_party": ruling_party
    })
#=====================================================================
                  #municipal results
#=====================================================================
# ==========================================================
# MUNICIPALITY RESULTS (FINAL INDUSTRY VERSION)
# ==========================================================

MUNI_FILE = os.path.join(BASE_DIR, "data", "final_Municipality.xlsx")


def generate_ai_insight(seats, top_parties, municipality):

    total_seats = sum(seats.values())
    max_seats = max(seats.values())

    dominance = round((max_seats / total_seats) * 100, 2)

    if len(top_parties) == 1:

        party = top_parties[0]

        if dominance >= 70:
            return f"{party} completely dominates {municipality} Municipality securing {dominance}% of total seats showing overwhelming urban support."

        elif dominance >= 55:
            return f"{party} holds strong control in {municipality} Municipality with {dominance}% seat share indicating stable voter preference."

        elif dominance >= 40:
            return f"{party} emerges as leading party in {municipality} Municipality but faces competitive opposition."

        else:
            return f"{municipality} Municipality shows fragmented political voting patterns."

    else:
        parties = " and ".join(top_parties)
        return f"{municipality} Municipality shows balanced political competition with {parties} sharing equal dominance."

# ==========================================================
# SAFE MUNICIPALITY LOADER (FIXES YEAR ERROR)
# ==========================================================
def load_municipality_file():

    file_path = "data/final_Municipality.xlsx"

    # try different header rows automatically
    for header_row in range(5):

        df = pd.read_excel(file_path, header=header_row)

        cols = [str(c).upper() for c in df.columns]

        # detect real header row
        if any("DISTRICT" in c for c in cols) and \
           any("MUNICIPAL" in c for c in cols):

            df.columns = (
                df.columns.astype(str)
                .str.strip()
                .str.replace("\n"," ")
                .str.upper()
            )

            print("✅ Correct header detected at row:", header_row)
            print("✅ Columns:", df.columns.tolist())

            return df

    raise Exception("❌ Could not detect correct header row in Excel")
def load_municipality():

    # read correct header row
    df = pd.read_excel(MUNI_FILE, header=1)

    # -----------------------------
    # STRONG COLUMN CLEANING
    # -----------------------------
    df.columns = (
        df.columns.astype(str)
        .str.replace("\n", " ", regex=False)
        .str.replace(".", "", regex=False)
        .str.replace("_", " ", regex=False)
        .str.replace(r"\s+", " ", regex=True)
        .str.strip()
        .str.upper()
    )

    print("✅ Detected Columns:", df.columns.tolist())

    # -----------------------------
    # AUTO COLUMN FINDER
    # -----------------------------
    def find_col(keyword):
        for c in df.columns:
            if keyword in c:
                return c
        return None

    # auto rename columns safely
    rename_map = {}

    year_col = find_col("YEAR")
    district_col = find_col("DISTRICT")
    municipality_col = find_col("MUNICIPAL")
    ward_col = find_col("WARD")

    if year_col:
        rename_map[year_col] = "YEAR"

    if district_col:
        rename_map[district_col] = "DISTRICT"

    if municipality_col:
        rename_map[municipality_col] = "MUNICIPALITY"

    if ward_col:
        rename_map[ward_col] = "WARD_NO"

    df.rename(columns=rename_map, inplace=True)

    # -----------------------------
    # FINAL CLEAN VALUES
    # -----------------------------
    df["YEAR"] = df["YEAR"].astype(str).str.strip()
    df["DISTRICT"] = df["DISTRICT"].astype(str).str.strip()
    df["MUNICIPALITY"] = df["MUNICIPALITY"].astype(str).str.strip()

    return df
# ----------------------------------------------------------
# DISTRICTS
# ----------------------------------------------------------
@app.route("/municipality/districts/<year>")
def muni_districts(year):

    df = load_municipality()

    df_year = df[df["YEAR"] == str(year)]

    districts = sorted(
        df_year["DISTRICT"]
        .dropna()
        .astype(str)
        .str.strip()
        .unique()
        .tolist()
    )

    return jsonify(districts)
# ----------------------------------------------------------
# MUNICIPALITIES
# ----------------------------------------------------------
@app.route("/municipality/municipalities/<year>/<district>")
def muni_municipalities(year, district):

    df = load_municipality()

    df["DISTRICT"] = df["DISTRICT"].astype(str).str.upper().str.strip()

    df_year = df[
        (df["YEAR"] == str(year)) &
        (df["DISTRICT"] == district.upper())
    ]

    municipalities = sorted(
        df_year["MUNICIPALITY"]
        .dropna()
        .astype(str)
        .str.strip()
        .unique()
        .tolist()
    )

    return jsonify(municipalities)
# ----------------------------------------------------------
# WARDS
# ----------------------------------------------------------
@app.route("/municipality/wards/<year>/<district>/<municipality>")
def muni_wards(year, district, municipality):

    df = load_municipality()

    data = df[
        (df["YEAR"] == str(year)) &
        (df["DISTRICT"].str.upper() == district.upper()) &
        (df["MUNICIPALITY"].str.lower() == municipality.lower())
    ]

    wards = sorted(
        data["WARD_NO"]
        .dropna()
        .astype(int)
        .unique()
        .tolist()
    )

    return jsonify(wards)
# ----------------------------------------------------------
# RESULT
# ----------------------------------------------------------
@app.route("/municipality/result")
def municipality_result():

    year = request.args.get("year")
    district = request.args.get("district")
    municipality = request.args.get("municipality")
    ward = request.args.get("ward")

    # ✅ USE SAFE LOADER
    df = load_municipality()

    # -----------------------------
    # FILTER DATA
    # -----------------------------
    data = df[
        (df["YEAR"] == str(year)) &
        (df["DISTRICT"].str.upper() == district.upper()) &
        (df["MUNICIPALITY"].str.upper() == municipality.upper())
    ]

    if data.empty:
        return jsonify({"error": "No data found"}), 404

    # -----------------------------
    # WINNERS ONLY
    # -----------------------------
    winners = data[
        data["RESULT STATUS"].str.contains("ELECT", case=False, na=False)
    ]

    seats = winners["PARTY"].value_counts().to_dict()
    total_wards = winners["WARD_NO"].nunique()
    max_seat = max(seats.values())

    # -----------------------------
    # SELECTED WARD
    # -----------------------------
    ward_row = winners[
        winners["WARD_NO"].astype(str) == str(ward)
    ]

    if ward_row.empty:
        return jsonify({"error": "Ward not found"}), 404

    ward_row = ward_row.iloc[0]

    total_votes = float(ward_row["TOTAL VOTES"])
    secured_votes = float(ward_row["VOTES SECURED"])

    vote_share = round(
        (secured_votes / total_votes) * 100, 2
    ) if total_votes else 0

    return jsonify({
        "district": district,
        "municipality": municipality,
        "reserved": ward_row["RESERVED FOR"],
        "ward_no": ward,
        "candidate": ward_row["ELECTED MEMBER NAME"],
        "party": ward_row["PARTY"],
        "winner_party": ward_row["PARTY"],
        "status": ward_row["RESULT STATUS"],
        "total_votes": int(total_votes),
        "votes_secured": int(secured_votes),
        "vote_share": vote_share,
        "wards": total_wards,
        "seats": seats,
        "max_seat": max_seat
    })
# =====================================================
# MUNICIPALITY FULL RESULT DASHBOARD
# =====================================================
@app.route("/municipality/full_result")
def municipality_full_result():

    year = request.args.get("year")
    district = request.args.get("district")
    municipality = request.args.get("municipality")
    ward = request.args.get("ward")

    df = load_municipality_file()

    # CLEAN COLUMN NAMES
    df.columns = df.columns.str.strip().str.upper()

    # AUTO DETECT COLUMN NAMES (fix your KeyError issues)
    colmap = {
        "DISTRICT": [c for c in df.columns if "DISTRICT" in c][0],
        "MUNICIPALITY": [c for c in df.columns if "MUNICIPALITY" in c][0],
        "WARD": [c for c in df.columns if "WARD" in c][0],
        "CANDIDATE": [c for c in df.columns if "ELECTED MEMBER" in c or "NAME" in c][0],
        "PARTY": [c for c in df.columns if "PARTY" in c][0],
        "TOTAL": [c for c in df.columns if "TOTAL" in c][0],
        "SECURED": [c for c in df.columns if "SECURED" in c][0],
        "STATUS": [c for c in df.columns if "STATUS" in c][0],
        "YEAR": [c for c in df.columns if "YEAR" in c][0],
        "RESERVED": [c for c in df.columns if "RESERVED" in c][0],
    }

    df = df[df[colmap["YEAR"]].astype(str) == str(year)]
    df = df[df[colmap["DISTRICT"]] == district]
    df = df[df[colmap["MUNICIPALITY"]] == municipality]

    # ---------------- SEAT DISTRIBUTION ----------------
    winners = df[df[colmap["STATUS"]].str.contains("Elected", case=False, na=False)]

    seat_dist = winners[colmap["PARTY"]].value_counts().to_dict()

    max_seats = max(seat_dist.values())
    top_parties = [p for p,v in seat_dist.items() if v == max_seats]

    # ---------------- SELECTED WARD ----------------
    ward_df = df[df[colmap["WARD"]].astype(str) == str(ward)]

    winner = ward_df.iloc[0]

    total_votes = int(winner[colmap["TOTAL"]])
    secured = int(winner[colmap["SECURED"]])

    vote_share = round((secured/total_votes)*100,2) if total_votes else 0

    return jsonify({
        "success": True,
        "district": district,
        "municipality": municipality,
        "total_wards": df[colmap["WARD"]].nunique(),
        "seat_distribution": seat_dist,
        "top_parties": top_parties,

        "ward": ward,
        "candidate": winner[colmap["CANDIDATE"]],
        "party": winner[colmap["PARTY"]],
        "status": winner[colmap["STATUS"]],
        "reserved": winner[colmap["RESERVED"]],
        "total_votes": total_votes,
        "votes_secured": secured,
        "vote_share": vote_share
    })
#=====================================================================
                      #mptc results
#=====================================================================
MPTC_FILE = os.path.join(BASE_DIR, "data", "mptc_results_list.xlsx")
@app.route("/mptc/districts/<year>")
def mptc_districts(year):

    df = pd.read_excel(MPTC_FILE)

    df["Year"] = df["Year"].astype(str).str.strip()
    df["District"] = df["District"].astype(str).str.strip()

    df_year = df[df["Year"] == year]

    districts = sorted(df_year["District"].dropna().unique().tolist())

    return jsonify(districts)
@app.route("/mptc/mandals/<year>/<district>")
def mptc_mandals(year, district):

    df = pd.read_excel(MPTC_FILE)

    df["Year"] = df["Year"].astype(str).str.strip()
    df["District"] = df["District"].astype(str).str.strip()

    filtered = df[
        (df["Year"] == year) &
        (df["District"] == district)
    ]

    mandals = sorted(filtered["Mandal"].dropna().unique().tolist())

    return jsonify(mandals)
@app.route("/mptc/result")
def mptc_result():

    year = request.args.get("year")
    district = request.args.get("district")
    mandal = request.args.get("mandal")

    df = pd.read_excel(MPTC_FILE)

    df["Year"] = df["Year"].astype(str).str.strip()

    filtered = df[
        (df["Year"] == year) &
        (df["District"] == district) &
        (df["Mandal"] == mandal)
    ]

    result = []

    for _, r in filtered.iterrows():
        result.append({
            "constituency": r["MPTC_Constituency"],
            "party": r["Party"],
            "year": r["Year"]
        })

    return jsonify(result)
#=====================================================================
                       # MP RESULTS
#=====================================================================
MP_FILE = os.path.join(BASE_DIR, "data", "MP_results_list.xlsx")
@app.route("/mp/constituencies/<year>")
def mp_constituencies(year):

    df = pd.read_excel(MP_FILE)

    df.columns = df.columns.str.strip()
    df["Year"] = df["Year"].astype(str).str.replace(".0","",regex=False).str.strip()
    df["Constituency"] = df["Constituency"].astype(str).str.strip()

    df_year = df[df["Year"] == str(year)]

    constituencies = sorted(
        df_year["Constituency"].dropna().unique().tolist()
    )

    return jsonify(constituencies)


@app.route("/mp/summary/<year>")
def mp_summary(year):

    df = pd.read_excel(MP_FILE)

    df.columns = df.columns.str.strip()
    df["Year"] = df["Year"].astype(str).str.replace(".0","",regex=False).str.strip()
    df["Party"] = df["Party"].astype(str).str.strip()

    df_year = df[df["Year"] == str(year)]

    if df_year.empty:
        return jsonify({"success": False})

    party_counts = df_year["Party"].value_counts().to_dict()

    return jsonify({
        "success": True,
        "seats": party_counts
    })
@app.route("/mp/result")
def mp_result():

    year = request.args.get("year")
    constituency = request.args.get("constituency")

    df = pd.read_excel(MP_FILE)

    # CLEAN COLUMN NAMES
    df.columns = df.columns.str.strip()

    # CLEAN VALUES PROPERLY
    df["Year"] = df["Year"].astype(str).str.replace(".0","",regex=False).str.strip()
    df["Constituency"] = df["Constituency"].astype(str).str.strip().str.upper()

    # CLEAN INPUT ALSO
    constituency = constituency.strip().upper()

    row = df[
        (df["Year"] == str(year)) &
        (df["Constituency"] == constituency)
    ]

    if row.empty:
        return jsonify({"error": "No Data"}), 404

    r = row.iloc[0]

    return jsonify({
        "year": r["Year"],
        "constituency": r["Constituency"],
        "winner": r["MP_NAME"],
        "winner_party": r["Party"],
        "winner_votes": int(str(r["Winner_votes"]).replace(",","")),
        "runner": r["Runner_up_Name"],
        "runner_party": r["Runner_party"],
        "runner_votes": int(str(r["Runner_votes"]).replace(",","")),
        "majority": int(str(r["Majority"]).replace(",","")),
        "total_votes": int(str(r["Total_votes"]).replace(",",""))
    })

MLC_FILE = os.path.join(BASE_DIR, "data", "MLC_Result_List.xlsx")

@app.route("/mlc/election_types/<year>")
def mlc_election_types(year):

    df = pd.read_excel(MLC_FILE)
    df.columns = df.columns.str.strip()
    df["year"] = df["year"].astype(str).str.replace(".0","",regex=False).str.strip()

    df_year = df[df["year"] == str(year)]

    types = sorted(df_year["Election_Type"].dropna().unique().tolist())

    return jsonify(types)


@app.route("/mlc/constituencies/<year>/<election_type>")
def mlc_constituencies(year, election_type):

    df = pd.read_excel(MLC_FILE)
    df.columns = df.columns.str.strip()
    df["year"] = df["year"].astype(str).str.replace(".0","",regex=False).str.strip()

    df_year = df[
        (df["year"] == str(year)) &
        (df["Election_Type"] == election_type)
    ]

    cons = sorted(df_year["District/Constituency"].dropna().unique().tolist())

    return jsonify(cons)


@app.route("/mlc/result")
def mlc_result():

    year = request.args.get("year")
    election_type = request.args.get("election_type")
    constituency = request.args.get("constituency")

    df = pd.read_excel(MLC_FILE)

    # Clean everything properly
    df.columns = df.columns.str.strip()

    df["year"] = df["year"].astype(str).str.strip()
    df["Election_Type"] = df["Election_Type"].astype(str).str.strip().str.lower()
    df["District/Constituency"] = df["District/Constituency"].astype(str).str.strip().str.lower()

    year = str(year).strip()
    election_type = election_type.strip().lower()
    constituency = constituency.strip().lower()

    print("Searching for:")
    print("Year:", year)
    print("Type:", election_type)
    print("Constituency:", constituency)

    filtered = df[
        (df["year"] == year) &
        (df["Election_Type"] == election_type) &
        (df["District/Constituency"] == constituency)
    ]

    print("Filtered rows:", len(filtered))

    if filtered.empty:
        return jsonify([])

    result = []

    for _, row in filtered.iterrows():
        result.append({
            "mlc_name": row["MLC_NAME"],
            "year": row["year"],
            "party": row["Party"]
        })

    return jsonify(result)

SARPANCH_FILE = os.path.join(BASE_DIR, "data", "Sarpanch_Result_List_1.xlsx")
@app.route("/sarpanch/districts/<year>")
def sarpanch_districts(year):

    df = pd.read_excel(SARPANCH_FILE)
    df.columns = df.columns.str.strip()

    df["Year"] = df["Year"].astype(str).str.replace(".0","",regex=False).str.strip()

    df_year = df[df["Year"] == str(year)]

    districts = sorted(df_year["District"].dropna().unique().tolist())

    return jsonify(districts)
@app.route("/sarpanch/mandals/<year>/<district>")
def sarpanch_mandals(year, district):

    df = pd.read_excel(SARPANCH_FILE)
    df.columns = df.columns.str.strip()

    df["Year"] = df["Year"].astype(str).str.replace(".0","",regex=False).str.strip()
    df["District"] = df["District"].astype(str).str.strip()

    df_filtered = df[
        (df["Year"] == str(year)) &
        (df["District"] == district)
    ]

    mandals = sorted(df_filtered["Mandal Name"].dropna().unique().tolist())

    return jsonify(mandals)
@app.route("/sarpanch/gram/<year>/<district>/<mandal>")
def sarpanch_gram(year, district, mandal):

    df = pd.read_excel(SARPANCH_FILE)
    df.columns = df.columns.str.strip()

    df["Year"] = df["Year"].astype(str).str.replace(".0","",regex=False).str.strip()

    df_filtered = df[
        (df["Year"] == str(year)) &
        (df["District"] == district) &
        (df["Mandal Name"] == mandal)
    ]

    grams = sorted(df_filtered["Grampanchayat Name"].dropna().unique().tolist())

    return jsonify(grams)
@app.route("/sarpanch/result")
def sarpanch_result():

    year = request.args.get("year")
    district = request.args.get("district")
    mandal = request.args.get("mandal")
    gram = request.args.get("gram")

    df = pd.read_excel(SARPANCH_FILE)
    df.columns = df.columns.str.strip()

    df["Year"] = df["Year"].astype(str).str.replace(".0","",regex=False).str.strip()

    row = df[
        (df["Year"] == str(year)) &
        (df["District"] == district) &
        (df["Mandal Name"] == mandal) &
        (df["Grampanchayat Name"] == gram)
    ]

    if row.empty:
        return jsonify({"error": "No Data"}), 404

    r = row.iloc[0]

    return jsonify({
        "district": r["District"],
        "mandal": r["Mandal Name"],
        "gram": r["Grampanchayat Name"],
        "reserved": r["Reserved for"],
        "candidate": r["Name of the Contesting Candidate"],
        "party": r["Party affiliation"],
        "status": r["Result Status"],
        "year": r["Year"]
    })
ZPTC_FILE = os.path.join(BASE_DIR, "data", "zptc_result_list.xlsx")
@app.route("/zptc/districts/<year>")
def zptc_districts(year):

    df = pd.read_excel(ZPTC_FILE)

    df.columns = df.columns.str.strip()

    df["Election_Year"] = df["Election_Year"].astype(str).str.replace(".0","",regex=False).str.strip()
    df["District"] = df["District"].astype(str).str.strip()

    df_year = df[df["Election_Year"] == str(year)]

    districts = sorted(df_year["District"].dropna().unique().tolist())

    return jsonify(districts)
@app.route("/zptc/constituencies/<year>/<district>")
def zptc_constituencies(year, district):

    df = pd.read_excel(ZPTC_FILE)

    df.columns = df.columns.str.strip()

    df["Election_Year"] = df["Election_Year"].astype(str).str.replace(".0","",regex=False).str.strip()
    df["District"] = df["District"].astype(str).str.strip()
    df["ZPTC_Constituency"] = df["ZPTC_Constituency"].astype(str).str.strip()

    district = district.strip()

    df_filtered = df[
        (df["Election_Year"] == str(year)) &
        (df["District"] == district)
    ]

    constituencies = sorted(
        df_filtered["ZPTC_Constituency"].dropna().unique().tolist()
    )

    return jsonify(constituencies)
@app.route("/zptc/summary/<year>")
def zptc_summary(year):

    df = pd.read_excel(ZPTC_FILE)

    df.columns = df.columns.str.strip()

    df["Election_Year"] = df["Election_Year"].astype(str).str.replace(".0","",regex=False).str.strip()
    df["Party"] = df["Party"].astype(str).str.strip().str.upper()

    df_year = df[df["Election_Year"] == str(year)]

    if df_year.empty:
        return jsonify({"success": False})
    party_counts = df_year["Party"].value_counts().to_dict()

    return jsonify({
        "success": True,
        "seats": party_counts
    })
@app.route("/zptc/result")
def zptc_result():

    year = request.args.get("year")
    district = request.args.get("district")
    constituency = request.args.get("constituency")

    if not year or not district or not constituency:
        return jsonify({"success": False})

    df = pd.read_excel(ZPTC_FILE)

    # CLEAN COLUMNS
    df.columns = df.columns.str.strip()

    # CLEAN VALUES
    df["Election_Year"] = df["Election_Year"].astype(str).str.replace(".0","",regex=False).str.strip()
    df["District"] = df["District"].astype(str).str.strip()
    df["ZPTC_Constituency"] = df["ZPTC_Constituency"].astype(str).str.strip()

    row = df[
        (df["Election_Year"] == str(year)) &
        (df["District"] == district.strip()) &
        (df["ZPTC_Constituency"] == constituency.strip())
    ]

    if row.empty:
        return jsonify({"success": False})

    r = row.iloc[0]

    return jsonify({
        "success": True,
        "district": r["District"],
        "constituency": r["ZPTC_Constituency"],
        "year": r["Election_Year"],
        "winner": r["Winner_Name"],
        "party": r["Party"],
        "winner_votes": int(r["Winner_Votes"]),
        "runner": r["Runner_up_Name"],
        "runner_party": r["Runner_Party"],
        "runner_votes": int(r["Runner_up_Votes"]),
        "majority": int(r["Majority"]),
        "total_votes": int(r["Total_Votes"])
    })

# --------------------------------------
@app.route("/")
def home():
    return "Telangana Election API Running 🚀"

if __name__ == "__main__":
    app.run(debug=True)
