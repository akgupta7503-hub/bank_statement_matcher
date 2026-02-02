from flask import Flask, render_template, request, send_file, redirect, url_for, flash
import pandas as pd
from pathlib import Path
import tempfile
import os

app = Flask(__name__)
app.secret_key = "supersecretkey"

@app.route("/", methods=["GET", "POST"])
def index():
    if request.method == "POST":
        try:
            # --- Uploaded files ---
            bank_file = request.files["bank_file"]
            container_file = request.files["container_file"]

            # --- User inputs ---
            bank_name = request.form["bank_name"]
            dr_voucher_type = request.form["dr_voucher_type"]
            cr_voucher_type = request.form["cr_voucher_type"]
            dr_voucher_start = request.form["dr_voucher_start"]
            cr_voucher_start = request.form["cr_voucher_start"]

            # --- Save uploaded files temporarily ---
            tmp_dir = Path(tempfile.mkdtemp())
            bank_path = tmp_dir / "bank.xlsx"
            container_path = tmp_dir / "container.xlsx"
            bank_file.save(bank_path)
            container_file.save(container_path)

            # --- Read Excel files ---
            bank_df = pd.read_excel(bank_path)
            input_df = pd.read_excel(container_path)

            # Clean column names
            bank_df.columns = bank_df.columns.str.strip().str.lower()
            input_df.columns = input_df.columns.str.strip().str.lower()

            # Identify columns
            particulars_col = next((c for c in bank_df.columns if "particular" in c), None)
            dr_col = next((c for c in bank_df.columns if "dr" in c), None)
            cr_col = next((c for c in bank_df.columns if "cr" in c), None)
            date_col = next((c for c in bank_df.columns if "date" in c), None)

            container_col = next((c for c in input_df.columns if "container" in c), None)
            tally_col = next((c for c in input_df.columns if "tally" in c), None)

            if not particulars_col or not (dr_col or cr_col) or not container_col or not tally_col:
                flash("Missing required columns in Excel files.")
                return redirect(url_for("index"))

            # Convert DR/CR to numeric safely
            for col in [dr_col, cr_col]:
                if col in bank_df.columns:
                    bank_df[col] = pd.to_numeric(bank_df[col], errors='coerce').fillna(0)

            # Merge DR and CR into one Amount column
            bank_df["Amount"] = bank_df[[dr_col, cr_col]].fillna(0).sum(axis=1)
            bank_df["Type (DR/CR)"] = bank_df.apply(
                lambda r: "DR" if r.get(dr_col, 0) > 0 else ("CR" if r.get(cr_col, 0) > 0 else ""),
                axis=1
            )

            # Mapping File Container → Ledger
            mapping_dict = (
                input_df[[container_col, tally_col]]
                .dropna(subset=[container_col, tally_col])
                .set_index(container_col)[tally_col]
                .to_dict()
            )

            # Matching logic
            def map_ledger(text):
                text = str(text).strip()
                for container, ledger_value in mapping_dict.items():
                    if pd.notna(container) and container.lower() in text.lower():
                        return ledger_value
                return "Suspense"

            bank_df["Ledger"] = bank_df[particulars_col].apply(map_ledger)

            # Generate Voucher Type
            bank_df["Voucher Type"] = bank_df["Type (DR/CR)"].apply(
                lambda x: dr_voucher_type if x == "DR" else (cr_voucher_type if x == "CR" else "")
            )

            # Generate Voucher Numbers
            dr_counter = int(''.join(filter(str.isdigit, dr_voucher_start)) or 1)
            cr_counter = int(''.join(filter(str.isdigit, cr_voucher_start)) or 1)
            dr_prefix = ''.join(filter(str.isalpha, dr_voucher_start))
            cr_prefix = ''.join(filter(str.isalpha, cr_voucher_start))

            voucher_numbers = []
            for _, row in bank_df.iterrows():
                if row["Type (DR/CR)"] == "DR":
                    voucher_numbers.append(f"{dr_prefix}{dr_counter:03d}")
                    dr_counter += 1
                elif row["Type (DR/CR)"] == "CR":
                    voucher_numbers.append(f"{cr_prefix}{cr_counter:03d}")
                    cr_counter += 1
                else:
                    voucher_numbers.append("")
            bank_df["Voucher Number"] = voucher_numbers

            # Duplicate rows for contra entry
            blank_rows = []
            for _, row in bank_df.iterrows():
                blank_rows.append(row)
                new_row = pd.Series({col: "" for col in bank_df.columns})
                new_row["Amount"] = row["Amount"]
                if row["Type (DR/CR)"] == "DR":
                    new_row["Type (DR/CR)"] = "CR"
                elif row["Type (DR/CR)"] == "CR":
                    new_row["Type (DR/CR)"] = "DR"
                new_row["Ledger"] = bank_name
                blank_rows.append(new_row)
            bank_df = pd.DataFrame(blank_rows)

            # Reorder columns
            reorder_cols = []
            if date_col and date_col in bank_df.columns:
                reorder_cols.append(date_col)
            if particulars_col and particulars_col in bank_df.columns:
                reorder_cols.append(particulars_col)

            core_cols = ["amount", "type (dr/cr)", "ledger", "voucher type", "voucher number"]
            other_cols = [c for c in bank_df.columns if c not in reorder_cols + core_cols]
            final_cols = reorder_cols + other_cols + ["Amount", "Type (DR/CR)", "Ledger", "Voucher Type", "Voucher Number"]
            final_cols = [c for i, c in enumerate(final_cols) if c in bank_df.columns and c not in final_cols[:i]]
            bank_df = bank_df[final_cols]

            # Save result to temp file
            output_path = tmp_dir / "Bank_Statement_Updated.xlsx"
            bank_df.to_excel(output_path, index=False)

            return send_file(output_path, as_attachment=True)

        except Exception as e:
            flash(f"Error: {e}")
            return redirect(url_for("index"))

    return render_template("index.html")

if __name__ == "__main__":
    app.run(debug=True)
