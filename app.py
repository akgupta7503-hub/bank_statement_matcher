from flask import Flask, render_template, request, send_file, redirect, url_for, flash
import pandas as pd
from pathlib import Path
import tempfile

app = Flask(__name__)
app.secret_key = "supersecretkey"


@app.route("/", methods=["GET", "POST"])
def index():
    if request.method == "POST":
        try:
            # ---------------------------
            # Uploaded files
            # ---------------------------
            bank_file = request.files["bank_file"]
            container_file = request.files["container_file"]

            # ---------------------------
            # User inputs
            # ---------------------------
            bank_name = request.form["bank_name"]
            dr_voucher_type = request.form["dr_voucher_type"]
            cr_voucher_type = request.form["cr_voucher_type"]
            dr_voucher_start = request.form["dr_voucher_start"]
            cr_voucher_start = request.form["cr_voucher_start"]

            # ---------------------------
            # Save temp files
            # ---------------------------
            tmp_dir = Path(tempfile.mkdtemp())
            bank_path = tmp_dir / bank_file.filename
            container_path = tmp_dir / container_file.filename

            bank_file.save(bank_path)
            container_file.save(container_path)

            # ---------------------------
            # Read Excel
            # ---------------------------
            bank_df = pd.read_excel(bank_path)
            input_df = pd.read_excel(container_path)

            # ---------------------------
            # Normalize columns
            # ---------------------------
            bank_df.columns = bank_df.columns.str.strip().str.lower()
            input_df.columns = input_df.columns.str.strip().str.lower()

            # ---------------------------
            # Identify columns
            # ---------------------------
            particulars_col = next(
                (c for c in bank_df.columns
                 if any(k in c for k in ["particular", "narration", "description"])),
                None
            )

            dr_col = next((c for c in bank_df.columns if c == "dr" or c.endswith(" dr") or c.startswith("dr")), None)
            cr_col = next((c for c in bank_df.columns if c == "cr" or c.endswith(" cr") or c.startswith("cr")), None)

            date_col = next((c for c in bank_df.columns if "date" in c), None)

            container_col = next((c for c in input_df.columns if "container" in c), None)
            tally_col = next((c for c in input_df.columns if "tally" in c), None)

            if not particulars_col or not (dr_col or cr_col) or not container_col or not tally_col:
                flash("Missing required columns in Excel files.")
                return redirect(url_for("index"))

            # ---------------------------
            # IMPORTANT: make mapping columns safe strings (Vercel fix)
            # ---------------------------
            input_df[container_col] = input_df[container_col].astype(str)
            input_df[tally_col] = input_df[tally_col].astype(str)

            # ---------------------------
            # Convert DR / CR to numeric
            # ---------------------------
            if dr_col in bank_df.columns:
                bank_df[dr_col] = pd.to_numeric(bank_df[dr_col], errors="coerce").fillna(0)

            if cr_col in bank_df.columns:
                bank_df[cr_col] = pd.to_numeric(bank_df[cr_col], errors="coerce").fillna(0)

            # ---------------------------
            # Amount and Type
            # ---------------------------
            cols = []
            if dr_col:
                cols.append(dr_col)
            if cr_col:
                cols.append(cr_col)

            bank_df["Amount"] = bank_df[cols].sum(axis=1)

            bank_df["Type (DR/CR)"] = bank_df.apply(
                lambda r: "DR" if dr_col and r[dr_col] > 0 else
                          ("CR" if cr_col and r[cr_col] > 0 else ""),
                axis=1
            )

            # ---------------------------
            # Mapping dictionary
            # ---------------------------
            mapping_dict = (
                input_df[[container_col, tally_col]]
                .dropna()
                .set_index(container_col)[tally_col]
                .to_dict()
            )

            # ---------------------------
            # Particulars must be safe string (bank file fix)
            # ---------------------------
            bank_df[particulars_col] = bank_df[particulars_col].astype(str)

            # ---------------------------
            # Ledger mapping
            # ---------------------------
            def map_ledger(text):
                text = str(text).strip().lower()
                for container, ledger_value in mapping_dict.items():
                    if str(container).lower() in text:
                        return ledger_value
                return "Suspense"

            bank_df["Ledger"] = bank_df[particulars_col].apply(map_ledger)

            # ---------------------------
            # Voucher type
            # ---------------------------
            bank_df["Voucher Type"] = bank_df["Type (DR/CR)"].apply(
                lambda x: dr_voucher_type if x == "DR" else
                          (cr_voucher_type if x == "CR" else "")
            )

            # ---------------------------
            # Voucher numbers
            # ---------------------------
            dr_counter = int("".join(filter(str.isdigit, dr_voucher_start)) or 1)
            cr_counter = int("".join(filter(str.isdigit, cr_voucher_start)) or 1)

            dr_prefix = "".join(filter(str.isalpha, dr_voucher_start))
            cr_prefix = "".join(filter(str.isalpha, cr_voucher_start))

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

            # ---------------------------
            # Duplicate rows for contra entry (Vercel-safe)
            # ---------------------------
            new_rows = []

            for _, row in bank_df.iterrows():
                new_rows.append(row)

                new_row = row.copy()

                # clear all values safely
                for c in new_row.index:
                    new_row[c] = None

                new_row["Amount"] = row["Amount"]

                if row["Type (DR/CR)"] == "DR":
                    new_row["Type (DR/CR)"] = "CR"
                elif row["Type (DR/CR)"] == "CR":
                    new_row["Type (DR/CR)"] = "DR"

                new_row["Ledger"] = bank_name

                new_rows.append(new_row)

            bank_df = pd.DataFrame(new_rows)

            # ---------------------------
            # Reorder columns
            # ---------------------------
            final_cols = []

            if date_col and date_col in bank_df.columns:
                final_cols.append(date_col)

            if particulars_col and particulars_col in bank_df.columns:
                final_cols.append(particulars_col)

            preferred = ["Amount", "Type (DR/CR)", "Ledger", "Voucher Type", "Voucher Number"]

            for c in bank_df.columns:
                if c not in final_cols and c not in preferred:
                    final_cols.append(c)

            for c in preferred:
                if c in bank_df.columns:
                    final_cols.append(c)

            # unique order
            seen = set()
            final_cols = [c for c in final_cols if not (c in seen or seen.add(c))]

            bank_df = bank_df[final_cols]

            # ---------------------------
            # Save output
            # ---------------------------
            output_path = tmp_dir / "Bank_Statement_Updated.xlsx"
            bank_df.to_excel(output_path, index=False)

            return send_file(output_path, as_attachment=True)

        except Exception as e:
            flash(str(e))
            return redirect(url_for("index"))

    return render_template("index.html")


if __name__ == "__main__":
    app.run(debug=True)
