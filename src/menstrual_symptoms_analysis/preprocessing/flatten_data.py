from pathlib import Path

from ..extraction.json_reader import read_json
import pandas as pd
import json
import numpy as np

class DataProcessor:

    def __init__(self, data: dict) -> None:
        """
        Initialize the processor with the source data.

        Args:
            data (dict): Original dictionary containing the nested data to process.

        """
        self.data = data

    def extract_dataframe(
        self,
        parent_key: str,
        child_key: str
    ) -> pd.DataFrame:
        """
        Extract nested records and create a DataFrame.

        Args:
            parent_key (str): Key in the original dictionary whose value contains the child key.
            child_key (str): Key in the nested dictionary to extract.

        Returns:
            pd.DataFrame: A DataFrame containing the extracted records.
        """
        return pd.DataFrame(
            self.data[parent_key][child_key]
        )

    def extract_symptoms_data(self) -> pd.DataFrame:
        """
        Filter unlogged symptoms and join notes to symptom records by date.

        Returns:
            pd.DataFrame: Symptom records joined with note text in a 'notes' column.
        """
        df_point_events_manual_v2 = self.extract_dataframe(
            "operationalData",
            "point_events_manual_v2"
        )
        df_symptoms_cleaned = df_point_events_manual_v2[
            df_point_events_manual_v2["subcategory"] != "N/A"
        ]
        df_notes = self.extract_dataframe("operationalData", "notes")

        print(df_symptoms_cleaned["category"].unique())
        print(df_symptoms_cleaned["subcategory"].unique())

        return df_symptoms_cleaned.merge(
            df_notes[["date", "text"]],
            on="date",
            how="outer"
        )

    def extract_cycles_data(self) -> pd.DataFrame:
        """
        Extract cycles in chronological order and calculate period and cycle lengths.

        Period length is the number of days between period start and end.
        Cycle length is the number of days between the previous period end and
        the current period start. The first cycle has no previous cycle, so its
        cycle length is missing.

        Returns:
            pd.DataFrame: Cycle records with period_length and cycle_length columns.
        """
        df_cycles = self.extract_dataframe("operationalData", "cycles").copy()
        df_cycles["period_start_date"] = pd.to_datetime(
            df_cycles["period_start_date"]
        )
        df_cycles["period_end_date"] = pd.to_datetime(
            df_cycles["period_end_date"]
        )
        df_cycles = df_cycles.sort_values(
            "period_start_date"
        ).reset_index(drop=True)

        df_cycles["period_length"] = (
            df_cycles["period_end_date"] - df_cycles["period_start_date"]
        ).dt.days
        df_cycles["cycle_length"] = (
            df_cycles["period_start_date"] - df_cycles["period_end_date"].shift(1)
        ).dt.days
        df_cycles["period_number"] = df_cycles.index + 1
        df_cycles["period_id"] = (
            df_cycles["period_start_date"].dt.strftime("%Y-%m-%d")
            + "_to_"
            + df_cycles["period_end_date"].dt.strftime("%Y-%m-%d")
            + "_cycle_"
            + df_cycles["period_number"].astype(str)
        )

        return df_cycles

    def add_cycle_info_to_symptoms(
        self,
        symptoms: pd.DataFrame,
        cycles: pd.DataFrame | None = None
    ) -> pd.DataFrame:
        """
        Assign each symptom dated during a recorded period its period number and ID.

        Dates are matched by calendar day, including the full period end date.
        Symptom records outside recorded periods are retained with missing period
        identifiers.
        """
        if cycles is None:
            cycles = self.extract_cycles_data()

        symptoms = symptoms.copy()
        symptoms = symptoms.drop(
            columns=[
                "period_number",
                "period_id",
                "cycle_start_date",
                "cycle_end_date",
                "_symptom_day",
                "_row_order",
            ],
            errors="ignore"
        )
        symptoms["_row_order"] = np.arange(len(symptoms))
        symptoms["_symptom_day"] = pd.to_datetime(symptoms["date"]).dt.normalize()
        cycles_for_merge = cycles[
            ["period_start_date", "period_end_date", "period_number", "period_id"]
        ].copy()
        cycles_for_merge["cycle_start_date"] = pd.to_datetime(
            cycles_for_merge.pop("period_start_date")
        ).dt.normalize()
        cycles_for_merge["cycle_end_date"] = pd.to_datetime(
            cycles_for_merge.pop("period_end_date")
        ).dt.normalize()
        cycles_for_merge = cycles_for_merge.dropna(
            subset=["cycle_start_date", "cycle_end_date"]
        ).sort_values("cycle_start_date")

        dated_symptoms = symptoms[symptoms["_symptom_day"].notna()].sort_values(
            "_symptom_day"
        )
        undated_symptoms = symptoms[symptoms["_symptom_day"].isna()].copy()

        if not dated_symptoms.empty and not cycles_for_merge.empty:
            dated_symptoms = pd.merge_asof(
                dated_symptoms,
                cycles_for_merge,
                left_on="_symptom_day",
                right_on="cycle_start_date",
                direction="backward"
            )
            in_period = (
                dated_symptoms["cycle_end_date"].notna()
                & (dated_symptoms["_symptom_day"] <= dated_symptoms["cycle_end_date"])
            )
            dated_symptoms.loc[~in_period, ["period_number", "period_id"]] = np.nan
            dated_symptoms = dated_symptoms.drop(
                columns=["cycle_start_date", "cycle_end_date"]
            )
        else:
            dated_symptoms["period_number"] = np.nan
            dated_symptoms["period_id"] = np.nan

        undated_symptoms["period_number"] = np.nan
        undated_symptoms["period_id"] = np.nan
        return (
            pd.concat([dated_symptoms, undated_symptoms])
            .sort_values("_row_order")
            .drop(columns=["_symptom_day", "_row_order"])
            .reset_index(drop=True)
        )

    def expand_period_intensity(
        self,
        cycles: pd.DataFrame | None = None
    ) -> pd.DataFrame:
        """
        Expand period intensity day indexes into Day1, Day2, ... columns.

        Missing values between logged intensities are filled with the preceding logged value. Values before the first log and after the last log stay missing; zero is treated as unlogged.
        """
        if cycles is None:
            cycles = self.extract_cycles_data()
        expanded = cycles.copy()

        def parse_intensity(value: object) -> dict[str, object]:
            if isinstance(value, str):
                value = json.loads(value)
            if value is None or (isinstance(value, float) and np.isnan(value)):
                return {}
            if not isinstance(value, dict):
                raise ValueError("period_intensity must contain a JSON object")
            return value

        intensity_records = expanded["period_intensity"].apply(parse_intensity)
        day_indexes = [
            int(day)
            for record in intensity_records
            for day in record
        ]
        number_of_days = max(10, max(day_indexes, default=9) + 1)
        day_columns = [f"Day{day + 1}" for day in range(number_of_days)]
        intensity_by_day = pd.DataFrame(
            [
                {f"Day{int(day) + 1}": value for day, value in record.items()}
                for record in intensity_records
            ],
            index=expanded.index
        ).reindex(columns=day_columns)

        original_values = intensity_by_day.replace(0, np.nan)
        filled_values = original_values.ffill(axis=1)
        logged = original_values.notna().to_numpy()
        last_logged_positions = np.where(
            logged,
            np.arange(number_of_days),
            -1
        ).max(axis=1)
        within_logged_range = (
            np.arange(number_of_days)[None, :]
            <= last_logged_positions[:, None]
        )
        expanded[day_columns] = filled_values.where(within_logged_range)
        return expanded


    def run(
        self,
        output_dir: Path | None = None,
        save: bool = True,
    ) -> tuple[pd.DataFrame, pd.DataFrame]:
        """
        Flatten the raw data and optionally save symptoms and cycles as CSV files.

        Args:
            output_dir (Path | None): Directory where the CSV files are saved.
                Defaults to the project's processed_data directory.
            save (bool): Whether to write the CSV files. When False, only the
                DataFrames are returned.

        Returns:
            tuple[pd.DataFrame, pd.DataFrame]: The symptoms and cycles DataFrames.
        """
        symptoms = self.extract_symptoms_data()
        cycles = self.extract_cycles_data()

        symptoms = self.add_cycle_info_to_symptoms(symptoms, cycles)
        cycles = self.expand_period_intensity(cycles)

        if save:
            if output_dir is None:
                output_dir = Path(__file__).resolve().parents[3] / "processed_data"

            symptoms_path = output_dir / "symptoms_data.csv"
            cycles_path = output_dir / "cycles_data.csv"
            symptoms.to_csv(symptoms_path, index=False, encoding="utf-8-sig")
            cycles.to_csv(cycles_path, index=False, encoding="utf-8-sig")

            print(f"Saved {len(symptoms)} rows to {symptoms_path}")
            print(f"Saved {len(cycles)} rows to {cycles_path}")

        return symptoms, cycles


if __name__ == "__main__":
    DataProcessor(read_json()).run(save=False)