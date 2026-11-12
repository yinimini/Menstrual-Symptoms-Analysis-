from pathlib import Path

from ..extraction.json_reader import read_json
import pandas as pd
import json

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

    def flatten_user_patterns_data(
        self,
    ) -> pd.DataFrame:
        """
        Parse and flatten JSON-encoded user pattern data.

        Parses the JSON strings in the 'data' column, expands the
        resulting dictionaries into separate columns, and combines
        them with the original columns excluding 'data'.

        Args:
            data (pd.DataFrame): The DataFrame containing the JSON-encoded user pattern data.

        Returns:
            pd.DataFrame: The flattened DataFrame containing user pattern data.
            It has cycles ids, symptoms as category and DrawingPain as subcategory.
        """
        user_patterns = self.extract_dataframe("operationalData", "user_patterns")
        user_patterns["data"] = user_patterns["data"].apply(json.loads)

        data = pd.concat(
            [
                user_patterns.drop(columns=["data"]),
                pd.json_normalize(user_patterns["data"])
            ],
            axis=1
        )

        return data

    def explore_symptoms_data(self) -> pd.DataFrame:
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


if __name__ == "__main__":
    data = read_json()
    processor = DataProcessor(data)
    user_patterns = processor.flatten_user_patterns_data()
    symptoms = processor.explore_symptoms_data()
    output_dir = Path(__file__).resolve().parents[3] / "processed_data"

    user_patterns_path = output_dir / "user_patterns_flattened.csv"
    symptoms_path = output_dir / "symptoms_data.csv"
    user_patterns.to_csv(user_patterns_path, index=False, encoding="utf-8-sig")
    symptoms.to_csv(symptoms_path, index=False, encoding="utf-8-sig")
    print(f"Saved {len(user_patterns)} rows to {user_patterns_path}")
    print(f"Saved {len(symptoms)} rows to {symptoms_path}")