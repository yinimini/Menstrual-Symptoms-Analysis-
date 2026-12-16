from pathlib import Path
import matplotlib.pyplot as plt
import pandas as pd
from matplotlib.axes import Axes
from matplotlib.figure import Figure
from menstrual_symptoms_analysis.preprocessing.flatten_data import DataProcessor
import json
from menstrual_symptoms_analysis.extraction.json_reader import read_json
import seaborn as sns


class Analysis:
    """Load the raw data and generate all analysis plots."""

    def __init__(self, plot_dir: Path | None = None, show: bool = True) -> None:
        self.plot_dir = plot_dir or Path(__file__).resolve().parents[3] / "plots"
        self.show = show
        self.processor = DataProcessor(read_json())

    def _out(self, name: str) -> Path:
        return self.plot_dir / name

    @staticmethod
    def _save_and_show(
        figure: Figure,
        output_path: str | Path | None,
        show: bool,
    ) -> None:
        """Save a plot when a path is provided and optionally display it."""
        if output_path is not None:
            path = Path(output_path)
            path.parent.mkdir(parents=True, exist_ok=True)
            figure.savefig(path)

        if show:
            plt.show()

    def plot_cycle_lengths(
        self,
        cycles: pd.DataFrame,
        output_path: str | Path | None = None,
        show: bool | None = None,
    ) -> Axes:
        """
        Plot period and cycle lengths over time.

        Args:
            cycles (pd.DataFrame): Cycle records with period_start_date,
                period_length, and cycle_length columns.
            output_path (str | Path | None): Optional path where the plot is saved.
            show (bool | None): Whether to display the plot. Defaults to the
                instance's show setting.

        Returns:
            Axes: Matplotlib axes containing the cycle-length plot.
        """
        show = self.show if show is None else show
        dates = pd.to_datetime(cycles["period_start_date"])
        average_period_length = cycles["period_length"].mean()
        average_cycle_length = cycles["cycle_length"].mean()

        figure, axes = plt.subplots()
        axes.plot(dates, cycles["period_length"], "-o", label="My Period Length")
        axes.plot(dates, cycles["cycle_length"], "-o", label="My Cycle Length")
        axes.axhline(
            average_period_length,
            linestyle="dotted",
            color="b",
            label="My Average Period Length",
        )
        axes.axhline(
            average_cycle_length,
            linestyle="dotted",
            color="orange",
            label="My Average Cycle Length",
        )
        axes.axhspan(21, 35, alpha=0.3, color="orange", label="Regular Cycle Length Window")
        axes.axhspan(2, 7, alpha=0.3, color="b", label="Regular Period Length Window")
        axes.legend()
        axes.grid()
        axes.set(
            xlabel="Date",
            ylabel="Days",
            title="Cycle & Period Length Over Time",
        )

        self._save_and_show(figure, output_path, show)

        return axes

    def plot_period_intensity_heatmap(
        self,
        cycles: pd.DataFrame,
        output_path: str | Path | None = None,
        show: bool | None = None,
    ) -> Axes:
        """
        Plot daily period intensity for each cycle.

        Args:
            cycles (pd.DataFrame): Cycle records with one or more DayN intensity
                columns.
            output_path (str | Path | None): Optional path where the plot is saved.
            show (bool | None): Whether to display the plot. Defaults to the
                instance's show setting.

        Returns:
            Axes: Matplotlib axes containing the period-intensity heatmap.
        """
        show = self.show if show is None else show
        day_columns = sorted(
            (
                column
                for column in cycles.columns
                if column.startswith("Day") and column[3:].isdigit()
            ),
            key=lambda column: int(column[3:]),
        )
        if not day_columns:
            raise ValueError("cycles must contain at least one DayN intensity column")

        figure, axes = plt.subplots(figsize=(10, 8))
        sns.heatmap(
            cycles[day_columns],
            cmap="Reds",
            vmin=0,
            cbar=True,
            cbar_kws={
                "ticks": [0, 1, 2, 3, 4],
                "label": (
                    "Intensity level: 0=No Data, 1=Light, 2=Medium, "
                    "3=Heavy, 4=Blood Clots"
                ),
            },
            ax=axes,
        )
        axes.set(
            xlabel="Cycle Day",
            ylabel="Cycle Number",
            title="Period Intensity Across Cycles",
        )

        self._save_and_show(figure, output_path, show)

        return axes

    def plot_average_period_intensity(
        self,
        cycles: pd.DataFrame,
        output_path: str | Path | None = None,
        show: bool | None = None,
    ) -> Axes:
        """
        Plot average period intensity for each day across cycles.

        Missing values are excluded from each day's average.

        Args:
            cycles (pd.DataFrame): Cycle records with one or more DayN intensity
                columns.
            output_path (str | Path | None): Optional path where the plot is saved.
            show (bool | None): Whether to display the plot. Defaults to the
                instance's show setting.

        Returns:
            Axes: Matplotlib axes containing the average-intensity plot.

        Raises:
            ValueError: If the DataFrame contains no DayN intensity columns.
        """
        show = self.show if show is None else show
        day_columns = sorted(
            (
                column
                for column in cycles.columns
                if column.startswith("Day") and column[3:].isdigit()
            ),
            key=lambda column: int(column[3:]),
        )
        if not day_columns:
            raise ValueError("cycles must contain at least one DayN intensity column")

        mean_intensity = cycles[day_columns].mean()
        figure, axes = plt.subplots()
        axes.plot(mean_intensity.index, mean_intensity, marker="o")
        axes.set(
            xlabel="Day",
            ylabel="Average Intensity",
            title="Average Period Intensity Curve",
        )
        axes.set_yticks(
            [0, 1, 2, 3, 4],
            ["No Data", "Light", "Medium", "Heavy", "Blood Clots"],
        )

        self._save_and_show(figure, output_path, show)

        return axes

    def plot_symptom_correlations(
        self,
        symptoms: pd.DataFrame,
        top_n: int = 12,
        output_path: str | Path | None = None,
        show: bool | None = None,
    ) -> Axes:
        """
        Plot correlations among the most common symptoms logged during periods.

        Each row in the symptom matrix represents a period, and each column
        represents a symptom. Values are capped at one so repeated logs in the
        same period count as a single occurrence.

        Args:
            symptoms (pd.DataFrame): Symptom records with period_id and subcategory
                columns.
            top_n (int): Number of common symptoms to include in the plot.
            output_path (str | Path | None): Optional path where the plot is saved.
            show (bool | None): Whether to display the plot. Defaults to the
                instance's show setting.

        Returns:
            Axes: Matplotlib axes containing the symptom-correlation heatmap.

        Raises:
            ValueError: If top_n is less than one or no period symptoms are present.
        """
        show = self.show if show is None else show
        if top_n < 1:
            raise ValueError("top_n must be greater than zero")

        period_data = symptoms[symptoms["period_id"].notna()]
        top_symptoms = period_data["subcategory"].value_counts().head(top_n).index
        if len(top_symptoms) == 0:
            raise ValueError("symptoms must contain logged symptoms within periods")

        filtered_data = period_data[period_data["subcategory"].isin(top_symptoms)]
        symptom_matrix = pd.crosstab(
            filtered_data["period_id"],
            filtered_data["subcategory"],
        ).clip(upper=1)
        symptom_correlations = symptom_matrix.corr()

        figure, axes = plt.subplots(figsize=(10, 8))
        sns.heatmap(
            symptom_correlations,
            cmap="coolwarm",
            vmin=-1,
            vmax=1,
            center=0,
            annot=True,
            fmt=".2f",
            square=True,
            ax=axes,
        )
        axes.set_title("Correlations Between Common Period Symptoms")
        axes.tick_params(axis="x", labelrotation=45)
        axes.tick_params(axis="y", labelrotation=0)
        for label in axes.get_xticklabels():
            label.set_horizontalalignment("right")
        figure.tight_layout()

        self._save_and_show(figure, output_path, show)

        return axes

    def plot_top_period_symptoms(
        self,
        symptoms: pd.DataFrame,
        top_n: int = 3,
        output_path: str | Path | None = None,
        show: bool | None = None,
    ) -> Axes:
        """
        Plot the most frequently logged symptoms during periods.

        Args:
            symptoms (pd.DataFrame): Symptom records with period_id and subcategory
                columns.
            top_n (int): Number of common symptoms to include.
            output_path (str | Path | None): Optional path where the plot is saved.
            show (bool | None): Whether to display the plot. Defaults to the
                instance's show setting.

        Returns:
            Axes: Matplotlib axes containing the symptom pie chart.

        Raises:
            ValueError: If top_n is less than one or no period symptoms are present.
        """
        show = self.show if show is None else show
        if top_n < 1:
            raise ValueError("top_n must be greater than zero")

        period_symptoms = symptoms[symptoms["period_id"].notna()]
        symptom_counts = period_symptoms["subcategory"].value_counts().head(top_n)
        if symptom_counts.empty:
            raise ValueError("symptoms must contain logged symptoms within periods")

        figure, axes = plt.subplots(figsize=(8, 8))
        axes.pie(
            symptom_counts.values,
            labels=symptom_counts.index,
            autopct="%1.1f%%",
            startangle=90,
        )
        axes.set_title(f"Top {top_n} Most Common Period Symptoms")
        axes.axis("equal")

        self._save_and_show(figure, output_path, show)

        return axes

    def plot_top_symptoms_by_cycle(
        self,
        symptoms: pd.DataFrame,
        top_n: int = 3,
        output_path: str | Path | None = None,
        show: bool | None = None,
    ) -> Axes:
        """
        Plot how often each symptom ranks among the top symptoms per period.

        Args:
            symptoms (pd.DataFrame): Symptom records with period_id,
                period_number, and subcategory columns.
            top_n (int): Number of most frequent symptoms to select per period.
            output_path (str | Path | None): Optional path where the plot is saved.
            show (bool | None): Whether to display the plot. Defaults to the
                instance's show setting.

        Returns:
            Axes: Matplotlib axes containing the symptom heatmap.

        Raises:
            ValueError: If top_n is less than one or no period symptoms are present.
        """
        show = self.show if show is None else show
        if top_n < 1:
            raise ValueError("top_n must be greater than zero")

        period_data = symptoms[symptoms["period_id"].notna()]
        symptom_counts = (
            period_data.groupby(["period_number", "subcategory"])
            .size()
            .reset_index(name="count")
        )
        top_symptoms = (
            symptom_counts.sort_values(
                ["period_number", "count"],
                ascending=[True, False],
            )
            .groupby("period_number")
            .head(top_n)
        )
        plot_data = (
            top_symptoms.groupby(["period_number", "subcategory"])
            .size()
            .unstack(fill_value=0)
        )
        if plot_data.empty:
            raise ValueError("symptoms must contain logged symptoms within periods")

        figure, axes = plt.subplots(figsize=(14, 8))
        sns.heatmap(
            plot_data,
            cmap="YlOrRd",
            linewidths=0.3,
            annot=True,
            fmt="g",
            ax=axes,
        )
        axes.set(
            title=f"Top {top_n} Symptoms Across Periods",
            xlabel="Symptoms",
            ylabel="Menstrual Cycle",
        )
        axes.tick_params(axis="x", labelrotation=45)
        for label in axes.get_xticklabels():
            label.set_horizontalalignment("right")
        figure.tight_layout()

        self._save_and_show(figure, output_path, show)

        return axes

    def run(self) -> None:
        """Generate all analysis plots and save them to the plot directory."""
        # prep cycles data for plotting
        cycles = self.processor.extract_cycles_data()

        # plot cycle lengths
        self.plot_cycle_lengths(
            cycles,
            output_path=self._out("cycle_lengths_analysis.png"),
        )

        # plot period intensity heatmap and average intensity
        cycles_filled = self.processor.expand_period_intensity(cycles)
        self.plot_period_intensity_heatmap(
            cycles_filled,
            output_path=self._out("period_intensity_heatmap.png"),
        )
        self.plot_average_period_intensity(
            cycles_filled,
            output_path=self._out("average_period_intensity.png"),
        )

        # prep symptoms data for plotting
        symptoms = self.processor.extract_symptoms_data()
        symptoms = self.processor.add_cycle_info_to_symptoms(symptoms, cycles)

        # plot symptom correlations
        self.plot_symptom_correlations(
            symptoms,
            top_n=12,
            output_path=self._out("symptom_correlations.png"),
        )

        # plot top 5 period symptoms
        self.plot_top_period_symptoms(
            symptoms,
            top_n=5,
            output_path=self._out("top_period_symptoms.png"),
        )

        # plot top 3 symptoms by cycle
        self.plot_top_symptoms_by_cycle(
            symptoms,
            top_n=3,
            output_path=self._out("top_symptoms_by_cycle.png"),
        )


if __name__ == "__main__":
    Analysis().run()
