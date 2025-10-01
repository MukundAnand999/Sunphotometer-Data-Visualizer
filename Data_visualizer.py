#Steps to take before running this Application.
#Before running this program make sure to install the required libraries using pip or you can copy 5th line and paste the line below in your terminal.
# to run this file in Linux copy 4th line
# python3 Data_visualizer.py
# pip install pandas numpy PyQt5 seaborn matplotlib scipy
#Now Ready to Go.



import sys
import pandas as pd
import matplotlib.pyplot as plt
import seaborn as sns
from PyQt5.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout,
    QLabel, QLineEdit, QPushButton, QComboBox, QFileDialog,
    QGridLayout, QMessageBox, QListWidget, QAbstractItemView, QSizePolicy, QTextEdit
)
from PyQt5.QtCore import Qt
from PyQt5.QtGui import QPalette, QColor
from matplotlib.backends.backend_qt5agg import FigureCanvasQTAgg as FigureCanvas
from matplotlib.backends.backend_qt5agg import NavigationToolbar2QT as NavigationToolbar
from scipy.stats import linregress # Import linregress for calculating slope and intercept

class ExcelChartGenerator(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("Excel Data Chart Generator")
        self.setGeometry(100, 100, 1000, 800) # Increased window size

        self.file_path = QLineEdit()
        self.load_button = QPushButton("Load Data")
        self.browse_button = QPushButton("Browse")
        self.x_combo = QComboBox()
        self.y_list_widget = QListWidget() # Changed from QComboBox to QListWidget
        self.y_list_widget.setSelectionMode(QAbstractItemView.MultiSelection) # Enable multi-selection
        self.chart_combo = QComboBox()
        self.title_entry = QLineEdit()
        self.generate_button = QPushButton("Generate Chart")
        self.chart_canvas = None
        self.toolbar = None
        self.df = None
        self.columns = []
        self.numerical_columns = [] # To store only numerical columns for Y-axis
        self.intercept_display = QTextEdit() # New: Widget to display intercepts
        self.intercept_display.setReadOnly(True) # Make it read-only
        self.intercept_display.setFixedHeight(100) # Give it a fixed height

        self._set_theme()
        self._init_ui()

    def _set_theme(self):
        """Sets a dark theme with yellow accents for the application."""
        palette = QPalette()
        palette.setColor(QPalette.Window, QColor(0, 0, 0))         # Black background
        palette.setColor(QPalette.WindowText, QColor(255, 255, 0)) # Yellow text
        palette.setColor(QPalette.Base, QColor(50, 50, 50))         # Darker base for input fields
        palette.setColor(QPalette.Text, QColor(255, 255, 0))       # Yellow input text
        palette.setColor(QPalette.Button, QColor(70, 70, 70))       # Dark button background
        palette.setColor(QPalette.ButtonText, QColor(255, 255, 0)) # Yellow button text
        palette.setColor(QPalette.Highlight, QColor(255, 255, 0))   # Yellow highlight
        palette.setColor(QPalette.HighlightedText, QColor(0, 0, 0)) # Black highlighted text
        palette.setColor(QPalette.Active, QPalette.Button, QColor(90, 90, 90)) # Button hover/active
        palette.setColor(QPalette.Disabled, QPalette.Text, QColor(150, 150, 0)) # Disabled text color
        palette.setColor(QPalette.Disabled, QPalette.ButtonText, QColor(150, 150, 0)) # Disabled button text

        self.setPalette(palette)
        # Apply a style that respects the palette well
        QApplication.setStyle('Fusion')

    def _init_ui(self):
        """Initializes the user interface components and layout."""
        central_widget = QWidget()
        self.setCentralWidget(central_widget)

        layout = QVBoxLayout()

        # File selection section
        file_layout = QHBoxLayout()
        file_layout.addWidget(QLabel("Select Excel File:"))
        file_layout.addWidget(self.file_path)
        # Set size policy to give more space to the file path input
        self_file_path_size_policy = QSizePolicy(QSizePolicy.Expanding, QSizePolicy.Preferred)
        self_file_path_size_policy.setHorizontalStretch(3)
        self.file_path.setSizePolicy(self_file_path_size_policy)
        file_layout.addWidget(self.browse_button)
        layout.addLayout(file_layout)

        layout.addWidget(self.load_button)

        # Axis and chart type selection section
        input_layout = QGridLayout()
        input_layout.addWidget(QLabel("Select X-axis:"), 0, 0)
        input_layout.addWidget(self.x_combo, 0, 1)
        input_layout.addWidget(QLabel("Select Y-axis (Ctrl+Click for multiple):"), 1, 0)
        input_layout.addWidget(self.y_list_widget, 1, 1) # Use QListWidget
        input_layout.addWidget(QLabel("Select Chart Type:"), 2, 0)
        self.chart_combo.addItems(["line", "bar", "scatter", "hist", "box", "violin", "Langley Plot"]) # Added Langley Plot
        input_layout.addWidget(self.chart_combo, 2, 1)
        input_layout.addWidget(QLabel("Chart Title:"), 3, 0)
        input_layout.addWidget(self.title_entry, 3, 1)
        layout.addLayout(input_layout)

        layout.addWidget(self.generate_button)

        # Chart display area
        self.chart_area = QWidget()
        self.chart_layout = QVBoxLayout()
        self.chart_area.setLayout(self.chart_layout)
        layout.addWidget(self.chart_area)

        # New: Add intercept display area
        layout.addWidget(QLabel("Calculated Intercepts and Equations:"))
        layout.addWidget(self.intercept_display)

        central_widget.setLayout(layout)

        # Connect signals to slots
        self.browse_button.clicked.connect(self.browse_file)
        self.load_button.clicked.connect(self.load_data)
        self.generate_button.clicked.connect(self.generate_chart)
        self.chart_combo.currentIndexChanged.connect(self._update_ui_for_chart_type) # Connect for dynamic UI

        # Initial state of UI elements
        self.load_button.setEnabled(False)
        self.generate_button.setEnabled(False)
        self.x_combo.addItem("Select Column")
        self.y_list_widget.setEnabled(False) # Disable until data is loaded
        self.x_combo.setEnabled(False) # Disable until data is loaded


    def browse_file(self):
        """Opens a file dialog to select an Excel file."""
        file_path, _ = QFileDialog.getOpenFileName(
            self,
            "Select Excel File",
            "",
            "Excel files (*.xlsx *.xls);;All files (*.*)"
        )
        if file_path:
            self.file_path.setText(file_path)
            self.load_button.setEnabled(True)

    def load_data(self):
        """Loads data from the selected Excel file into a pandas DataFrame."""
        try:
            file = self.file_path.text()
            if not file:
                QMessageBox.critical(self, "Error", "Please select an Excel file first.")
                return

            self.df = pd.read_excel(file)
            self.columns = self.df.columns.tolist()

            # Identify numerical columns for Y-axis selection
            self.numerical_columns = [col for col in self.columns if pd.api.types.is_numeric_dtype(self.df[col])]

            self.x_combo.clear()
            self.x_combo.addItem("Select Column")
            self.x_combo.addItems(self.columns)
            self.x_combo.setEnabled(True)

            self.y_list_widget.clear()
            self.y_list_widget.addItems(self.numerical_columns) # Populate with numerical columns
            self.y_list_widget.setEnabled(True)

            self.generate_button.setEnabled(True)
            QMessageBox.information(self, "Data Loaded", "Excel data loaded successfully.")

            self._update_ui_for_chart_type() # Update UI based on initial chart type selection

        except FileNotFoundError:
            QMessageBox.critical(self, "Error", "Excel file not found.")
            self._reset_ui_after_error()
        except Exception as e:
            QMessageBox.critical(self, "Error", f"Error loading data: {e}")
            self._reset_ui_after_error()

    def _reset_ui_after_error(self):
        """Resets UI elements to initial disabled state after an error."""
        self.load_button.setEnabled(False)
        self.generate_button.setEnabled(False)
        self.x_combo.clear()
        self.y_list_widget.clear()
        self.x_combo.addItem("Select Column")
        self.y_list_widget.setEnabled(False)
        self.x_combo.setEnabled(False)
        self.df = None
        self.columns = []
        self.numerical_columns = []
        self.intercept_display.clear() # Clear display on error

    def _update_ui_for_chart_type(self):
        """Dynamically updates UI elements based on the selected chart type."""
        chart_type = self.chart_combo.currentText()
        self.intercept_display.clear() # Clear intercept display when chart type changes

        if chart_type == "Langley Plot":
            self.x_combo.setDisabled(True)
            # Check if 'Relative_Air_Mass' exists and set it as current text
            if 'Relative_Air_Mass' in self.columns:
                self.x_combo.setCurrentText('Relative_Air_Mass')
            else:
                self.x_combo.setCurrentText("N/A (Column Missing)")
                QMessageBox.warning(self, "Warning", "Required 'Relative_Air_Mass' column for Langley Plot not found. Please ensure your Excel file is from the solar data processor.")

            # Filter Y-axis to show only 'ln_XXXXnm' columns
            self.y_list_widget.clear()
            langley_y_cols = [col for col in self.numerical_columns if col.startswith('ln_') and col.endswith('nm')]
            if langley_y_cols:
                self.y_list_widget.addItems(langley_y_cols)
                self.y_list_widget.setEnabled(True)
            else:
                self.y_list_widget.setDisabled(True)
                QMessageBox.warning(self, "Warning", "No 'ln_XXXXnm' columns found for Langley Plot. Please ensure your Excel file is from the solar data processor.")

        else: # For other chart types
            self.x_combo.setEnabled(True)
            self.x_combo.clear()
            self.x_combo.addItem("Select Column")
            if self.columns:
                self.x_combo.addItems(self.columns)
                self.x_combo.setEnabled(True)
            else:
                self.x_combo.setDisabled(True)

            self.y_list_widget.clear()
            if self.numerical_columns:
                self.y_list_widget.addItems(self.numerical_columns)
                self.y_list_widget.setEnabled(True)
            else:
                self.y_list_widget.setDisabled(True)


    def generate_chart(self):
        """Generates and displays the selected chart type."""
        x_col = self.x_combo.currentText()
        selected_y_items = self.y_list_widget.selectedItems()
        y_cols = [item.text() for item in selected_y_items]
        chart_type = self.chart_combo.currentText()
        title = self.title_entry.text()

        if not y_cols:
            QMessageBox.warning(self, "Warning", "Please select at least one Y-axis column.")
            return

        if self.df is None:
            QMessageBox.critical(self, "Error", "No data loaded. Please select and load an Excel file.")
            return

        # Clear previous plot and intercept display
        if self.chart_canvas:
            self.chart_layout.removeWidget(self.chart_canvas)
            self.chart_canvas.deleteLater()
            self.chart_canvas = None
        if self.toolbar:
            self.chart_layout.removeWidget(self.toolbar)
            self.toolbar.deleteLater()
            self.toolbar = None
        self.intercept_display.clear() # Clear the text display

        # Create figure and axes with default Matplotlib styling
        fig, ax = plt.subplots(figsize=(8, 6))

        try:
            if chart_type == "Langley Plot":
                if 'Relative_Air_Mass' not in self.df.columns:
                    QMessageBox.critical(self, "Error", "Column 'Relative_Air_Mass' not found for Langley Plot.")
                    return
                x_col_langley = 'Relative_Air_Mass' # Fixed X-axis for Langley
                
                if not y_cols:
                    QMessageBox.warning(self, "Warning", "Please select at least one 'ln_XXXXnm' column for Langley Plot.")
                    return

                intercept_info_list = [] # List to store intercept and equation strings

                for i, y_col in enumerate(y_cols):
                    if not y_col.startswith('ln_') or not y_col.endswith('nm'):
                        QMessageBox.warning(self, "Warning", f"Column '{y_col}' is not a typical 'ln_XXXXnm' column for Langley Plot. Plotting anyway.")
                    
                    # Drop rows with NaN in either x or y for regression
                    plot_df = self.df[[x_col_langley, y_col]].dropna()
                    if plot_df.empty:
                        QMessageBox.warning(self, "Warning", f"No valid data points for {y_col} vs {x_col_langley}. Skipping plot for this pair.")
                        continue

                    # Perform linear regression to get slope and intercept
                    slope, intercept, r_value, p_value, std_err = linregress(plot_df[x_col_langley], plot_df[y_col])

                    # Plot scatter points
                    # Use a unique color for each line, and pass it to the scatter plot
                    color = f'C{i}' # Matplotlib's default color cycle
                    ax.plot(plot_df[x_col_langley], plot_df[y_col], 'o', label=f'{y_col} (Data)', color=color)

                    # Extend the regression line to x=0 and slightly beyond max X for clarity
                    x_min_plot = 0 # Start from 0 to ensure intersection with Y-axis
                    x_max_plot = plot_df[x_col_langley].max() * 1.05 # Extend slightly beyond max x
                    x_line = pd.Series([x_min_plot, x_max_plot])
                    y_line = slope * x_line + intercept
                    ax.plot(x_line, y_line, '--', label=f'{y_col} (Regression)', color=color) # Match color to scatter

                    # Convert wavelength from column name (e.g., 'ln_500nm' -> '500nm')
                    wavelength_label = y_col.replace('ln_', '')

                    # Store the intercept and equation info for display outside the plot
                    intercept_info_list.append(
                        f'**[{wavelength_label}]**\n'
                        f'Intercept: {intercept:.4f}\n'
                        f'Equation: y = {slope:.4f}x + {intercept:.4f}'
                    )
                
                # Ensure the y-axis includes the intercept at x=0
                # Take the minimum of current y-limits and all calculated intercepts
                # This makes sure the plot extends down to show all intercepts
                all_intercepts = [linregress(self.df['Relative_Air_Mass'].dropna(), self.df[yc].dropna())[1] for yc in y_cols if yc in self.df.columns and not self.df[[x_col_langley, yc]].dropna().empty]
                current_y_min, current_y_max = ax.get_ylim()
                if all_intercepts: # Only adjust if intercepts were actually calculated
                    min_overall_y = min(current_y_min, min(all_intercepts))
                    ax.set_ylim(bottom=min_overall_y)

                # Shift the y-axis to zero of x-axis
                ax.spines['left'].set_position('zero')
                ax.spines['right'].set_color('none') # Hide right spine for cleaner look
                ax.spines['top'].set_color('none')   # Hide top spine for cleaner look


                ax.set_xlabel("Relative Air Mass")
                ax.set_ylabel("Natural Logarithm of Average Value")
                if not title:
                    ax.set_title("Langley Plot")
                else:
                    ax.set_title(title)
                ax.legend(loc='upper right') # Ensure legend is on upper right

                # Display all intercept info in the QTextEdit widget
                self.intercept_display.setHtml("<br><br>".join(intercept_info_list)) # Use HTML for bolding and line breaks


            elif chart_type in ["line", "scatter"]:
                if x_col == "Select Column":
                    QMessageBox.warning(self, "Warning", "Please select an X-axis column.")
                    return
                if x_col not in self.df.columns or not pd.api.types.is_numeric_dtype(self.df[x_col]):
                    QMessageBox.critical(self, "Error", f"X-axis column '{x_col}' not found or is not numerical.")
                    return

                for y_col in y_cols:
                    if y_col not in self.df.columns or not pd.api.types.is_numeric_dtype(self.df[y_col]):
                        QMessageBox.critical(self, "Error", f"Y-axis column '{y_col}' not found or is not numerical. Skipping this column.")
                        continue
                    
                    if chart_type == "line":
                        sns.lineplot(x=x_col, y=y_col, data=self.df, ax=ax, label=y_col)
                    elif chart_type == "scatter":
                        sns.scatterplot(x=x_col, y=y_col, data=self.df, ax=ax, label=y_col)
                
                ax.set_xlabel(x_col)
                ax.set_ylabel("Value")
                if not title:
                    ax.set_title(f"{chart_type.capitalize()} Plot")
                else:
                    ax.set_title(title)
                ax.legend(loc='upper right') # Moved legend to upper right for consistency


            elif chart_type in ["bar", "hist", "box", "violin"]:
                if len(y_cols) > 1:
                    QMessageBox.warning(self, "Warning", f"'{chart_type}' chart type typically supports only one Y-axis. Using the first selected column: {y_cols[0]}.")
                y_col = y_cols[0] # Use only the first selected Y-column for these types

                if y_col not in self.df.columns or not pd.api.types.is_numeric_dtype(self.df[y_col]):
                    QMessageBox.critical(self, "Error", f"Y-axis column '{y_col}' not found or is not numerical.")
                    return

                if chart_type == "bar":
                    if x_col == "Select Column":
                        QMessageBox.warning(self, "Warning", "Please select an X-axis column for bar chart.")
                        return
                    if x_col not in self.df.columns:
                            QMessageBox.critical(self, "Error", f"X-axis column '{x_col}' not found.")
                            return
                    sns.barplot(x=x_col, y=y_col, data=self.df, ax=ax)
                    ax.set_xlabel(x_col)
                    ax.set_ylabel(y_col)
                    if not title:
                        ax.set_title(f"Bar Plot of {y_col} vs {x_col}")
                    else:
                        ax.set_title(title)

                elif chart_type == "hist":
                    sns.histplot(self.df[y_col], kde=True, ax=ax)
                    ax.set_xlabel(y_col)
                    ax.set_ylabel("Frequency")
                    if not title:
                        ax.set_title(f"Histogram of {y_col}")
                    else:
                        ax.set_title(title)

                elif chart_type == "box":
                    sns.boxplot(y=self.df[y_col], ax=ax)
                    ax.set_ylabel(y_col)
                    if not title:
                        ax.set_title(f"Box Plot of {y_col}")
                    else:
                        ax.set_title(title)

                elif chart_type == "violin":
                    sns.violinplot(y=self.df[y_col], ax=ax)
                    ax.set_ylabel(y_col)
                    if not title:
                        ax.set_title(f"Violin Plot of {y_col}")
                    else:
                        ax.set_title(title)
            else:
                QMessageBox.critical(self, "Error", f"Chart type '{chart_type}' is not supported.")
                return

            # Apply consistent styling to the plot for better visibility with dark theme but default plot elements
            ax.tick_params(axis='x', colors='black')
            ax.tick_params(axis='y', colors='black')
            ax.spines['bottom'].set_color('black')
            ax.spines['top'].set_color('black')
            ax.spines['left'].set_color('black')
            ax.spines['right'].set_color('black')
            ax.yaxis.label.set_color('black')
            ax.xaxis.label.set_color('black')
            ax.title.set_color('black')
            ax.set_facecolor('white') # Explicitly set plot background to white for contrast
            ax.tick_params(axis='x', colors='black')
            ax.tick_params(axis='y', colors='black')
            ax.title.set_color('black')
            ax.xaxis.label.set_color('black')
            ax.yaxis.label.set_color('black')
            ax.spines['bottom'].set_color('black')
            ax.spines['left'].set_color('black')
            ax.spines['right'].set_color('black')
            ax.spines['top'].set_color('black')
            ax.grid(True, color='gray', linestyle=':', linewidth=0.5) # Add grid for readability
            
            # For legend text color, iterate and set
            legend = ax.legend()
            if legend:
                for text in legend.get_texts():
                    text.set_color('black')

            # Embed the matplotlib chart in the PyQt5 window
            self.chart_canvas = FigureCanvas(fig)
            self.toolbar = NavigationToolbar(self.chart_canvas, self)
            self.chart_layout.addWidget(self.toolbar)
            self.chart_layout.addWidget(self.chart_canvas)
            self.chart_canvas.draw()

        except KeyError as ke:
            QMessageBox.critical(self, "Error", f"Selected column not found in the data: {ke}")
        except Exception as e:
            QMessageBox.critical(self, "Error", f"Error generating chart: {e}")
        finally:
            plt.close(fig) # Close the figure to free up memory


if __name__ == '__main__':
    app = QApplication(sys.argv) # Use sys.argv for proper QApplication initialization
    window = ExcelChartGenerator()
    window.show()
    sys.exit(app.exec_()) # Use sys.exit for clean exit
