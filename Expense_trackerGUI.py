from tkinter import filedialog
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
from matplotlib.figure import Figure
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
import tkinter as tk
from tkinter import ttk, messagebox
import sqlite3
from pathlib import Path
from datetime import date
from decimal import Decimal, InvalidOperation

DB_FILE = Path(__file__).with_name("expenses.db")

CATEGORIES = [
    "Food", "Travel", "Shopping", "Bills",
    "Education", "Health", "Other"
]

def safe_excel_text(value):
    """Prevent user-entered text from becoming Excel formulas."""
    text = str(value or "")
    if text.lstrip().startswith(("=", "+", "-", "@")):
        return "'" + text
    return text

class ExpenseTracker:
    def __init__(self, root):
        self.root = root
        self.root.title("Personal Expense Tracker")
        self.root.geometry("1050x650")
        self.root.minsize(780, 500)

        self.conn = sqlite3.connect(DB_FILE)
        self.create_database()
        self.create_budget_table()

        self.date_var = tk.StringVar(value=date.today().isoformat())
        self.category_var = tk.StringVar(value="Food")
        self.amount_var = tk.StringVar()
        self.description_var = tk.StringVar()
        self.search_var = tk.StringVar()
        self.total_var = tk.StringVar(value="Total: Rs.0.00")

        self.create_widgets()
        self.view_expenses()

        self.root.protocol("WM_DELETE_WINDOW", self.close_app)

    # Create SQLite table
    def create_database(self):
        self.conn.execute("""
            CREATE TABLE IF NOT EXISTS expenses (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                expense_date TEXT NOT NULL,
                category TEXT NOT NULL,
                amount REAL NOT NULL,
                description TEXT
            )
        """)
        self.conn.commit()

    # Create monthly budget table
    def create_budget_table(self):
        with self.conn:
            self.conn.execute("""
                CREATE TABLE IF NOT EXISTS monthly_budgets (
                    month TEXT PRIMARY KEY,
                    budget REAL NOT NULL CHECK(budget > 0)
                )
            """)

    # Create graphical interface
    def create_widgets(self):
        heading = ttk.Label(
            self.root,
            text="PERSONAL EXPENSE TRACKER",
            font=("Arial", 22, "bold")
        )
        heading.pack(pady=15)

        form = ttk.LabelFrame(
            self.root,
            text="Expense Details",
            padding=15
        )
        form.pack(fill="x", padx=20, pady=10)

        # Date
        ttk.Label(
            form, text="Date (YYYY-MM-DD)"
        ).grid(row=0, column=0, padx=8, pady=8)

        ttk.Entry(
            form,
            textvariable=self.date_var,
            width=20
        ).grid(row=0, column=1, padx=8, pady=8)

        # Category
        ttk.Label(
            form, text="Category"
        ).grid(row=0, column=2, padx=8, pady=8)

        ttk.Combobox(
            form,
            textvariable=self.category_var,
            values=CATEGORIES,
            state="readonly",
            width=18
        ).grid(row=0, column=3, padx=8, pady=8)

        # Amount
        ttk.Label(
            form, text="Amount (INR)"
        ).grid(row=1, column=0, padx=8, pady=8)

        ttk.Entry(
            form,
            textvariable=self.amount_var,
            width=20
        ).grid(row=1, column=1, padx=8, pady=8)

        # Description
        ttk.Label(
            form, text="Description"
        ).grid(row=1, column=2, padx=8, pady=8)

        ttk.Entry(
            form,
            textvariable=self.description_var,
            width=22
        ).grid(row=1, column=3, padx=8, pady=8)

        # Action buttons
        actions = ttk.Frame(self.root)
        actions.pack(pady=10)

        buttons = [
            ("Add Expense", self.add_expense),
            ("Update", self.update_expense),
            ("Delete", self.delete_expense),
            ("Clear", self.clear_fields),
            ("View All", self.view_expenses),
            ("Monthly Report", self.monthly_report),
            ("Monthly Budget", self.monthly_budget),
            ("Expense Charts", self.category_charts),
            ("Export Excel", self.export_to_excel)
        ]

        for index, (label, command) in enumerate(buttons):
            ttk.Button(
                actions,
                text=label,
                command=command
            ).grid(
                row=index // 3,
                column=index % 3,
                padx=8,
                pady=5
            )

        # Search section
        search_frame = ttk.Frame(self.root)
        search_frame.pack(fill="x", padx=20, pady=10)

        ttk.Label(
            search_frame,
            text="Search:"
        ).pack(side="left", padx=5)

        ttk.Entry(
            search_frame,
            textvariable=self.search_var,
            width=35
        ).pack(side="left", padx=5)

        ttk.Button(
            search_frame,
            text="Search",
            command=self.search_expenses
        ).pack(side="left", padx=5)

        ttk.Button(
            search_frame,
            text="Clear Search",
            command=self.clear_search
        ).pack(side="left", padx=5)

        # Expense table
        table_frame = ttk.Frame(self.root)
        table_frame.pack(
            fill="both",
            expand=True,
            padx=20,
            pady=10
        )

        columns = (
            "ID", "Date", "Category",
            "Amount", "Description"
        )

        self.tree = ttk.Treeview(
            table_frame,
            columns=columns,
            show="headings",
            selectmode="browse"
        )

        widths = {
            "ID": 60,
            "Date": 130,
            "Category": 150,
            "Amount": 130,
            "Description": 300
        }

        for column in columns:
            self.tree.heading(column, text=column)
            self.tree.column(
                column,
                width=widths[column],
                anchor="center"
            )

        scrollbar = ttk.Scrollbar(
            table_frame,
            orient="vertical",
            command=self.tree.yview
        )

        self.tree.configure(
            yscrollcommand=scrollbar.set
        )

        self.tree.pack(
            side="left",
            fill="both",
            expand=True
        )

        scrollbar.pack(side="right", fill="y")

        self.tree.bind(
            "<<TreeviewSelect>>",
            self.select_expense
        )

        # Total amount
        ttk.Label(
            self.root,
            textvariable=self.total_var,
            font=("Arial", 16, "bold")
        ).pack(pady=12)

    # Validate expense details
    def get_data(self):
        expense_date = self.date_var.get().strip()
        category = self.category_var.get()
        description = self.description_var.get().strip()

        try:
            parsed_date = date.fromisoformat(expense_date)

            if parsed_date.isoformat() != expense_date:
                raise ValueError

        except ValueError:
            messagebox.showerror(
                "Invalid Date",
                "Enter date in YYYY-MM-DD format."
            )
            return None

        try:
            amount = Decimal(self.amount_var.get().strip())

            if not amount.is_finite() or amount <= 0:
                raise ValueError

            amount = amount.quantize(Decimal("0.01"))

            if amount <= 0:
                raise ValueError

            if amount > Decimal("999999999999.99"):
                raise ValueError

        except (InvalidOperation, ValueError):
            messagebox.showerror(
                "Invalid Amount",
                "Enter a positive amount, for example 150.50."
            )
            return None

        return (
            expense_date,
            category,
            float(amount),
            description
        )

    # Add expense
    def add_expense(self):
        data = self.get_data()

        if data is None:
            return

        try:
            with self.conn:
                self.conn.execute("""
                    INSERT INTO expenses
                    (expense_date, category, amount, description)
                    VALUES (?, ?, ?, ?)
                """, data)

        except sqlite3.Error as error:
            messagebox.showerror("Database Error", str(error))
            return

        self.clear_fields()
        self.view_expenses()

        messagebox.showinfo(
            "Success",
            "Expense added successfully!"
        )

        # Automatically check the budget
        self.check_budget_alert(data[0])

    # View all expenses
    def view_expenses(self):
        self.search_var.set("")
        self.load_expenses()

    # Load expenses into table
    def load_expenses(self, keyword=""):
        self.tree.delete(*self.tree.get_children())

        if keyword:
            rows = self.conn.execute("""
                SELECT id, expense_date, category,
                       amount, description
                FROM expenses
                WHERE category LIKE ? COLLATE NOCASE
                   OR description LIKE ? COLLATE NOCASE
                ORDER BY expense_date DESC, id DESC
            """, (f"%{keyword}%", f"%{keyword}%")).fetchall()

        else:
            rows = self.conn.execute("""
                SELECT id, expense_date, category,
                       amount, description
                FROM expenses
                ORDER BY expense_date DESC, id DESC
            """).fetchall()

        for row in rows:
            self.tree.insert(
                "",
                "end",
                iid=str(row[0]),
                values=(
                    row[0],
                    row[1],
                    row[2],
                    f"{row[3]:.2f}",
                    row[4] or ""
                )
            )

        # Display total for visible records
        total = sum(
            (Decimal(str(row[3])) for row in rows),
            Decimal("0")
        )

        self.total_var.set(
            f"Total ({len(rows)} expenses): Rs.{total:.2f}"
        )

    # Search expenses
    def search_expenses(self):
        keyword = self.search_var.get().strip()
        self.load_expenses(keyword)

    def clear_search(self):
        self.search_var.set("")
        self.load_expenses()

    # Load selected expense into form
    def select_expense(self, event=None):
        selected = self.tree.selection()

        if not selected:
            return

        values = self.tree.item(
            selected[0], "values"
        )

        self.date_var.set(values[1])
        self.category_var.set(values[2])
        self.amount_var.set(values[3])
        self.description_var.set(values[4])

    # Get selected expense ID
    def selected_id(self):
        selected = self.tree.selection()

        if not selected:
            messagebox.showwarning(
                "Select Expense",
                "Please select an expense first!"
            )
            return None

        return int(selected[0])

    # Update expense
    def update_expense(self):
        expense_id = self.selected_id()

        if expense_id is None:
            return

        data = self.get_data()

        if data is None:
            return

        try:
            with self.conn:
                self.conn.execute("""
                    UPDATE expenses
                    SET expense_date = ?,
                        category = ?,
                        amount = ?,
                        description = ?
                    WHERE id = ?
                """, (*data, expense_id))

        except sqlite3.Error as error:
            messagebox.showerror("Database Error", str(error))
            return

        self.clear_fields()
        self.view_expenses()

        messagebox.showinfo(
            "Success",
            "Expense updated successfully!"
        )

        # Check the updated expense month
        self.check_budget_alert(data[0])

    # Delete expense
    def delete_expense(self):
        expense_id = self.selected_id()

        if expense_id is None:
            return

        confirm = messagebox.askyesno(
            "Confirm Delete",
            "Are you sure you want to delete this expense?"
        )

        if not confirm:
            return

        try:
            with self.conn:
                self.conn.execute(
                    "DELETE FROM expenses WHERE id = ?",
                    (expense_id,)
                )

        except sqlite3.Error as error:
            messagebox.showerror("Database Error", str(error))
            return

        self.clear_fields()
        self.view_expenses()

        messagebox.showinfo(
            "Deleted",
            "Expense deleted successfully!"
        )

    # Clear input fields
    def clear_fields(self):
        self.tree.selection_remove(
            self.tree.selection()
        )

        self.date_var.set(date.today().isoformat())
        self.category_var.set("Food")
        self.amount_var.set("")
        self.description_var.set("")

    # Display monthly expense report
    def monthly_report(self):
        window = tk.Toplevel(self.root)
        window.title("Monthly Expense Report")
        window.geometry("650x520")

        current_date = date.today()

        month_var = tk.StringVar(
            value=f"{current_date.month:02d}"
        )
        year_var = tk.StringVar(
            value=str(current_date.year)
        )

        # Report heading
        ttk.Label(
            window,
            text="MONTHLY EXPENSE REPORT",
            font=("Arial", 18, "bold")
        ).pack(pady=15)

        # Month and year selection
        filter_frame = ttk.Frame(window)
        filter_frame.pack(pady=10)

        ttk.Label(
            filter_frame,
            text="Month:"
        ).pack(side="left", padx=5)

        month_box = ttk.Combobox(
            filter_frame,
            textvariable=month_var,
            values=[
                f"{month:02d}" for month in range(1, 13)
            ],
            state="readonly",
            width=8
        )
        month_box.pack(side="left", padx=5)

        ttk.Label(
            filter_frame,
            text="Year:"
        ).pack(side="left", padx=5)

        year_entry = ttk.Entry(
            filter_frame,
            textvariable=year_var,
            width=10
        )
        year_entry.pack(side="left", padx=5)

        # Monthly summary
        summary_var = tk.StringVar(
            value="Select a month to view expenses"
        )

        ttk.Label(
            window,
            textvariable=summary_var,
            font=("Arial", 12, "bold")
        ).pack(pady=12)

        # Category report table
        columns = ("Category", "Transactions", "Total")

        report_tree = ttk.Treeview(
            window,
            columns=columns,
            show="headings",
            height=10
        )

        for column in columns:
            report_tree.heading(column, text=column)
            report_tree.column(
                column,
                width=180,
                anchor="center"
            )

        report_tree.pack(
            fill="both",
            expand=True,
            padx=20,
            pady=10
        )

        # Generate monthly report
        def generate_report():
            month = month_var.get().strip()
            year = year_var.get().strip()

            if (
                not year.isdigit()
                or not 1 <= int(year) <= 9999
                or month not in [
                    f"{m:02d}" for m in range(1, 13)
                ]
            ):
                messagebox.showerror(
                    "Invalid Date",
                    "Enter a valid year and month.",
                    parent=window
                )
                return

            selected_month = f"{int(year):04d}-{month}"

            rows = self.conn.execute("""
                SELECT
                    category,
                    COUNT(*) AS transactions,
                    SUM(amount) AS total
                FROM expenses
                WHERE substr(expense_date, 1, 7) = ?
                GROUP BY category
                ORDER BY total DESC
            """, (selected_month,)).fetchall()

            report_tree.delete(
                *report_tree.get_children()
            )

            total_amount = Decimal("0")
            total_transactions = 0

            for category, count, amount in rows:
                total_amount += Decimal(str(amount))
                total_transactions += count

                report_tree.insert(
                    "",
                    "end",
                    values=(
                        category,
                        count,
                        f"Rs.{amount:.2f}"
                    )
                )

            summary_var.set(
                f"Month: {selected_month}  |  "
                f"Transactions: {total_transactions}  |  "
                f"Total: Rs.{total_amount:.2f}"
            )

            if not rows:
                messagebox.showinfo(
                    "No Expenses",
                    "No expenses found for this month.",
                    parent=window
                )

        ttk.Button(
            filter_frame,
            text="Generate Report",
            command=generate_report
        ).pack(side="left", padx=10)

        # Show current month's report immediately
        generate_report()

    # Monthly budget tracking window
    def monthly_budget(self):
        window = tk.Toplevel(self.root)
        window.title("Monthly Budget Tracker")
        window.geometry("550x430")
        window.resizable(False, False)

        today = date.today()

        month_var = tk.StringVar(
            value=today.strftime("%Y-%m")
        )
        budget_var = tk.StringVar()

        summary_var = tk.StringVar(
            value="Select a month to view your budget."
        )
        status_var = tk.StringVar()

        ttk.Label(
            window,
            text="MONTHLY BUDGET TRACKER",
            font=("Arial", 18, "bold")
        ).pack(pady=20)

        form = ttk.Frame(window)
        form.pack(pady=10)

        ttk.Label(
            form,
            text="Month (YYYY-MM):"
        ).grid(row=0, column=0, padx=10, pady=10)

        ttk.Entry(
            form,
            textvariable=month_var,
            width=20
        ).grid(row=0, column=1, padx=10)

        ttk.Label(
            form,
            text="Monthly Budget (Rs.):"
        ).grid(row=1, column=0, padx=10, pady=10)

        ttk.Entry(
            form,
            textvariable=budget_var,
            width=20
        ).grid(row=1, column=1, padx=10)

        # Validate selected month
        def get_month():
            value = month_var.get().strip()

            try:
                parsed = date.fromisoformat(value + "-01")

                if parsed.strftime("%Y-%m") != value:
                    raise ValueError

                return value

            except ValueError:
                messagebox.showerror(
                    "Invalid Month",
                    "Use YYYY-MM format.",
                    parent=window
                )
                return None

        # Calculate monthly spending
        def get_spending(month):
            row = self.conn.execute("""
                SELECT COALESCE(SUM(amount), 0)
                FROM expenses
                WHERE substr(expense_date, 1, 7) = ?
            """, (month,)).fetchone()

            return Decimal(str(row[0]))

        # Display budget report
        def show_budget():
            month = get_month()

            if month is None:
                return

            row = self.conn.execute("""
                SELECT budget
                FROM monthly_budgets
                WHERE month = ?
            """, (month,)).fetchone()

            if row is None:
                budget_var.set("")
                summary_var.set(
                    f"No budget set for {month}."
                )
                status_var.set(
                    "Set a budget to start tracking."
                )
                progress["value"] = 0
                return

            budget = Decimal(str(row[0]))
            spent = get_spending(month)

            remaining = budget - spent
            percentage = spent / budget * 100

            budget_var.set(f"{budget:.2f}")

            summary_var.set(
                f"Budget: Rs.{budget:.2f}\n"
                f"Spent: Rs.{spent:.2f}\n"
                f"Remaining: Rs.{remaining:.2f}\n"
                f"Used: {percentage:.1f}%"
            )

            progress["value"] = min(
                float(percentage), 100
            )

            if spent > budget:
                status_var.set(
                    "OVER BUDGET!"
                )
                messagebox.showwarning(
                    "Overspending Alert",
                    f"You exceeded your {month} budget "
                    f"by Rs.{spent - budget:.2f}!",
                    parent=window
                )

            elif percentage >= 80:
                status_var.set(
                    "WARNING: 80% or more of budget used!"
                )
                messagebox.showwarning(
                    "Budget Warning",
                    "You have used at least 80% "
                    "of your monthly budget.",
                    parent=window
                )

            else:
                status_var.set(
                    "Within Budget"
                )

        # Save monthly budget
        def save_budget():
            month = get_month()

            if month is None:
                return

            try:
                budget = Decimal(
                    budget_var.get().strip()
                )

                if (
                    not budget.is_finite()
                    or budget <= 0
                    or budget > Decimal("999999999999.99")
                ):
                    raise ValueError

                budget = budget.quantize(
                    Decimal("0.01")
                )

                if budget <= 0:
                    raise ValueError

            except (InvalidOperation, ValueError):
                messagebox.showerror(
                    "Invalid Budget",
                    "Enter a positive budget amount.",
                    parent=window
                )
                return

            try:
                with self.conn:
                    self.conn.execute("""
                        INSERT INTO monthly_budgets
                        (month, budget)
                        VALUES (?, ?)
                        ON CONFLICT(month)
                        DO UPDATE SET budget = excluded.budget
                    """, (month, float(budget)))

            except sqlite3.Error as error:
                messagebox.showerror(
                    "Database Error",
                    str(error),
                    parent=window
                )
                return

            show_budget()

        ttk.Button(
            window,
            text="Save Budget",
            command=save_budget
        ).pack(pady=8)

        ttk.Button(
            window,
            text="View Budget",
            command=show_budget
        ).pack(pady=5)

        progress = ttk.Progressbar(
            window,
            orient="horizontal",
            length=380,
            mode="determinate",
            maximum=100
        )
        progress.pack(pady=15)

        ttk.Label(
            window,
            textvariable=summary_var,
            font=("Arial", 11),
            justify="center"
        ).pack(pady=5)

        ttk.Label(
            window,
            textvariable=status_var,
            font=("Arial", 12, "bold")
        ).pack(pady=10)

        # Load current month's budget
        show_budget()

    # Automatically check budget after saving an expense
    def check_budget_alert(self, expense_date):
        month = expense_date[:7]

        # Find the budget for the expense month
        row = self.conn.execute("""
            SELECT budget
            FROM monthly_budgets
            WHERE month = ?
        """, (month,)).fetchone()

        # No budget set for this month
        if row is None:
            return

        budget = Decimal(str(row[0]))

        if budget <= 0:
            return

        # Calculate total spending for the month
        result = self.conn.execute("""
            SELECT COALESCE(SUM(amount), 0)
            FROM expenses
            WHERE substr(expense_date, 1, 7) = ?
        """, (month,)).fetchone()

        spent = Decimal(str(result[0]))
        percentage = spent / budget * 100

        # Overspending alert
        if spent > budget:
            exceeded = spent - budget

            messagebox.showwarning(
                "Overspending Alert",
                f"Budget exceeded for {month}!\n\n"
                f"Monthly Budget: Rs.{budget:.2f}\n"
                f"Total Spending: Rs.{spent:.2f}\n"
                f"Exceeded By: Rs.{exceeded:.2f}\n"
                f"Budget Used: {percentage:.1f}%"
            )

        # Budget warning
        elif percentage >= 80:
            remaining = budget - spent

            messagebox.showwarning(
                "Budget Warning",
                f"You have used {percentage:.1f}% "
                f"of your budget for {month}.\n\n"
                f"Monthly Budget: Rs.{budget:.2f}\n"
                f"Total Spending: Rs.{spent:.2f}\n"
                f"Remaining: Rs.{remaining:.2f}"
            )

    # Display category-wise expense charts
    def category_charts(self):
        window = tk.Toplevel(self.root)
        window.title("Category-wise Expense Charts")
        window.geometry("950x650")
        window.minsize(700, 500)

        month_var = tk.StringVar(
            value=date.today().strftime("%Y-%m")
        )

        # Heading
        ttk.Label(
            window,
            text="CATEGORY-WISE EXPENSE ANALYSIS",
            font=("Arial", 18, "bold")
        ).pack(pady=12)

        # Month selection
        filter_frame = ttk.Frame(window)
        filter_frame.pack(pady=10)

        ttk.Label(
            filter_frame,
            text="Month (YYYY-MM):"
        ).pack(side="left", padx=5)

        ttk.Entry(
            filter_frame,
            textvariable=month_var,
            width=15
        ).pack(side="left", padx=5)

        # Chart area
        chart_frame = ttk.Frame(window)
        chart_frame.pack(
            fill="both",
            expand=True,
            padx=15,
            pady=10
        )

        figure = Figure(figsize=(10, 5), dpi=100)

        canvas = FigureCanvasTkAgg(
            figure,
            master=chart_frame
        )

        canvas.get_tk_widget().pack(
            fill="both",
            expand=True
        )

        summary_var = tk.StringVar()

        ttk.Label(
            window,
            textvariable=summary_var,
            font=("Arial", 12, "bold")
        ).pack(pady=8)

        # Generate charts
        def generate_charts():
            month = month_var.get().strip()

            try:
                parsed = date.fromisoformat(month + "-01")

                if parsed.strftime("%Y-%m") != month:
                    raise ValueError

            except ValueError:
                messagebox.showerror(
                    "Invalid Month",
                    "Enter a valid month in YYYY-MM format.",
                    parent=window
                )
                return

            try:
                rows = self.conn.execute("""
                    SELECT category, SUM(amount)
                    FROM expenses
                    WHERE substr(expense_date, 1, 7) = ?
                    GROUP BY category
                    ORDER BY SUM(amount) DESC
                """, (month,)).fetchall()

            except sqlite3.Error as error:
                messagebox.showerror(
                    "Database Error",
                    str(error),
                    parent=window
                )
                return

            figure.clear()

            # Exclude categories without positive spending
            rows = [
                (category, float(amount))
                for category, amount in rows
                if amount is not None and amount > 0
            ]

            if not rows:
                summary_var.set(
                    f"No expenses found for {month}."
                )
                canvas.draw()
                return

            categories = [row[0] for row in rows]
            amounts = [row[1] for row in rows]

            total = sum(amounts)

            # Pie chart
            ax1 = figure.add_subplot(121)

            ax1.pie(
                amounts,
                labels=categories,
                autopct="%1.1f%%",
                startangle=90
            )

            ax1.set_title("Expense Distribution")

            # Bar chart
            ax2 = figure.add_subplot(122)

            bars = ax2.bar(
                categories,
                amounts,
                color="steelblue"
            )

            ax2.set_title("Category-wise Spending")
            ax2.set_ylabel("Amount (INR)")
            ax2.tick_params(
                axis="x",
                labelrotation=45
            )

            for bar, amount in zip(bars, amounts):
                ax2.annotate(
                    f"{amount:.0f}",
                    (
                        bar.get_x() + bar.get_width() / 2,
                        bar.get_height()
                    ),
                    ha="center",
                    va="bottom",
                    fontsize=9
                )

            figure.tight_layout(pad=2.5)
            canvas.draw()

            summary_var.set(
                f"Month: {month} | "
                f"Total Spending: Rs.{total:.2f}"
            )

        # Save chart image
        def save_chart():
            from tkinter import filedialog

            if not figure.axes:
                messagebox.showwarning(
                    "No Chart",
                    "Generate a chart before saving.",
                    parent=window
                )
                return

            filename = filedialog.asksaveasfilename(
                parent=window,
                defaultextension=".png",
                filetypes=[
                    ("PNG Image", "*.png")
                ],
                initialfile="expense_chart.png"
            )

            if filename:
                try:
                    figure.savefig(
                        filename,
                        dpi=150,
                        bbox_inches="tight"
                    )
                    messagebox.showinfo(
                        "Saved",
                        "Chart saved successfully!",
                        parent=window
                    )
                except OSError as error:
                    messagebox.showerror(
                        "Save Error",
                        str(error),
                        parent=window
                    )

        ttk.Button(
            filter_frame,
            text="Generate Charts",
            command=generate_charts
        ).pack(side="left", padx=10)

        ttk.Button(
            filter_frame,
            text="Save Chart",
            command=save_chart
        ).pack(side="left", padx=5)

        # Display current month's charts
        generate_charts()
    
    # Export expenses and monthly reports to Excel
    def export_to_excel(self):
        window = tk.Toplevel(self.root)
        window.title("Export Expense Reports")
        window.geometry("430x230")
        window.resizable(False, False)

        month_var = tk.StringVar(
            value=date.today().strftime("%Y-%m")
        )

        ttk.Label(
            window,
            text="EXPORT EXPENSE REPORTS",
            font=("Arial", 16, "bold")
        ).pack(pady=15)

        form = ttk.Frame(window)
        form.pack(pady=10)

        ttk.Label(
            form,
            text="Report Month (YYYY-MM):"
        ).pack(side="left", padx=5)

        ttk.Entry(
            form,
            textvariable=month_var,
            width=12
        ).pack(side="left", padx=5)

        def create_excel():
            month = month_var.get().strip()

            # Validate month
            try:
                parsed = date.fromisoformat(month + "-01")

                if parsed.strftime("%Y-%m") != month:
                    raise ValueError

            except ValueError:
                messagebox.showerror(
                    "Invalid Month",
                    "Enter a valid month in YYYY-MM format.",
                    parent=window
                )
                return

            filename = filedialog.asksaveasfilename(
                parent=window,
                defaultextension=".xlsx",
                initialfile=f"Expense_Report_{month}.xlsx",
                filetypes=[("Excel Workbook", "*.xlsx")]
            )

            if not filename:
                return

            try:
                # Retrieve all expenses
                all_rows = self.conn.execute("""
                    SELECT id, expense_date, category,
                           amount, description
                    FROM expenses
                    ORDER BY expense_date DESC, id DESC
                """).fetchall()

                # Retrieve expenses for selected month
                monthly_rows = [
                    row for row in all_rows
                    if row[1].startswith(month)
                ]

                # Calculate category totals
                category_totals = {}

                for row in monthly_rows:
                    category = row[2]
                    amount = Decimal(str(row[3]))

                    if category not in category_totals:
                        category_totals[category] = {
                            "count": 0,
                            "total": Decimal("0")
                        }

                    category_totals[category]["count"] += 1
                    category_totals[category]["total"] += amount

                # Retrieve saved budget
                budget_row = self.conn.execute("""
                    SELECT budget
                    FROM monthly_budgets
                    WHERE month = ?
                """, (month,)).fetchone()

                budget = (
                    Decimal(str(budget_row[0]))
                    if budget_row else None
                )

                total_spent = sum(
                    (Decimal(str(row[3])) for row in monthly_rows),
                    Decimal("0")
                )

                # Create workbook
                wb = Workbook()

                # Sheet 1: All Expenses
                ws_all = wb.active
                ws_all.title = "All Expenses"

                headers = [
                    "ID", "Date", "Category",
                    "Amount (INR)", "Description"
                ]
                ws_all.append(headers)

                for row in all_rows:
                    ws_all.append([
                        row[0], row[1], row[2],
                        row[3], safe_excel_text(row[4])
                    ])

                # Sheet 2: Monthly Report
                ws_month = wb.create_sheet("Monthly Report")
                ws_month.append(headers)

                for row in monthly_rows:
                    ws_month.append([
                        row[0], row[1], row[2],
                        row[3], safe_excel_text(row[4])
                    ])

                # Sheet 3: Category Summary
                ws_category = wb.create_sheet("Category Summary")

                ws_category.append([
                    "Category", "Transactions", "Total (INR)"
                ])

                for category, values in sorted(
                    category_totals.items(),
                    key=lambda item: item[1]["total"],
                    reverse=True
                ):
                    ws_category.append([
                        safe_excel_text(category),
                        values["count"],
                        float(values["total"])
                    ])

                ws_category.append([
                    "TOTAL",
                    len(monthly_rows),
                    float(total_spent)
                ])

                # Sheet 4: Budget Summary
                ws_budget = wb.create_sheet("Budget Summary")

                ws_budget.append(["Metric", "Value"])
                ws_budget.append(["Month", month])
                ws_budget.append([
                    "Monthly Budget (INR)",
                    float(budget) if budget is not None else "Not set"
                ])
                ws_budget.append([
                    "Total Spending (INR)",
                    float(total_spent)
                ])
                ws_budget.append([
                    "Remaining Balance (INR)",
                    float(budget - total_spent)
                    if budget is not None else "Not set"
                ])
                ws_budget.append([
                    "Budget Used (%)",
                    float(total_spent / budget * 100)
                    if budget is not None and budget > 0
                    else "Not set"
                ])

                # Format worksheets
                for ws in wb.worksheets:
                    ws.freeze_panes = "A2"

                    for cell in ws[1]:
                        cell.font = Font(
                            bold=True,
                            color="FFFFFF"
                        )
                        cell.fill = PatternFill(
                            "solid",
                            fgColor="1F4E78"
                        )
                        cell.alignment = Alignment(
                            horizontal="center"
                        )

                    for column_cells in ws.columns:
                        max_length = max(
                            len(str(cell.value or ""))
                            for cell in column_cells
                        )

                        column_letter = get_column_letter(
                            column_cells[0].column
                        )

                        ws.column_dimensions[
                            column_letter
                        ].width = min(max_length + 3, 40)

                # Currency formatting
                for ws in (ws_all, ws_month):
                    for row in ws.iter_rows(
                        min_row=2, min_col=4, max_col=4
                    ):
                        row[0].number_format = '#,##0.00'

                for row in ws_category.iter_rows(
                    min_row=2, min_col=3, max_col=3
                ):
                    row[0].number_format = '#,##0.00'

                for row_number in (3, 4, 5):
                    ws_budget.cell(
                        row=row_number,
                        column=2
                    ).number_format = '#,##0.00'

                ws_budget["B6"].number_format = '0.00"%"'

                wb.save(filename)

            except (OSError, ValueError, sqlite3.Error) as error:
                messagebox.showerror(
                    "Export Error",
                    str(error),
                    parent=window
                )
                return

            messagebox.showinfo(
                "Export Complete",
                f"Excel report saved successfully!\n\n{filename}",
                parent=window
            )

        ttk.Button(
            window,
            text="Export to Excel",
            command=create_excel
        ).pack(pady=15)
    
    # Close application
    def close_app(self):
        self.conn.close()
        self.root.destroy()


if __name__ == "__main__":
    root = tk.Tk()
    app = ExpenseTracker(root)
    root.mainloop()
