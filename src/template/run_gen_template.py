from typing import Dict, Any
from pathlib import Path
import pandas as pd
import xlsxwriter

import src.template.config_template as cfg


class StyleManager:
    """
    Handles the creation and retrieval of xlsxwriter Format objects.
    Adheres to SRP: Only cares about how things look.
    """
    def __init__(self, workbook: xlsxwriter.Workbook):
        self.workbook = workbook
        self.styles = self._init_styles()

    def _init_styles(self) -> Dict[str, xlsxwriter.format.Format]:
        w = self.workbook
        font = cfg.FONTS["main"]
        line = cfg.COLORS["line"]
        line_dk = cfg.COLORS["line_dark"]

        # Base properties for common cells
        base = {'font_name': font, 'valign': 'vcenter', 'bottom': 1, 'border_color': line}
        
        return {
            'txt': w.add_format({**base, 'align': 'left'}),
            'num_gray': w.add_format({**base, 'num_format': '#,##0', 'font_color': line_dk, 'align': 'right'}),
            'num_real': w.add_format({**base, 'num_format': '#,##0', 'align': 'right'}),
            
            # Colored Diffs
            'diff_pos': w.add_format({**base, 'bold': True, 'num_format': '#,##0', 'font_color': cfg.COLORS["green"], 'align': 'right'}),
            'diff_neg': w.add_format({**base, 'bold': True, 'num_format': '#,##0', 'font_color': cfg.COLORS["red"], 'align': 'right'}),
            
            # Headers (Executive Summary)
            'th_left': w.add_format({'font_name': font, 'bold': True, 'bottom': 1, 'top': 1, 'border_color': line_dk, 'align': 'left', 'bg_color': cfg.COLORS["bg_header"]}),
            'th_right': w.add_format({'font_name': font, 'bold': True, 'bottom': 1, 'top': 1, 'border_color': line_dk, 'align': 'right', 'bg_color': cfg.COLORS["bg_header"]}),
            
            # Totals
            'total_label': w.add_format({'font_name': font, 'bold': True, 'top': 2, 'border_color': line_dk, 'align': 'left'}),
            'total_val': w.add_format({'font_name': font, 'bold': True, 'top': 2, 'border_color': line_dk, 'num_format': '$#,##0', 'align': 'right'}),
            
            # Grid / Transaction Table
            'grid_date': w.add_format({'font_name': font, 'num_format': 'dd-mm-yy', 'align': 'center', 'border': 1, 'border_color': line}),
            'grid_curr': w.add_format({'font_name': font, 'num_format': '#,##0.00', 'align': 'right', 'border': 1, 'border_color': line}),
            'grid_txt': w.add_format({'font_name': font, 'align': 'left', 'border': 1, 'border_color': line}),
            
            # Table Header
            'table_head': w.add_format({'font_name': font, 'bold': True, 'font_color': cfg.COLORS["header_text"], 'bg_color': cfg.COLORS["header_bg"], 'align': 'center', 'valign': 'vcenter'}),
            
            # Conditionals
            'cond_green': w.add_format({'font_color': cfg.COLORS["green"], 'bold': True, 'border': 1, 'border_color': line}),
            'cond_pending': w.add_format({'bg_color': cfg.COLORS["bg_pending"], 'border': 1, 'border_color': line}),
            'separator': w.add_format({'right': 1, 'right_color': line_dk})
        }

    def get(self, name: str) -> xlsxwriter.format.Format:
        return self.styles.get(name)


class FinanceTemplateGenerator:
    """
    Orchestrates the creation of the Finance Excel file.
    Combines Dataframes and Styles to produce the artifact.
    """
    def __init__(self, output_path: Path):
        self.output_path = output_path
        self.output_path.parent.mkdir(parents=True, exist_ok=True)
        
        self.writer = pd.ExcelWriter(self.output_path, engine='xlsxwriter')
        self.workbook = self.writer.book
        self.style_mgr = StyleManager(self.workbook)

    def _prepare_dataframes(self) -> Dict[str, pd.DataFrame]:
        """Encapsulates data preparation logic."""
        df_trans = pd.DataFrame(cfg.EXAMPLE_TRANS)
        df_config = pd.DataFrame(cfg.EXAMPLE_CONFIG)
        
        # Padding lists for dropdowns
        target_len = 100
        cats = cfg.CATEGORIES_LIST + [""] * (target_len - len(cfg.CATEGORIES_LIST))
        types = cfg.TX_TYPES + [""] * (target_len - len(cfg.TX_TYPES))
        df_lists = pd.DataFrame({"categories": cats, "types": types})
        
        return {"trans": df_trans, "acc_config": df_config, "lists": df_lists}

    def _setup_sheet_standard(self, df: pd.DataFrame, sheet_name: str, color: str) -> Any:
        """Helper to init standard data sheets."""
        df.to_excel(self.writer, sheet_name=sheet_name, index=False, startrow=1, header=False)
        ws = self.writer.sheets[sheet_name]
        ws.set_tab_color(color)
        ws.hide_gridlines(2)
        ws.freeze_panes(1, 0)
        ws.set_default_row(22)
        
        # write headers manually for styling
        for col_num, value in enumerate(df.columns.values):
            ws.write(0, col_num, value.upper().replace('_', ' '), self.style_mgr.get('table_head'))
            ws.set_column(col_num, col_num, 20)
        return ws

    def _build_executive_summary(self):
        ws = self.workbook.add_worksheet('Executive Summary')
        s = self.style_mgr
        
        ws.hide_gridlines(2)
        ws.set_zoom(90)
        ws.set_default_row(26)
        
        # Column sizing
        ws.set_column('A:A', 2)
        ws.set_column('B:B', 25)
        ws.set_column('C:E', 15)
        ws.set_column('F:F', 1, s.get('separator'))
        ws.set_column('G:G', 2)
        ws.set_column('H:H', 25)
        ws.set_column('I:K', 15)

        # Macros logic
        macros_expense = sorted(list(set([c.split(' ➞ ')[0] for c in cfg.CATEGORIES_LIST if "Income" not in c and "Savings" not in c])))
        macros_income = ["Income", "Savings"]

        headers = ["Category", "Budget", "Actual", "Diff"]
        row_start = 1

        # Header Render Helper
        def render_header(col_offset):
            for i, text in enumerate(headers):
                style = s.get('th_left') if i == 0 else s.get('th_right')
                ws.write(row_start, col_offset + i, text, style)

        render_header(1) # Expense Side
        render_header(7) # Income Side

        # --- Expense Section ---
        r = row_start + 1
        for macro in macros_expense:
            ws.write(r, 1, macro, s.get('txt'))
            ws.write(r, 2, 0, s.get('num_gray')) # Placeholder Budget
            formula = f"=SUMIFS('transactions'!$F:$F, 'transactions'!$D:$D, \"{macro}*\", 'transactions'!$C:$C, \"expense\")"
            ws.write_formula(r, 3, formula, s.get('num_real'))
            ws.write_formula(r, 4, f'=C{r+1}-D{r+1}', s.get('diff_pos'))
            r += 1
        
        # Expense Totals
        ws.write(r, 1, "TOTAL", s.get('total_label'))
        ws.write_formula(r, 2, f'=SUM(C{row_start+2}:C{r})', s.get('total_val'))
        ws.write_formula(r, 3, f'=SUM(D{row_start+2}:D{r})', s.get('total_val'))
        ws.write_formula(r, 4, f'=C{r+1}-D{r+1}', s.get('total_val'))

        # --- Income Section ---
        r_inc = row_start + 1
        for macro in macros_income:
            ws.write(r_inc, 7, macro, s.get('txt'))
            ws.write(r_inc, 8, 0, s.get('num_gray'))
            type_logic = "expense" if macro == "Savings" else "income"
            formula = f"=SUMIFS('transactions'!$F:$F, 'transactions'!$D:$D, \"{macro}*\", 'transactions'!$C:$C, \"{type_logic}\")"
            ws.write_formula(r_inc, 9, formula, s.get('num_real'))
            ws.write_formula(r_inc, 10, f'=J{r_inc+1}-I{r_inc+1}', s.get('diff_pos'))
            r_inc += 1
            
        # Income Totals
        ws.write(r_inc, 7, "TOTAL", s.get('total_label'))
        ws.write_formula(r_inc, 8, f'=SUM(I{row_start+2}:I{r_inc})', s.get('total_val'))
        ws.write_formula(r_inc, 9, f'=SUM(J{row_start+2}:J{r_inc})', s.get('total_val'))
        ws.write_formula(r_inc, 10, f'=J{r_inc+1}-I{r_inc+1}', s.get('total_val'))

    def _build_transaction_sheets(self, dfs: Dict[str, pd.DataFrame]):
        s = self.style_mgr
        
        # Transactions Sheet
        ws_trans = self._setup_sheet_standard(dfs['trans'], "transactions", cfg.COLORS["tab_trans"])
        ws_trans.set_column('A:B', 15, s.get('grid_date'))
        ws_trans.set_column('C:E', 15, s.get('grid_txt'))
        ws_trans.set_column('F:F', 15, s.get('grid_curr'))
        ws_trans.set_column('G:G', 40, s.get('grid_txt'))
        ws_trans.set_column('D:D', 30, s.get('grid_txt'))
        
        # Validations
        ws_trans.data_validation('C2:C5000', {'validate': 'list', 'source': '=tx_config!$B$2:$B$5'})
        ws_trans.data_validation('D2:D5000', {'validate': 'list', 'source': '=tx_config!$A$2:$A$100'})
        ws_trans.data_validation('E2:E5000', {'validate': 'list', 'source': '=accounts_config!$A$2:$A$50'})
        
        # Conditional Formats
        ws_trans.conditional_format('C2:C5000', {'type': 'text', 'criteria': 'containing', 'value': 'income', 'format': s.get('cond_green')})
        ws_trans.conditional_format('B2:B5000', {'type': 'blanks', 'format': s.get('cond_pending')})

        # Config Sheets
        ws_conf = self._setup_sheet_standard(dfs['acc_config'], "accounts_config", cfg.COLORS["tab_config"])
        ws_conf.set_column('A:Z', 15, s.get('grid_txt'))
        
        self._setup_sheet_standard(dfs['lists'], "tx_config", cfg.COLORS["tab_hidden"])
        self.writer.sheets['tx_config'].hide()

    def generate(self):
        print("Preparing Dataframes...")
        dfs = self._prepare_dataframes()
        
        print("Building Executive Summary...")
        self._build_executive_summary()
        
        print("Building Transaction Sheets...")
        self._build_transaction_sheets(dfs)
        
        print(f"Saving to {self.output_path}...")
        self.writer.close()
        print("✅ Done.")

# --- MAIN EXECUTION ---
if __name__ == "__main__":
    output_file = cfg.DATA_DIR / cfg.FILENAME
    generator = FinanceTemplateGenerator(output_file)
    generator.generate()