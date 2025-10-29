# --- ADD THIS LINE BACK ---
from odoo import models, fields, api
# --- END ADDITION ---

from odoo.exceptions import UserError
import base64
from io import BytesIO
import xlsxwriter
from collections import defaultdict
from odoo.tools.misc import formatLang, format_date # Keep this import

class TrialBalanceWizard(models.TransientModel):
    _name = 'trial.balance.wizard'
    _description = 'Trial Balance Report Wizard'

    start_date = fields.Date(string='Start Date', required=True,
                             help="Not used for Tally-style Closing Balance, but good for context.")
    end_date = fields.Date(string='As on Date', required=True)
    company_id = fields.Many2one('res.company', string='Company',
                                 required=True,
                                 default=lambda self: self.env.company)
    excel_file = fields.Binary(string='Excel File', readonly=True)
    file_name = fields.Char(string='File Name', readonly=True)

    # Add this field to link to the lines
    line_ids = fields.One2many('tally.trial.balance.line', 'wizard_id', string='Report Lines')

    @api.constrains('start_date', 'end_date')
    def _check_dates(self):
        for record in self:
            if record.start_date > record.end_date:
                raise UserError('End Date must be greater than Start Date!')

    def _get_account_balances(self, date_to, company_id):
        """
        Get closing balances for all accounts up to a specific date.
        Returns:
            dict: {account_id: balance (Debit - Credit)}
        """
        domain = [
            ('date', '<=', date_to),
            ('company_id', '=', company_id.id),
            ('parent_state', '=', 'posted')
        ]

        account_data = self.env['account.move.line'].read_group(
            domain,
            ['account_id', 'debit', 'credit'],
            ['account_id']
        )

        balances = {}
        for data in account_data:
            balance = data['debit'] - data['credit']
            if abs(balance) > 0.001: # Only store non-zero balances
                balances[data['account_id'][0]] = balance
        return balances

   # --- Function to Generate Lines ---
    def _prepare_report_lines(self):
        self.ensure_one()
        self.line_ids.unlink() # Clear previous lines
        lines = []
        sequence = 0

        account_balances = self._get_account_balances(self.end_date, self.company_id)
        all_accounts = self.env['account.account'].browse(account_balances.keys())

        # --- THIS IS THE CORRECTED MAP ---
        TALLY_GROUP_MAP = {
            'Capital Account': ['equity', 'equity_unaffected', 'capital'], # Added 'capital'
            'Current Liabilities': ['liability_payable', 'liability_credit_card', 'liability_current'],
            'Non-Current Liabilities': ['liability_non_current'],
            'Current Assets': ['asset_receivable', 'asset_cash', 'asset_current', 'asset_prepayment'],
            'Fixed Assets': ['asset_fixed', 'asset_non_current'],
            'Sales Accounts': ['income'],
            'Purchase Accounts': ['expense_direct_cost', 'expense', 'expense_depreciation'], # Merged all expenses
            'Indirect Incomes': ['income_other'],
            # 'Indirect Expenses' group removed
        }

        type_to_group_map = {}
        for group_name, type_list in TALLY_GROUP_MAP.items():
            for acc_type in type_list:
                type_to_group_map[acc_type] = group_name

        accounts_by_group = defaultdict(lambda: self.env['account.account'])
        for acc in all_accounts:
            group_name = type_to_group_map.get(acc.account_type, 'Ungrouped Accounts')
            accounts_by_group[group_name] |= acc

        # --- THIS IS THE CORRECTED ORDER ---
        group_order = [
            'Capital Account', 'Current Liabilities', 'Non-Current Liabilities',
            'Current Assets', 'Fixed Assets', 'Sales Accounts',
            'Purchase Accounts', 'Indirect Incomes', # 'Indirect Expenses' removed
            'Ungrouped Accounts'
        ]

        grand_total_debit = 0.0
        grand_total_credit = 0.0

        for group_name in group_order:
            accounts = accounts_by_group.get(group_name)
            if not accounts:
                continue

            group_debit_total = 0.0
            group_credit_total = 0.0
            group_lines = []

            for account in sorted(accounts, key=lambda a: a.name):
                balance = account_balances.get(account.id, 0.0)
                if abs(balance) < 0.001:
                    continue

                debit = balance if balance > 0 else 0.0
                credit = -balance if balance < 0 else 0.0
                sequence += 10
                group_lines.append({
                    'wizard_id': self.id,
                    'sequence': sequence,
                    'level': 1,
                    'name': account.name,
                    'debit': debit,
                    'credit': credit,
                    'is_group': False,
                    'is_total': False,
                })
                group_debit_total += debit
                group_credit_total += credit

            if group_lines: # Only add group if it has accounts with balances
                sequence += 10
                lines.append({
                    'wizard_id': self.id,
                    'sequence': sequence - (len(group_lines) * 10) - 5, # Place group before its lines
                    'level': 0,
                    'name': group_name,
                    'debit': group_debit_total,
                    'credit': group_credit_total,
                    'is_group': True,
                    'is_total': False,
                })
                lines.extend(group_lines)
                grand_total_debit += group_debit_total
                grand_total_credit += group_credit_total

        # Add Grand Total Line
        sequence += 10
        lines.append({
            'wizard_id': self.id,
            'sequence': sequence,
            'level': 0,
            'name': 'Grand Total',
            'debit': grand_total_debit,
            'credit': grand_total_credit,
            'is_group': False,
            'is_total': True,
        })

        # Add Difference Line if needed
        diff = grand_total_debit - grand_total_credit
        if abs(diff) > 0.001:
            sequence += 10
            lines.append({
                'wizard_id': self.id,
                'sequence': sequence,
                'level': 0,
                'name': 'Difference',
                'debit': diff if diff > 0 else 0.0,
                'credit': -diff if diff < 0 else 0.0,
                'is_group': False,
                'is_total': True, # Treat difference like a total visually
            })

        self.env['tally.trial.balance.line'].create(lines)
        return lines # Return lines for potential use

    # --- UPDATED Action Method ---
    def action_view_report(self):
        self.ensure_one()
        self._prepare_report_lines()
        
        # Set a file name for the report
        self.file_name = f"Trial_Balance_{self.company_id.name}_as_on_{self.end_date}"

        # Return the QWeb HTML report action
        return self.env.ref('accounting_excel_reports.action_report_tally_trial_balance').report_action(self)

    # --- Keep existing action_download_excel ---
    def action_download_excel(self):
        output = BytesIO()
        workbook = xlsxwriter.Workbook(output, {'in_memory': True})
        worksheet = workbook.add_worksheet('Trial Balance')

        # Formats (keep as before)
        formats = {
            'title': workbook.add_format({'bold': True, 'font_size': 16, 'align': 'center', 'valign': 'vcenter', 'bg_color': '#D3D3D3'}),
            'subtitle': workbook.add_format({'align': 'center', 'italic': True}),
            'header': workbook.add_format({'bold': True, 'bg_color': '#4472C4', 'font_color': 'white', 'border': 1, 'align': 'center', 'valign': 'vcenter'}),
            'total': workbook.add_format({'bold': True, 'border': 1, 'num_format': '#,##0.00', 'bg_color': '#E7E6E6'}),
            'group_l0': workbook.add_format({'bold': True, 'font_size': 11, 'bg_color': '#FFF2CC'}),
            'group_l0_total': workbook.add_format({'bold': True, 'font_size': 11, 'num_format': '#,##0.00', 'bg_color': '#FFF2CC'}),
            'account_indent': [
                workbook.add_format({'align': 'left'}),
                workbook.add_format({'align': 'left', 'indent': 1}), # Add indent for level 1
                workbook.add_format({'align': 'left', 'indent': 2}), # Add indent for level 2
                workbook.add_format({'align': 'left', 'indent': 3}),
                workbook.add_format({'align': 'left', 'indent': 4}),
            ],
            'account_number': workbook.add_format({'num_format': '#,##0.00'}),
        }

        # Title and Headers (keep as before)
        worksheet.merge_range('A1:C1', 'Trial Balance', formats['title'])
        worksheet.merge_range('A2:C2', f'As on {self.end_date.strftime("%d/%m/%Y")}', formats['subtitle'])
        worksheet.merge_range('A3:C3', self.company_id.name, workbook.add_format({'align': 'center', 'bold': True}))
        row = 4
        worksheet.write(row, 0, 'Particulars', formats['header'])
        worksheet.write(row, 1, 'Debit', formats['header'])
        worksheet.write(row, 2, 'Credit', formats['header'])
        worksheet.set_column('A:A', 60)
        worksheet.set_column('B:C', 20)

        row = 5

        # Use the prepared lines data
        # Ensure lines are generated if called directly
        if not self.line_ids:
             self._prepare_report_lines()

        for line in self.line_ids: # Iterate through the created records
             fmt_name = formats['total'] if line.is_total else (formats['group_l0'] if line.is_group else formats['account_indent'][min(line.level, 4)])
             fmt_debit = formats['total'] if line.is_total else (formats['group_l0_total'] if line.is_group else formats['account_number'])
             fmt_credit = formats['total'] if line.is_total else (formats['group_l0_total'] if line.is_group else formats['account_number'])

             # Use indent format for account names in Excel, but keep group/total names clean
             name_display = line.name

             worksheet.write(row, 0, name_display, fmt_name)
             worksheet.write(row, 1, line.debit, fmt_debit)
             worksheet.write(row, 2, line.credit, fmt_credit)

             # Apply indent specifically for account lines using cell format indent
             if not line.is_group and not line.is_total and line.level > 0:
                 cell_fmt = workbook.add_format({'indent': line.level}) # Apply indent
                 worksheet.write(row, 0, name_display, cell_fmt) # Overwrite name with indented format

             row += 1


        workbook.close()
        output.seek(0)

        excel_data = output.read()
        self.excel_file = base64.b64encode(excel_data)
        self.file_name = f'Trial_Balance_{self.end_date.strftime("%Y%m%d")}.xlsx'

        return {
            'type': 'ir.actions.act_url',
            'url': f'/web/content?model=trial.balance.wizard&id={self.id}&field=excel_file&filename_field=file_name&download=true',
            'target': 'self',
        }

    # --- Keep or add this helper if it wasn't included before ---
    # Not strictly needed by the updated action_download_excel but harmless to keep
    def _render_trial_balance_accounts(self, worksheet, row, level, accounts,
                                      account_balances, formats):
        """ Helper to write accounts (potentially needed for older excel logic). """
        pass # Placeholder