from odoo import models, fields, api
from odoo.exceptions import UserError
import xlsxwriter
from io import BytesIO
import base64
from collections import defaultdict
from odoo.tools.misc import format_date # Added for display_name

class ProfitLossWizard(models.TransientModel):
    _name = 'profit.loss.wizard'
    _description = 'Profit & Loss Report Wizard'

    start_date = fields.Date(string='Start Date', required=True)
    end_date = fields.Date(string='End Date', required=True)
    company_id = fields.Many2one('res.company', string='Company', 
                                 required=True, 
                                 default=lambda self: self.env.company)
    excel_file = fields.Binary(string='Excel File', readonly=True)
    file_name = fields.Char(string='File Name', readonly=True)

    # --- New Field ---
    line_ids = fields.One2many('tally.profit.loss.line', 'wizard_id', string='Report Lines')

    @api.constrains('start_date', 'end_date')
    def _check_dates(self):
        for record in self:
            if record.start_date > record.end_date:
                raise UserError('End Date must be greater than Start Date!')

    def _get_all_period_balances(self, date_from, date_to, company_id):
        """
        Get period balances for all accounts (Debit - Credit).
        """
        domain = [
            ('date', '>=', date_from),
            ('date', '<=', date_to),
            ('company_id', '=', company_id.id),
            ('parent_state', '=', 'posted')
        ]
        
        account_data = self.env['account.move.line'].read_group(
            domain,
            ['account_id', 'debit', 'credit'],
            ['account_id']
        )
        
        balances = defaultdict(float)
        for data in account_data:
            balances[data['account_id'][0]] = data['debit'] - data['credit']
        return balances

    def _render_accounts_by_type(self, worksheet, row, level, account_types, 
                                 period_balances, formats, invert_sign=False):
        """
        Renders a flat list of accounts filtered by account_types for Excel.
        Returns: (new_row, total_balance)
        """
        Account = self.env['account.account']
        
        # 1. Find all accounts for the given types
        accounts = Account.search([
            ('account_type', 'in', account_types),
            ('company_id', '=', self.company_id.id)
        ])
        
        # 2. Get all balances for these accounts
        final_total = 0.0
        
        for account in sorted(accounts, key=lambda a: a.name):
            balance = period_balances.get(account.id, 0.0)
            if balance == 0.0:
                continue

            display_balance = -balance if invert_sign else balance
            
            worksheet.write(row, 0, f"{'  ' * level}{account.name}", formats['cell'])
            worksheet.write(row, 1, account.code, formats['cell'])
            worksheet.write(row, 2, display_balance, formats['number'])
            
            final_total += balance
            row += 1

        return row, final_total

    # --- New Function to Generate View Lines ---
    def _prepare_report_lines(self):
        self.ensure_one()
        self.line_ids.unlink() # Clear previous lines
        lines = []
        sequence = 0

        Account = self.env['account.account']
        period_balances = self._get_all_period_balances(self.start_date, self.end_date, self.company_id)

        def _create_lines_for_type(account_types, level, invert_sign=False):
            """ Helper to generate line data for the view """
            account_lines = []
            group_total = 0.0
            
            accounts = Account.search([
                ('account_type', 'in', account_types),
                ('company_id', '=', self.company_id.id)
            ])
            
            for account in sorted(accounts, key=lambda a: a.name):
                balance = period_balances.get(account.id, 0.0)
                if balance == 0.0:
                    continue
                
                display_balance = -balance if invert_sign else balance
                
                account_lines.append({
                    'level': level,
                    'name': account.name,
                    'code': account.code,
                    'amount': display_balance,
                    'is_group': False,
                    'is_total': False,
                })
                group_total += balance
            
            return account_lines, group_total

        # Tally Group: Sales Accounts (Income)
        sequence += 10
        lines.append({
            'wizard_id': self.id,
            'sequence': sequence,
            'level': 0,
            'name': 'Sales Accounts',
            'is_group': True,
        })
        account_lines_revenue, revenue_total = _create_lines_for_type(['income'], 1, invert_sign=True)
        for line_vals in account_lines_revenue:
            sequence += 10
            line_vals.update({'wizard_id': self.id, 'sequence': sequence})
            lines.append(line_vals)
        
        sequence += 10
        lines.append({
            'wizard_id': self.id,
            'sequence': sequence,
            'level': 0,
            'name': 'Total Sales Accounts',
            'amount': -revenue_total,
            'is_total': True,
        })
        # Set group total
        lines[0]['amount'] = -revenue_total # Updates 'Sales Accounts' group line

        # Tally Group: Purchase Accounts (COGS)
        sequence += 10
        lines.append({
            'wizard_id': self.id,
            'sequence': sequence,
            'level': 0,
            'name': 'Purchase Accounts',
            'is_group': True,
        })
        group_start_index = len(lines) - 1
        account_lines_cogs, cogs_total = _create_lines_for_type(['expense_direct_cost'], 1)
        for line_vals in account_lines_cogs:
            sequence += 10
            line_vals.update({'wizard_id': self.id, 'sequence': sequence})
            lines.append(line_vals)
        
        sequence += 10
        lines.append({
            'wizard_id': self.id,
            'sequence': sequence,
            'level': 0,
            'name': 'Total Purchase Accounts',
            'amount': cogs_total,
            'is_total': True,
        })
        lines[group_start_index]['amount'] = cogs_total # Updates 'Purchase Accounts' group line
        
        # Gross Profit
        gross_profit = -revenue_total - cogs_total 
        sequence += 10
        lines.append({
            'wizard_id': self.id,
            'sequence': sequence,
            'level': 0,
            'name': 'Gross Profit',
            'amount': gross_profit,
            'is_net_result': True, # Use net_result for highlighting
        })

        # Tally Group: Indirect Expenses
        sequence += 10
        lines.append({
            'wizard_id': self.id,
            'sequence': sequence,
            'level': 0,
            'name': 'Indirect Expenses',
            'is_group': True,
        })
        group_start_index = len(lines) - 1
        account_lines_opex, opex_total = _create_lines_for_type(['expense', 'expense_depreciation'], 1)
        for line_vals in account_lines_opex:
            sequence += 10
            line_vals.update({'wizard_id': self.id, 'sequence': sequence})
            lines.append(line_vals)
        
        sequence += 10
        lines.append({
            'wizard_id': self.id,
            'sequence': sequence,
            'level': 0,
            'name': 'Total Indirect Expenses',
            'amount': opex_total,
            'is_total': True,
        })
        lines[group_start_index]['amount'] = opex_total # Updates 'Indirect Expenses' group line
        
        # Operating Profit
        operating_profit = gross_profit - opex_total
        sequence += 10
        lines.append({
            'wizard_id': self.id,
            'sequence': sequence,
            'level': 0,
            'name': 'Operating Profit',
            'amount': operating_profit,
            'is_net_result': True,
        })

        # Tally Group: Indirect Incomes
        sequence += 10
        lines.append({
            'wizard_id': self.id,
            'sequence': sequence,
            'level': 0,
            'name': 'Indirect Incomes',
            'is_group': True,
        })
        group_start_index = len(lines) - 1
        account_lines_oi, other_income_total = _create_lines_for_type(['income_other'], 1, invert_sign=True)
        for line_vals in account_lines_oi:
            sequence += 10
            line_vals.update({'wizard_id': self.id, 'sequence': sequence})
            lines.append(line_vals)
        
        sequence += 10
        lines.append({
            'wizard_id': self.id,
            'sequence': sequence,
            'level': 0,
            'name': 'Total Indirect Incomes',
            'amount': -other_income_total,
            'is_total': True,
        })
        lines[group_start_index]['amount'] = -other_income_total # Updates 'Indirect Incomes' group line

        # Net Profit/Loss
        net_profit = operating_profit - other_income_total
        result_text = 'NET PROFIT' if net_profit >= 0 else 'NET LOSS'
        sequence += 10
        lines.append({
            'wizard_id': self.id,
            'sequence': sequence,
            'level': 0,
            'name': result_text,
            'amount': net_profit,
            'is_net_result': True,
        })
        
        self.env['tally.profit.loss.line'].create(lines)

    # --- UPDATED Action Method ---
    def action_view_report(self):
        self.ensure_one()
        self._prepare_report_lines()
        
        # Set a file name for the report
        self.file_name = f"Profit_Loss_{self.company_id.name}_{self.start_date}_to_{self.end_date}"

        # Return the QWeb HTML report action
        return self.env.ref('accounting_excel_reports.action_report_tally_profit_loss').report_action(self)

    # --- Existing Excel Download Method (Unchanged) ---
    def action_download_excel(self):
        output = BytesIO()
        workbook = xlsxwriter.Workbook(output, {'in_memory': True})
        worksheet = workbook.add_worksheet('Profit & Loss')

        # Formats
        formats = {
            'title': workbook.add_format({'bold': True, 'font_size': 16, 'align': 'center', 'valign': 'vcenter', 'bg_color': '#D3D3D3'}),
            'subtitle': workbook.add_format({'align': 'center', 'italic': True}),
            'header': workbook.add_format({'bold': True, 'bg_color': '#4472C4', 'font_color': 'white', 'border': 1, 'align': 'left'}),
            'header_total': workbook.add_format({'bold': True, 'bg_color': '#4472C4', 'font_color': 'white', 'border': 1, 'num_format': '#,##0.00'}),
            'cell': workbook.add_format({'border': 1, 'align': 'left'}),
            'number': workbook.add_format({'border': 1, 'num_format': '#,##0.00'}),
            'total': workbook.add_format({'bold': True, 'border': 1, 'num_format': '#,##0.00', 'bg_color': '#E7E6E6'}),
            'profit': workbook.add_format({'bold': True, 'border': 1, 'num_format': '#,##0.00', 'bg_color': '#C6EFCE', 'font_color': '#006100'}),
            'loss': workbook.add_format({'bold': True, 'border': 1, 'num_format': '#,##0.00', 'bg_color': '#FFC7CE', 'font_color': '#9C0006'}),
            'group': workbook.add_format({'bold': True, 'italic': True, 'align': 'left'}),
            'group_number': workbook.add_format({'bold': True, 'italic': True, 'num_format': '#,##0.00'})
        }

        # Title
        worksheet.merge_range('A1:C1', 'Profit & Loss Account', formats['title'])
        worksheet.merge_range('A2:C2', 
            f'From {self.start_date.strftime("%d/%m/%Y")} To {self.end_date.strftime("%d/%m/%Y")}',
            formats['subtitle']
        )
        worksheet.merge_range('A3:C3', self.company_id.name,
            workbook.add_format({'align': 'center', 'bold': True})
        )

        # Column widths
        worksheet.set_column('A:A', 50)
        worksheet.set_column('B:B', 15)
        worksheet.set_column('C:C', 20)

        row = 5
        
        # Get all period balances once
        period_balances = self._get_all_period_balances(self.start_date, self.end_date, self.company_id)

        # Tally Group: Sales Accounts (Income)
        row_revenue_start = row
        worksheet.merge_range(row, 0, row, 1, 'Sales Accounts', formats['header'])
        worksheet.write(row, 2, '', formats['header_total']) # Placeholder
        row += 1

        row, revenue_total = self._render_accounts_by_type(
            worksheet, row, 1, ['income'], period_balances, formats, invert_sign=True
        )

        worksheet.write(row_revenue_start, 2, -revenue_total, formats['header_total'])
        worksheet.write(row, 0, 'Total Sales Accounts', formats['total'])
        worksheet.write(row, 1, '', formats['total'])
        worksheet.write(row, 2, -revenue_total, formats['total'])
        row += 2

        # Tally Group: Purchase Accounts (COGS)
        row_cogs_start = row
        worksheet.merge_range(row, 0, row, 1, 'Purchase Accounts', formats['header'])
        worksheet.write(row, 2, '', formats['header_total']) # Placeholder
        row += 1

        row, cogs_total = self._render_accounts_by_type(
            worksheet, row, 1, ['expense_direct_cost'], period_balances, formats
        )

        worksheet.write(row_cogs_start, 2, cogs_total, formats['header_total'])
        worksheet.write(row, 0, 'Total Purchase Accounts', formats['total'])
        worksheet.write(row, 1, '', formats['total'])
        worksheet.write(row, 2, cogs_total, formats['total'])
        row += 2

        # Gross Profit
        gross_profit = -revenue_total - cogs_total 
        gp_format = formats['profit'] if gross_profit >= 0 else formats['loss']
        worksheet.write(row, 0, 'Gross Profit', gp_format)
        worksheet.write(row, 1, '', gp_format)
        worksheet.write(row, 2, gross_profit, gp_format)
        row += 3

        # Tally Group: Indirect Expenses
        row_opex_header_start = row
        worksheet.merge_range(row, 0, row, 1, 'Indirect Expenses', formats['header'])
        worksheet.write(row, 2, '', formats['header_total']) # Placeholder
        row += 1

        # Combine 'expense' and 'expense_depreciation' into this group
        row, opex_total = self._render_accounts_by_type(
            worksheet, row, 1, ['expense', 'expense_depreciation'], period_balances, formats
        )
        
        worksheet.write(row_opex_header_start, 2, opex_total, formats['header_total'])
        worksheet.write(row, 0, 'Total Indirect Expenses', formats['total'])
        worksheet.write(row, 1, '', formats['total'])
        worksheet.write(row, 2, opex_total, formats['total'])
        row += 2

        # Operating Profit
        operating_profit = gross_profit - opex_total
        op_format = formats['profit'] if operating_profit >= 0 else formats['loss']
        worksheet.write(row, 0, 'Operating Profit', op_format)
        worksheet.write(row, 1, '', op_format)
        worksheet.write(row, 2, operating_profit, op_format)
        row += 3

        # Tally Group: Indirect Incomes
        row_oi_start = row
        worksheet.merge_range(row, 0, row, 1, 'Indirect Incomes', formats['header'])
        worksheet.write(row, 2, '', formats['header_total']) # Placeholder
        row += 1
        
        row, other_income_total = self._render_accounts_by_type(
            worksheet, row, 1, ['income_other'], period_balances, formats, invert_sign=True
        )

        worksheet.write(row_oi_start, 2, -other_income_total, formats['header_total'])
        worksheet.write(row, 0, 'Total Indirect Incomes', formats['total'])
        worksheet.write(row, 1, '', formats['total'])
        worksheet.write(row, 2, -other_income_total, formats['total'])
        row += 3

        # Net Profit/Loss
        net_profit = operating_profit - other_income_total
        np_format = formats['profit'] if net_profit >= 0 else formats['loss']
        result_text = 'NET PROFIT' if net_profit >= 0 else 'NET LOSS'
        
        worksheet.write(row, 0, result_text, np_format)
        worksheet.write(row, 1, '', np_format)
        worksheet.write(row, 2, net_profit, np_format)

        workbook.close()
        output.seek(0)
        
        excel_data = output.read()
        self.excel_file = base64.b64encode(excel_data)
        self.file_name = f'Profit_Loss_{self.start_date}_{self.end_date}.xlsx'
        
        return {
            'type': 'ir.actions.act_url',
            'url': f'/web/content?model=profit.loss.wizard&id={self.id}&field=excel_file&filename_field=file_name&download=true',
            'target': 'self',
        }

    def _get_period_balance(self, account_id, date_from, date_to):
        """Get account balance for a specific period (Debit - Credit)"""
        domain = [
            ('account_id', '=', account_id),
            ('date', '>=', date_from),
            ('date', '<=', date_to),
            ('parent_state', '=', 'posted')
        ]
        
        moves = self.env['account.move.line'].search(domain)
        balance = sum(moves.mapped('debit')) - sum(moves.mapped('credit'))
        return balance