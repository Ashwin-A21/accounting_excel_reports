from odoo import models, fields, api
from odoo.exceptions import UserError
import xlsxwriter
from io import BytesIO
import base64
from collections import defaultdict
from odoo.tools.misc import format_date

class BalanceSheetWizard(models.TransientModel):
    _name = 'balance.sheet.wizard'
    _description = 'Balance Sheet Report Wizard'

    start_date = fields.Date(string='Start Date', required=True,
                             help="Start date for calculating period P&L")
    end_date = fields.Date(string='As on Date', required=True)
    company_id = fields.Many2one('res.company', string='Company', 
                                 required=True, 
                                 default=lambda self: self.env.company)
    excel_file = fields.Binary(string='Excel File', readonly=True)
    file_name = fields.Char(string='File Name', readonly=True)

    # --- Fields for Vertical Report ---
    line_ids = fields.One2many('tally.balance.sheet.line', 'wizard_id', string='Report Lines (Vertical)')
    
    # --- New Fields for Horizontal Report ---
    horizontal_view = fields.Boolean(string="Horizontal View", help="Display the report in a side-by-side Tally format.")
    liability_line_ids = fields.One2many('tally.balance.sheet.line', 'wizard_liab_id', string='Liability Lines')
    asset_line_ids = fields.One2many('tally.balance.sheet.line', 'wizard_asset_id', string='Asset Lines')

    @api.constrains('start_date', 'end_date')
    def _check_dates(self):
        for record in self:
            if record.start_date > record.end_date:
                raise UserError('End Date must be greater than Start Date!')

    def _get_all_closing_balances(self, date_to, company_id):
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
        balances = defaultdict(float)
        for data in account_data:
            balances[data['account_id'][0]] = data['debit'] - data['credit']
        return balances

    def _render_accounts_by_type(self, worksheet, row, level, account_types, 
                                 closing_balances, formats, invert_sign=False):
        # This function is for Excel export only, no changes needed
        Account = self.env['account.account']
        accounts = Account.search([
            ('account_type', 'in', account_types),
            ('company_id', '=', self.company_id.id)
        ])
        final_total = 0.0
        for account in sorted(accounts, key=lambda a: a.name):
            balance = closing_balances.get(account.id, 0.0)
            if abs(balance) < 0.001:
                continue
            display_balance = -balance if invert_sign else balance
            worksheet.write(row, 0, f"{'  ' * level}{account.name}", formats['cell'])
            worksheet.write(row, 1, account.code, formats['cell'])
            worksheet.write(row, 2, display_balance, formats['number'])
            final_total += balance
            row += 1
        return row, final_total

    # --- Renamed this function ---
    def _prepare_vertical_report_lines(self):
        self.ensure_one()
        self.line_ids.unlink() # Clear previous lines
        lines = []
        sequence = 0
        Account = self.env['account.account']
        
        closing_balances = self._get_all_closing_balances(self.end_date, self.company_id)

        def _create_lines_for_type(account_types, level, invert_sign=False):
            # ... (internal helper function, same as before) ...
            account_lines = []
            group_total = 0.0
            accounts = Account.search([
                ('account_type', 'in', account_types),
                ('company_id', '=', self.company_id.id)
            ])
            for account in sorted(accounts, key=lambda a: a.name):
                balance = closing_balances.get(account.id, 0.0)
                if abs(balance) < 0.001:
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

        # --- ASSETS ---
        sequence += 10
        lines.append({
            'wizard_id': self.id, 'sequence': sequence, 'level': 0,
            'name': 'ASSETS', 'is_group': True,
        })
        asset_group_index = len(lines) - 1
        
        # ... (rest of ASSETS logic is the same) ...
        sequence += 10
        lines.append({'wizard_id': self.id, 'sequence': sequence, 'level': 0, 'name': 'Current Assets', 'is_group': True})
        group_start_index = len(lines) - 1
        account_lines_ca, current_assets_total = _create_lines_for_type(['asset_receivable', 'asset_cash', 'asset_current', 'asset_prepayment'], 1)
        for line_vals in account_lines_ca:
            sequence += 10; line_vals.update({'wizard_id': self.id, 'sequence': sequence}); lines.append(line_vals)
        sequence += 10
        lines.append({'wizard_id': self.id, 'sequence': sequence, 'level': 0, 'name': 'Total Current Assets', 'amount': current_assets_total, 'is_total': True})
        lines[group_start_index]['amount'] = current_assets_total
        sequence += 10
        lines.append({'wizard_id': self.id, 'sequence': sequence, 'level': 0, 'name': 'Fixed Assets', 'is_group': True})
        group_start_index = len(lines) - 1
        account_lines_nca, non_current_assets_total = _create_lines_for_type(['asset_non_current', 'asset_fixed'], 1)
        for line_vals in account_lines_nca:
            sequence += 10; line_vals.update({'wizard_id': self.id, 'sequence': sequence}); lines.append(line_vals)
        sequence += 10
        lines.append({'wizard_id': self.id, 'sequence': sequence, 'level': 0, 'name': 'Total Fixed Assets', 'amount': non_current_assets_total, 'is_total': True})
        lines[group_start_index]['amount'] = non_current_assets_total
        total_assets = current_assets_total + non_current_assets_total
        sequence += 10
        lines.append({'wizard_id': self.id, 'sequence': sequence, 'level': 0, 'name': 'TOTAL ASSETS', 'amount': total_assets, 'is_total': True})
        lines[asset_group_index]['amount'] = total_assets

        # --- LIABILITIES & EQUITY ---
        sequence += 10
        lines.append({
            'wizard_id': self.id, 'sequence': sequence, 'level': 0,
            'name': 'LIABILITIES & EQUITY', 'is_group': True,
        })
        liability_group_index = len(lines) - 1
        
        # ... (rest of LIABILITIES logic is the same, using 'capital') ...
        sequence += 10
        lines.append({'wizard_id': self.id, 'sequence': sequence, 'level': 0, 'name': 'Current Liabilities', 'is_group': True})
        group_start_index = len(lines) - 1
        account_lines_cl, current_liabilities_total = _create_lines_for_type(['liability_payable', 'liability_credit_card', 'liability_current'], 1, invert_sign=True)
        for line_vals in account_lines_cl:
            sequence += 10; line_vals.update({'wizard_id': self.id, 'sequence': sequence}); lines.append(line_vals)
        sequence += 10
        lines.append({'wizard_id': self.id, 'sequence': sequence, 'level': 0, 'name': 'Total Current Liabilities', 'amount': -current_liabilities_total, 'is_total': True})
        lines[group_start_index]['amount'] = -current_liabilities_total
        sequence += 10
        lines.append({'wizard_id': self.id, 'sequence': sequence, 'level': 0, 'name': 'Non-Current Liabilities', 'is_group': True})
        group_start_index = len(lines) - 1
        account_lines_ncl, non_current_liabilities_total = _create_lines_for_type(['liability_non_current'], 1, invert_sign=True)
        for line_vals in account_lines_ncl:
            sequence += 10; line_vals.update({'wizard_id': self.id, 'sequence': sequence}); lines.append(line_vals)
        sequence += 10
        lines.append({'wizard_id': self.id, 'sequence': sequence, 'level': 0, 'name': 'Total Non-Current Liabilities', 'amount': -non_current_liabilities_total, 'is_total': True})
        lines[group_start_index]['amount'] = -non_current_liabilities_total
        sequence += 10
        lines.append({'wizard_id': self.id, 'sequence': sequence, 'level': 0, 'name': 'Capital Account', 'is_group': True})
        group_start_index = len(lines) - 1
        account_lines_eq, equity_total = _create_lines_for_type(['equity', 'equity_unaffected', 'capital'], 1, invert_sign=True)
        for line_vals in account_lines_eq:
            sequence += 10; line_vals.update({'wizard_id': self.id, 'sequence': sequence}); lines.append(line_vals)
        sequence += 10
        lines.append({'wizard_id': self.id, 'sequence': sequence, 'level': 0, 'name': 'Total Capital Account (Excl. Period P&L)', 'amount': -equity_total, 'is_total': True})
        
        net_profit_loss = self._get_period_profit_loss(self.start_date, self.end_date)
        sequence += 10
        lines.append({'wizard_id': self.id, 'sequence': sequence, 'level': 1, 'name': "Profit & Loss A/c (Current Period)", 'amount': -net_profit_loss})
        total_equity_with_pl = equity_total + net_profit_loss
        lines[group_start_index]['amount'] = -total_equity_with_pl
        total_liabilities_equity = (current_liabilities_total + non_current_liabilities_total + equity_total + net_profit_loss)
        sequence += 10
        lines.append({'wizard_id': self.id, 'sequence': sequence, 'level': 0, 'name': 'TOTAL LIABILITIES & EQUITY', 'amount': -total_liabilities_equity, 'is_total': True})
        lines[liability_group_index]['amount'] = -total_liabilities_equity
        
        self.env['tally.balance.sheet.line'].create(lines)

    # --- NEW Function for Horizontal View ---
    def _prepare_horizontal_report_lines(self):
        self.ensure_one()
        self.liability_line_ids.unlink()
        self.asset_line_ids.unlink()
        
        liab_lines = []
        asset_lines = []
        liab_seq = 0
        asset_seq = 0
        
        Account = self.env['account.account']
        closing_balances = self._get_all_closing_balances(self.end_date, self.company_id)
        
        def _create_lines(account_types, level, invert_sign=False):
            account_lines_data = []
            group_total = 0.0
            accounts = Account.search([
                ('account_type', 'in', account_types),
                ('company_id', '=', self.company_id.id)
            ])
            for account in sorted(accounts, key=lambda a: a.name):
                balance = closing_balances.get(account.id, 0.0)
                if abs(balance) < 0.001:
                    continue
                display_balance = -balance if invert_sign else balance
                account_lines_data.append({
                    'level': level, 'name': account.name, 'code': account.code,
                    'amount': display_balance, 'is_group': False, 'is_total': False,
                })
                group_total += balance
            return account_lines_data, group_total

        # --- ASSETS ---
        asset_seq += 10
        asset_lines.append({'wizard_asset_id': self.id, 'sequence': asset_seq, 'level': 0, 'name': 'Fixed Assets', 'is_group': True})
        group_start_index = len(asset_lines) - 1
        account_lines_nca, nca_total = _create_lines(['asset_non_current', 'asset_fixed'], 1)
        for line_vals in account_lines_nca:
            asset_seq += 10; line_vals.update({'wizard_asset_id': self.id, 'sequence': asset_seq}); asset_lines.append(line_vals)
        asset_lines[group_start_index]['amount'] = nca_total

        asset_seq += 10
        asset_lines.append({'wizard_asset_id': self.id, 'sequence': asset_seq, 'level': 0, 'name': 'Current Assets', 'is_group': True})
        group_start_index = len(asset_lines) - 1
        account_lines_ca, ca_total = _create_lines(['asset_receivable', 'asset_cash', 'asset_current', 'asset_prepayment'], 1)
        for line_vals in account_lines_ca:
            asset_seq += 10; line_vals.update({'wizard_asset_id': self.id, 'sequence': asset_seq}); asset_lines.append(line_vals)
        asset_lines[group_start_index]['amount'] = ca_total
        
        total_assets = nca_total + ca_total
        asset_seq += 10
        asset_lines.append({'wizard_asset_id': self.id, 'sequence': asset_seq, 'level': 0, 'name': 'TOTAL ASSETS', 'amount': total_assets, 'is_total': True})
        
        # --- LIABILITIES & EQUITY ---
        liab_seq += 10
        liab_lines.append({'wizard_liab_id': self.id, 'sequence': liab_seq, 'level': 0, 'name': 'Capital Account', 'is_group': True})
        group_start_index = len(liab_lines) - 1
        account_lines_eq, equity_total = _create_lines(['equity', 'equity_unaffected', 'capital'], 1, invert_sign=True)
        for line_vals in account_lines_eq:
            liab_seq += 10; line_vals.update({'wizard_liab_id': self.id, 'sequence': liab_seq}); liab_lines.append(line_vals)
        
        net_profit_loss = self._get_period_profit_loss(self.start_date, self.end_date)
        liab_seq += 10
        liab_lines.append({'wizard_liab_id': self.id, 'sequence': liab_seq, 'level': 1, 'name': "Profit & Loss A/c (Current Period)", 'amount': -net_profit_loss, 'is_total': True}) # Treat as total for display
        total_equity_with_pl = equity_total + net_profit_loss
        liab_lines[group_start_index]['amount'] = -total_equity_with_pl

        liab_seq += 10
        liab_lines.append({'wizard_liab_id': self.id, 'sequence': liab_seq, 'level': 0, 'name': 'Non-Current Liabilities', 'is_group': True})
        group_start_index = len(liab_lines) - 1
        account_lines_ncl, ncl_total = _create_lines(['liability_non_current'], 1, invert_sign=True)
        for line_vals in account_lines_ncl:
            liab_seq += 10; line_vals.update({'wizard_liab_id': self.id, 'sequence': liab_seq}); liab_lines.append(line_vals)
        liab_lines[group_start_index]['amount'] = -ncl_total

        liab_seq += 10
        liab_lines.append({'wizard_liab_id': self.id, 'sequence': liab_seq, 'level': 0, 'name': 'Current Liabilities', 'is_group': True})
        group_start_index = len(liab_lines) - 1
        account_lines_cl, cl_total = _create_lines(['liability_payable', 'liability_credit_card', 'liability_current'], 1, invert_sign=True)
        for line_vals in account_lines_cl:
            liab_seq += 10; line_vals.update({'wizard_liab_id': self.id, 'sequence': liab_seq}); liab_lines.append(line_vals)
        liab_lines[group_start_index]['amount'] = -cl_total

        total_liabilities_equity = (cl_total + ncl_total + equity_total + net_profit_loss)
        liab_seq += 10
        liab_lines.append({'wizard_liab_id': self.id, 'sequence': liab_seq, 'level': 0, 'name': 'TOTAL LIABILITIES & EQUITY', 'amount': -total_liabilities_equity, 'is_total': True})

        self.env['tally.balance.sheet.line'].create(liab_lines)
        self.env['tally.balance.sheet.line'].create(asset_lines)

    # --- UPDATED Action Method ---
    def action_view_report(self):
        self.ensure_one()
        self.file_name = f"Balance_Sheet_{self.company_id.name}_as_on_{self.end_date}"

        if self.horizontal_view:
            self._prepare_horizontal_report_lines()
            return self.env.ref('accounting_excel_reports.action_report_tally_balance_sheet_horizontal').report_action(self)
        else:
            self._prepare_vertical_report_lines() # Use renamed function
            return self.env.ref('accounting_excel_reports.action_report_tally_balance_sheet').report_action(self)

    # --- Existing Excel Download Method (Unchanged) ---
    def action_download_excel(self):
        # ... (existing excel logic is unchanged) ...
        # Note: It will need to be updated to use 'capital' type if you want it to match
        output = BytesIO()
        workbook = xlsxwriter.Workbook(output, {'in_memory': True})
        worksheet = workbook.add_worksheet('Balance Sheet')
        # ...
        # Tally Group: Capital Account
        row_eq_start = row
        worksheet.write(row, 0, 'Capital Account', formats['group'])
        row += 1
        
        # --- FIX for Excel Export ---
        row, equity_total = self._render_accounts_by_type(
            worksheet, row, 1, ['equity', 'equity_unaffected', 'capital'], 
            closing_balances, formats, invert_sign=True
        )
        # --- END FIX ---

        worksheet.write(row, 0, 'Total Capital Account (Excl. Period P&L)', formats['total'])
        # ... (rest of excel logic) ...
        
        # --- [The rest of your existing excel function] ---
        # ... (pasting the rest of your function) ...
        worksheet.write(row, 1, '', formats['total'])
        worksheet.write(row, 2, -equity_total, formats['total'])
        row_eq_start_final = row
        row += 1
        net_profit_loss = self._get_period_profit_loss(self.start_date, self.end_date)
        worksheet.write(row, 0, "  Profit & Loss A/c (Current Period)", formats['cell'])
        worksheet.write(row, 1, "", formats['cell'])
        worksheet.write(row, 2, -net_profit_loss, formats['number']) # Invert sign
        total_equity_with_pl = equity_total + net_profit_loss
        worksheet.write(row_eq_start, 2, -total_equity_with_pl, formats['group_number'])
        row += 2
        total_liabilities_equity = (
            current_liabilities_total + 
            non_current_liabilities_total + 
            equity_total + 
            net_profit_loss
        )
        worksheet.write(row, 0, 'TOTAL LIABILITIES & EQUITY', formats['total'])
        worksheet.write(row, 1, '', formats['total'])
        worksheet.write(row, 2, -total_liabilities_equity, formats['total']) # Invert final total
        workbook.close()
        output.seek(0)
        excel_data = output.read()
        self.excel_file = base64.b64encode(excel_data)
        self.file_name = f'Balance_Sheet_{self.start_date}_{self.end_date}.xlsx'
        return {
            'type': 'ir.actions.act_url',
            'url': f'/web/content?model=balance.sheet.wizard&id={self.id}&field=excel_file&filename_field=file_name&download=true',
            'target': 'self',
        }


    def _get_period_balance(self, account_id, date_from, date_to):
        # This function is slow and part of the N+1 problem.
        # It's still used by the Excel export, but not the P&L calculation.
        domain = [
            ('account_id', '=', account_id),
            ('date', '>=', date_from),
            ('date', '<=', date_to),
            ('parent_state', '=', 'posted'),
            ('company_id', '=', self.company_id.id)
        ]
        moves = self.env['account.move.line'].search(domain)
        balance = sum(moves.mapped('debit')) - sum(moves.mapped('credit'))
        return balance

    # --- PERFORMANCE FIX: Replaced this function ---
    def _get_period_profit_loss(self, date_from, date_to):
        """Get Net Profit/Loss for the period (Income - Expense) - FAST VERSION"""
        Account = self.env['account.account']
        
        # 1. Get all P&L account types
        pl_account_types = ['income', 'income_other', 'expense_direct_cost', 'expense', 'expense_depreciation']
        
        # 2. Get balances for all P&L accounts in the period in ONE query
        domain_pl = [
            ('date', '>=', date_from),
            ('date', '<=', date_to),
            ('company_id', '=', self.company_id.id),
            ('parent_state', '=', 'posted'),
            ('account_id.account_type', 'in', pl_account_types)
        ]
        
        grouped_data = self.env['account.move.line'].read_group(
            domain_pl,
            ['account_id', 'debit', 'credit'],
            ['account_id']
        )
        
        balances = defaultdict(float)
        for data in grouped_data:
            balances[data['account_id'][0]] = data['debit'] - data['credit']
        
        # 3. Get the account objects for ONLY the accounts with balances
        accounts = Account.browse(balances.keys())
        
        total_income = 0.0
        total_expense = 0.0
        income_types = ['income', 'income_other']
        
        for acc in accounts:
            if acc.account_type in income_types:
                total_income += balances[acc.id] # Is negative (credit)
            else:
                total_expense += balances[acc.id] # Is positive (debit)
                
        # P&L = Income - Expense
        # In (D-C) terms: (total_income) - (total_expense)
        # e.g. (-10000) - (8000) = -18000 (which is the Net Credit Balance)
        return total_income - total_expense