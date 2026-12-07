from odoo import api, fields, models, _
from odoo.exceptions import ValidationError, UserError
from datetime import datetime, timedelta, date
import calendar
from dateutil.relativedelta import relativedelta
from odoo.tools import DEFAULT_SERVER_DATE_FORMAT
import json
import io
from odoo.tools import date_utils
import base64

try:
    from odoo.tools.misc import xlsxwriter
except ImportError:
    import xlsxwriter

import logging
_logger = logging.getLogger(__name__)

DATE_DICT = {
    '%m/%d/%Y' : 'mm/dd/yyyy',
    '%Y/%m/%d' : 'yyyy/mm/dd',
    '%m/%d/%y' : 'mm/dd/yy',
    '%d/%m/%Y' : 'dd/mm/yyyy',
    '%d/%m/%y' : 'dd/mm/yy',
    '%d-%m-%Y' : 'dd-mm-yyyy',
    '%d-%m-%y' : 'dd-mm-yy',
    '%m-%d-%Y' : 'mm-dd-yyyy',
    '%m-%d-%y' : 'mm-dd-yy',
    '%Y-%m-%d' : 'yyyy-mm-dd',
    '%f/%e/%Y' : 'm/d/yyyy',
    '%f/%e/%y' : 'm/d/yy',
    '%e/%f/%Y' : 'd/m/yyyy',
    '%e/%f/%y' : 'd/m/yy',
    '%f-%e-%Y' : 'm-d-yyyy',
    '%f-%e-%y' : 'm-d-yy',
    '%e-%f-%Y' : 'd-m-yyyy',
    '%e-%f-%y' : 'd-m-yy'
}

FETCH_RANGE = 2000

class InsGeneralLedger(models.TransientModel):
    _name = "ins.general.ledger"
    _description = "Dynamic general ledger."

    @api.onchange('date_range','financial_year')
    def onchange_date_range(self):
        if self.date_range:
            date = datetime.today()
            #(13/02/2026) --> Posibilidad de establecer un rango personalizado de fechas
            if self.date_range == 'custom':
                #_logger.warning(f"Buscando información contable en rango personalizado: {self.date_from} - {self.date_to}")
                if self.date_from and not self.date_to:
                    self.date_to = date
                if not self.date_from and self.date_to:
                    self.date_from = date
                if not self.date_from and not self.date_to:
                    self.date_from = self.date
                    self.date_to = self.date
                if self.date_from > self.date_to:
                    self.date_from = self.date_to
                self.date_from = self.date_from.strftime("%Y-%m-%d")
                self.date_to = self.date_to.strftime("%Y-%m-%d")
            if self.date_range == 'today':
                self.date_from = date.strftime("%Y-%m-%d")
                self.date_to = date.strftime("%Y-%m-%d")
            if self.date_range == 'this_week':
                day_today = date - timedelta(days=date.weekday())
                self.date_from = (day_today - timedelta(days=date.weekday())).strftime("%Y-%m-%d")
                self.date_to = (day_today + timedelta(days=6)).strftime("%Y-%m-%d")
            if self.date_range == 'this_month':
                self.date_from = datetime(date.year, date.month, 1).strftime("%Y-%m-%d")
                self.date_to = datetime(date.year, date.month, calendar.mdays[date.month]).strftime("%Y-%m-%d")
            if self.date_range == 'this_quarter':
                if int((date.month - 1) / 3) == 0:  # First quarter
                    self.date_from = datetime(date.year, 1, 1).strftime("%Y-%m-%d")
                    self.date_to = datetime(date.year, 3, calendar.mdays[3]).strftime("%Y-%m-%d")
                if int((date.month - 1) / 3) == 1:  # Second quarter
                    self.date_from = datetime(date.year, 4, 1).strftime("%Y-%m-%d")
                    self.date_to = datetime(date.year, 6, calendar.mdays[6]).strftime("%Y-%m-%d")
                if int((date.month - 1) / 3) == 2:  # Third quarter
                    self.date_from = datetime(date.year, 7, 1).strftime("%Y-%m-%d")
                    self.date_to = datetime(date.year, 9, calendar.mdays[9]).strftime("%Y-%m-%d")
                if int((date.month - 1) / 3) == 3:  # Fourth quarter
                    self.date_from = datetime(date.year, 10, 1).strftime("%Y-%m-%d")
                    self.date_to = datetime(date.year, 12, calendar.mdays[12]).strftime("%Y-%m-%d")
            if self.date_range == 'this_financial_year':
                if self.financial_year == 'january_december':
                    self.date_from = datetime(date.year, 1, 1).strftime("%Y-%m-%d")
                    self.date_to = datetime(date.year, 12, 31).strftime("%Y-%m-%d")
                if self.financial_year == 'april_march':
                    if date.month < 4:
                        self.date_from = datetime(date.year -1, 4, 1).strftime("%Y-%m-%d")
                        self.date_to = datetime(date.year, 3, 31).strftime("%Y-%m-%d")
                    else:
                        self.date_from = datetime(date.year, 4, 1).strftime("%Y-%m-%d")
                        self.date_to = datetime(date.year + 1, 3, 31).strftime("%Y-%m-%d")
                if self.financial_year == 'july_june':
                    if date.month < 7:
                        self.date_from = datetime(date.year -1 , 7, 1).strftime("%Y-%m-%d")
                        self.date_to = datetime(date.year, 6, 30).strftime("%Y-%m-%d")
                    else:
                        self.date_from = datetime(date.year, 7, 1).strftime("%Y-%m-%d")
                        self.date_to = datetime(date.year + 1, 6, 30).strftime("%Y-%m-%d")
            date = (datetime.now() - relativedelta(days=1))
            if self.date_range == 'yesterday':
                self.date_from = date.strftime("%Y-%m-%d")
                self.date_to = date.strftime("%Y-%m-%d")
            date = (datetime.now() - relativedelta(days=7))
            if self.date_range == 'last_week':
                day_today = date - timedelta(days=date.weekday())
                self.date_from = (day_today - timedelta(days=date.weekday())).strftime("%Y-%m-%d")
                self.date_to = (day_today + timedelta(days=6)).strftime("%Y-%m-%d")
            date = (datetime.now() - relativedelta(months=1))
            if self.date_range == 'last_month':
                self.date_from = datetime(date.year, date.month, 1).strftime("%Y-%m-%d")
                self.date_to = datetime(date.year, date.month, calendar.mdays[date.month]).strftime("%Y-%m-%d")
            date = (datetime.now() - relativedelta(months=3))
            if self.date_range == 'last_quarter':
                if int((date.month - 1) / 3) == 0:  # First quarter
                    self.date_from = datetime(date.year, 1, 1).strftime("%Y-%m-%d")
                    self.date_to = datetime(date.year, 3, calendar.mdays[3]).strftime("%Y-%m-%d")
                if int((date.month - 1) / 3) == 1:  # Second quarter
                    self.date_from = datetime(date.year, 4, 1).strftime("%Y-%m-%d")
                    self.date_to = datetime(date.year, 6, calendar.mdays[6]).strftime("%Y-%m-%d")
                if int((date.month - 1) / 3) == 2:  # Third quarter
                    self.date_from = datetime(date.year, 7, 1).strftime("%Y-%m-%d")
                    self.date_to = datetime(date.year, 9, calendar.mdays[9]).strftime("%Y-%m-%d")
                if int((date.month - 1) / 3) == 3:  # Fourth quarter
                    self.date_from = datetime(date.year, 10, 1).strftime("%Y-%m-%d")
                    self.date_to = datetime(date.year, 12, calendar.mdays[12]).strftime("%Y-%m-%d")
            date = (datetime.now() - relativedelta(years=1))
            if self.date_range == 'last_financial_year':
                if self.financial_year == 'january_december':
                    self.date_from = datetime(date.year, 1, 1).strftime("%Y-%m-%d")
                    self.date_to = datetime(date.year, 12, 31).strftime("%Y-%m-%d")
                if self.financial_year == 'april_march':
                    if date.month < 4:
                        self.date_from = datetime(date.year - 1, 4, 1).strftime("%Y-%m-%d")
                        self.date_to = datetime(date.year, 3, 31).strftime("%Y-%m-%d")
                    else:
                        self.date_from = datetime(date.year, 4, 1).strftime("%Y-%m-%d")
                        self.date_to = datetime(date.year + 1, 3, 31).strftime("%Y-%m-%d")
                if self.financial_year == 'july_june':
                    if date.month < 7:
                        self.date_from = datetime(date.year - 1, 7, 1).strftime("%Y-%m-%d")
                        self.date_to = datetime(date.year, 6, 30).strftime("%Y-%m-%d")
                    else:
                        self.date_from = datetime(date.year, 7, 1).strftime("%Y-%m-%d")
                        self.date_to = datetime(date.year + 1, 6, 30).strftime("%Y-%m-%d")

    @api.model
    def _get_default_date_range(self):
        return self.env.company.date_range

    def name_get(self):
        res = []
        for record in self:
            res.append((record.id, 'General Ledger'))
        return res

    financial_year = fields.Selection(
        [('april_march', '1 April to 31 March'),
        ('july_june', '1 july to 30 June'),
        ('january_december', '1 Jan to 31 Dec')],
        string='Financial Year', default=lambda self:self.env.company.financial_year, required=True)

    date_range = fields.Selection(
        [('today', 'Today'),
         ('this_week', 'This Week'),
         ('this_month', 'This Month'),
         ('this_quarter', 'This Quarter'),
         ('this_financial_year', 'This financial Year'),
         ('yesterday', 'Yesterday'),
         ('last_week', 'Last Week'),
         ('last_month', 'Last Month'),
         ('last_quarter', 'Last Quarter'),
         ('last_financial_year', 'Last Financial Year'),
         ('custom', 'Personalizado')],
        string='Date Range', default=_get_default_date_range
    )
    target_moves = fields.Selection(
        [('all_entries', 'All entries'),
         ('posted_only', 'Posted Only')], string='Target Moves',
        default='posted_only', required=True
    )
    sort_accounts_by = fields.Selection(
        [('date', 'Date'), ('journal', 'Journal and Partner')], string='Sort By',
        default='date', required=True
    )
    display_accounts = fields.Selection(
        [('all', 'All'),
         ('balance_not_zero', 'With balance not equal to zero')], string='Display accounts',
        default='balance_not_zero', required=True
    )
    initial_balance = fields.Boolean(
        string='Include Initial Balance', default=True
    )
    include_initial_balance = fields.Selection(
        [
            ('yes', 'Yes'),
            ('no', 'NO')
        ], default='yes', string="Include Initial Balance"
    )
    date_from = fields.Date(
        string='Start date',
    )
    date_to = fields.Date(
        string='End date',
    )
    account_ids = fields.Many2many(
        'account.account', string='Accounts'
    )
    account_tag_ids = fields.Many2many(
        'account.account.tag', string='Account Tags'
    )
    journal_ids = fields.Many2many(
        'account.journal', string='Journals',
    )
    partner_ids = fields.Many2many(
        'res.partner', string='Partners'
    )
    account_group_ids = fields.Many2many(
        'account.group',
        string='Account Groups'
    )
    company_id = fields.Many2one(
        'res.company', string='Company',
        default=lambda self: self.env.company
    )
    currency_id = fields.Many2one(
        'res.currency', string='Currency',
        default=lambda self: self.env.company.currency_id
    )
    include_details = fields.Boolean(
        string='Include Details', default=True
    )
    custom_rounding = fields.Selection([
        ('0', '0'),
        ('1', '1'),
        ('2', '2'),
        ('3', '3'),
        ('4', '4')], string="Custom rounding", default='0', help="0: Not apply custom rounding")
    fiscal_currency = fields.Selection([
        ('no', 'No'),
        ('yes', 'Yes')], string='Fiscal Currency', default='no'
    )
    fiscal_moves = fields.Selection([
        ('no', 'No'),
        ('yes', 'Yes')], string='Fiscal Moves', default='no'
    )
    group_by_groups = fields.Selection([
        ('no', 'No'),
        ('yes', 'Yes')], string='Group by Account Groups', default='no',
        help='If enabled, the report will be grouped by account groups.'
    )

    #@api.model
    #def create(self, vals):
    #    ret = super(InsGeneralLedger, self).sudo().create(vals)
    #    return ret

    #def write(self, vals):
    #    ret = super(InsGeneralLedger, self).write(vals)
    #    return ret

    @api.model
    def get_or_create_wizard(self, active_id=None):
        """
        Devuelve el id del wizard. Si active_id viene, lo usa.
        Si no, crea uno nuevo con sudo() para que usuarios de solo lectura
        puedan continuar sin error de ACL.
        """
        if active_id:
            return active_id
        # sudo() evita el error de permisos en create
        wizard = self.sudo().create({})
        return wizard.id

    def validate_data(self):
        if self.date_from > self.date_to:
            raise ValidationError(_('"Date from" must be less than or equal to "Date to"'))
        return True


    ################################################################################
    ############################# Core Methods Start ###############################
    ################################################################################

    def prepare_where(self, mode='strict'):
        '''
        :param mode: 'strict', 'initial', 'ending'
        :return:
        '''
        where = 'WHERE (1=1) '

        cmpny_ids = self.env.company.ids + self.env.company.child_ids.ids
        where += ' AND l.company_id in %s ' % str(tuple(cmpny_ids) + tuple([0]))

        if self.journal_ids:
            where += ' AND j.id IN %s ' % str(tuple(self.journal_ids.ids) + tuple([0]))
        # if self.analytic_ids:
        #     where += ' AND anl.id IN %s ' % self.analytic_ids.ids
        if self.partner_ids:
            where += ' AND p.id IN %s ' % str(tuple(self.partner_ids.ids) + tuple([0]))
        #if self.company_id:
        #    where += ' AND l.company_id = %s ' % self.company_id.id
        if self.target_moves == 'posted_only':
            where += " AND m.state = 'posted' "

        #(21/03/2026) --> Filtrado solo por movimientos fiscales confirmados.
        if self.fiscal_moves == 'yes':
            where += " AND (l.sale_fiscal_invoice = True OR l.purchase_fiscal_invoice = True) "

        date_from = self.date_from if self.date_from else datetime.now().date()
        date_to = self.date_to if self.date_to else (datetime.now() + timedelta(days=30)).date()
        if mode == 'strict':
            where += ''' AND l.date >= '%s' AND l.date <= '%s' ''' % (date_from, date_to)
        elif mode == 'initial':
            where += ''' AND l.date < '%s' ''' % date_from
        else:
            where += ''' AND l.date <= '%s' ''' % date_to

        return where

    def prepare_from(self):
        sql_from = '''
            FROM account_move_line l
            JOIN account_move m ON (l.move_id=m.id)
            JOIN account_account a ON (l.account_id=a.id)
            --LEFT JOIN account_analytic_account anl ON (l.analytic_account_id=anl.id)
            LEFT JOIN res_currency c ON (l.currency_id=c.id)
            LEFT JOIN res_partner p ON (l.partner_id=p.id)
            JOIN account_journal j ON (l.journal_id=j.id)
        '''
        return sql_from

    def prepare_main_lines(self):
        '''
        It is the method for showing summary details of each accounts. Just basic details to show up
        Three sections,
        1. Initial Balance
        2. Current Balance
        3. Final Balance
        :return:
        '''
        cr = self.env.cr
        account_company_domain = [('company_ids', 'in', self.env.company.ids + self.env.company.parent_ids.ids)]
        if self.account_tag_ids:
            account_company_domain.append(('tag_ids', 'in', self.account_tag_ids.ids))
        if self.account_ids:
            account_company_domain.append(('id', 'in', self.account_ids.ids))

        #_logger.warning(f"'account.account' domain: {account_company_domain}")
        account_ids = self.env['account.account'].search(account_company_domain, order='code asc')

        #(28/02/2026) --> Filtrado por grupos de cuentas si se ha establecido este campo.
        if self.account_group_ids:
            account_ids = account_ids.filtered(lambda aa: aa.group_id.id in self.account_group_ids.ids)

        gl_lines = []
        grouped_data = {}
        for account in account_ids:
            result = {
                'id_list': [],
                'size': 0,
                'debit': 0,
                'credit': 0,
                'balance': 0
            }
            #Current
            #(29/12/2025) --> Se buscan los montos en moneda fiscal o moneda base.
            if self.fiscal_currency == 'no': 
                sql = ('''
                    SELECT
                        array_agg(l.id) AS id_list,
                        COUNT(l.id) AS size,
                        COALESCE(SUM(l.debit),0) AS debit, 
                        COALESCE(SUM(l.credit),0) AS credit, 
                        COALESCE(SUM(l.debit - l.credit),0) AS balance,
                        EXTRACT(HOUR FROM CURRENT_TIME)::TEXT || ':' ||
                        EXTRACT(MINUTE FROM CURRENT_TIME)::TEXT || ':' ||
                        EXTRACT(SECOND FROM CURRENT_TIME)::TEXT || ':' || '%s' AS time_string
                    ''' % str(account.id) + self.prepare_from() + self.prepare_where(mode='strict') +
                       ''' AND l.account_id = %s 
                       ''' % account.id)
            else:
                sql = ('''
                    SELECT
                        array_agg(l.id) AS id_list,
                        COUNT(l.id) AS size,
                        COALESCE(SUM(l.fiscal_debit),0) AS debit, 
                        COALESCE(SUM(l.fiscal_credit),0) AS credit, 
                        COALESCE(SUM(l.fiscal_debit - l.fiscal_credit),0) AS balance,
                        EXTRACT(HOUR FROM CURRENT_TIME)::TEXT || ':' ||
                        EXTRACT(MINUTE FROM CURRENT_TIME)::TEXT || ':' ||
                        EXTRACT(SECOND FROM CURRENT_TIME)::TEXT || ':' || '%s' AS time_string
                    ''' % str(account.id) + self.prepare_from() + self.prepare_where(mode='strict') +
                       ''' AND l.account_id = %s 
                       ''' % account.id)
            cr.execute(sql)
            res = cr.dictfetchone() or {}

            result.update(res)
            # Extra args
            result.update(
                {
                    'account_id': account.id,
                    'account_name': account.name,
                    'account_code': account.code,
                    'currency_id': self.currency_id.id if self.fiscal_currency == 'no' else self.company_id.fiscal_currency_id.id,
                }
            )

            if self.display_accounts == 'balance_not_zero' and self.currency_id.is_zero(result.get('balance')):
                continue

            #_logger.warning(f"GL lines: {result}, Custom rounding: {self.custom_rounding}")
            if int(self.custom_rounding) > 0:
                if result.get('debit', False):
                    result['debit'] = round(float(result.get('debit')),int(self.custom_rounding))
                if result.get('credit', False):
                    result['credit'] = round(float(result.get('credit')),int(self.custom_rounding))
                if result.get('balance', False):
                    result['balance'] = round(float(result.get('balance')),int(self.custom_rounding))

            if self.group_by_groups == 'no':
                gl_lines.append(result)
            else:
                # --- NUEVA LÓGICA DE AGRUPACIÓN (Reemplaza el gl_lines.append(result) original) ---
                # Si no usabas grouped_data, inicialízalo vacío antes del bucle 'for account in account_ids:'
                # grouped_data = {} 
                
                group_id = account.group_id.id if account.group_id else 0
                group_name = account.group_id.name if account.group_id else _('Sin Grupo')
                
                if group_id not in grouped_data:
                    grouped_data[group_id] = {
                        'group_id': group_id,
                        'group_name': group_name,
                        'debit': 0.0,
                        'credit': 0.0,
                        'balance': 0.0,
                        'currency_id': result['currency_id'], # Necesario para el formateo de moneda en JS
                        'accounts': []
                    }
                
                # Agregamos la cuenta al grupo
                grouped_data[group_id]['accounts'].append(result)
                # Sumamos los totales al nivel del grupo
                grouped_data[group_id]['debit'] += float(result.get('debit', 0.0))
                grouped_data[group_id]['credit'] += float(result.get('credit', 0.0))
                grouped_data[group_id]['balance'] += float(result.get('balance', 0.0))

        if self.group_by_groups == 'yes':
            #_logger.warning(f"Grouped data: {grouped_data}")
            # Opcional: Aplicar el custom_rounding también a los totales del grupo
            if int(self.custom_rounding) > 0:
                for g_id, g_data in grouped_data.items():
                    g_data['debit'] = round(g_data['debit'], int(self.custom_rounding))
                    g_data['credit'] = round(g_data['credit'], int(self.custom_rounding))
                    g_data['balance'] = round(g_data['balance'], int(self.custom_rounding))

            # Convertimos el diccionario a una lista para enviarlo al frontend
            gl_lines = list(grouped_data.values())
        return gl_lines

    def prepare_detailed_lines(self, move_line_ids=[], previous_move_line_ids=[], account_id=False):
        cr = self.env.cr
        balance_previous_page = 0
        final_list = []

        # Previous page balance
        if previous_move_line_ids:
            where_current = self.prepare_where(mode='strict') + ' AND l.id in %s ' % str(
                tuple(previous_move_line_ids) + tuple([0]))
            
            #(29/12/2025) --> Se buscan los montos en moneda fiscal o moneda base.
            if self.fiscal_currency == 'no': 
                sql = ('''
                            SELECT
                                COALESCE(SUM(l.debit - l.credit),0) AS balance
                                ''' + self.prepare_from() + where_current +
                    ''' AND l.account_id = %s 
                ''' % account_id)
            else:
                sql = ('''
                            SELECT
                                COALESCE(SUM(l.fiscal_debit - l.fiscal_credit),0) AS balance
                                ''' + self.prepare_from() + where_current +
                    ''' AND l.account_id = %s 
                ''' % account_id)
            cr.execute(sql)
            dt_previous_period = cr.dictfetchone()
            balance_previous_page = dt_previous_period.get('balance') or 0

        # Initial
        if self.include_initial_balance == 'yes':
            where_initial = self.prepare_where(mode='initial')

            #(29/12/2025) --> Se buscan los montos en moneda fiscal o moneda base.
            if self.fiscal_currency == 'no': 
                sql = ('''
                        SELECT
                            'initial' AS ttype,
                            COALESCE(SUM(l.debit),0) AS debit, 
                            COALESCE(SUM(l.credit),0) AS credit, 
                            COALESCE(SUM(l.debit - l.credit),0) AS balance
                            ''' + self.prepare_from() + where_initial +
                            ''' AND l.account_id = %s 
                   ''' % account_id)
            else:
                sql = ('''
                        SELECT
                            'initial' AS ttype,
                            COALESCE(SUM(l.fiscal_debit),0) AS debit, 
                            COALESCE(SUM(l.fiscal_credit),0) AS credit, 
                            COALESCE(SUM(l.fiscal_debit - l.fiscal_credit),0) AS balance
                            ''' + self.prepare_from() + where_initial +
                            ''' AND l.account_id = %s 
                   ''' % account_id)
            cr.execute(sql)
            dt_initial = cr.dictfetchone()
            dt_initial.update({'lid': str(account_id)+'initial'})
            final_list.append(dt_initial)

        # Current
        where_current = self.prepare_where(mode='strict') + ' AND l.id in %s ' % str(tuple(move_line_ids) + tuple([0]))
        
        #(29/12/2025) --> Se buscan los montos en moneda fiscal o moneda base.
        if self.fiscal_currency == 'no': 
            sql = ('''
                    SELECT
                        'strict' AS ttype,
                        l.id AS lid,
                        l.date AS ldate,
                        j.code AS lcode,
                        p.name AS partner_name,
                        m.name AS move_name,
                        m.ref AS move_ref,
                        m.id AS move_id,
                        l.name AS lname,
                        l.debit AS debit,
                        l.credit AS credit,
                        (l.debit - l.credit) AS balance
                        ''' + self.prepare_from() + where_current +
                        ''' AND l.account_id = %s 
                        GROUP BY
                            l.date, l.id, m.id ,j.code, p.name, m.name, m.ref, l.name, l.debit, l.credit
                        ORDER BY l.date
                    ''' % account_id)
        else:
            sql = ('''
                    SELECT
                        'strict' AS ttype,
                        l.id AS lid,
                        l.date AS ldate,
                        j.code AS lcode,
                        p.name AS partner_name,
                        m.name AS move_name,
                        m.ref AS move_ref,
                        m.id AS move_id,
                        l.name AS lname,
                        l.fiscal_debit AS debit,
                        l.fiscal_credit AS credit,
                        (l.fiscal_debit - l.fiscal_credit) AS balance
                        ''' + self.prepare_from() + where_current +
                        ''' AND l.account_id = %s 
                        GROUP BY
                            l.date, l.id, m.id ,j.code, p.name, m.name, m.ref, l.name, l.fiscal_debit, l.fiscal_credit
                        ORDER BY l.date
                    ''' % account_id)
        cr.execute(sql)
        final_list += cr.dictfetchall()

        # Ending
        if self.include_initial_balance == 'yes':
            where_ending = self.prepare_where(mode='ending')

            #(29/12/2025) --> Se buscan los montos en moneda fiscal o moneda base.
            if self.fiscal_currency == 'no': 
                sql = ('''
                        SELECT
                            'ending' AS ttype,
                            COALESCE(SUM(l.debit),0) AS debit, 
                            COALESCE(SUM(l.credit),0) AS credit, 
                            COALESCE(SUM(l.debit - l.credit),0) AS balance
                            ''' + self.prepare_from() + where_ending +
                            ''' AND l.account_id = %s 
                        ''' % account_id)
            else:
                sql = ('''
                        SELECT
                            'ending' AS ttype,
                            COALESCE(SUM(l.fiscal_debit),0) AS debit, 
                            COALESCE(SUM(l.fiscal_credit),0) AS credit, 
                            COALESCE(SUM(l.fiscal_debit - l.fiscal_credit),0) AS balance
                            ''' + self.prepare_from() + where_ending +
                            ''' AND l.account_id = %s 
                        ''' % account_id)
            cr.execute(sql)
            dt_ending = cr.dictfetchone()
            dt_ending.update({'lid': str(account_id) + 'ending'})
            final_list.append(dt_ending)

        #_logger.warning(f"Final list: {final_list}, Balance previous page: {balance_previous_page}")

        #(28/02/2026) --> Los débitos y créditos en None se convierten en 0.0
        for item in final_list:
            if item.get('debit') == None:
                item['debit'] = 0.0
            if item.get('credit') == None:
                item['credit'] = 0.0
                
        fdata = self.prepare_nunning_balance(final_list, balance_previous_page)
        return fdata

    def prepare_nunning_balance(self, data=[], balance_previous_page=0):
        initial_balance = balance_previous_page
        for dt in data:
            if dt.get('ttype') == 'initial':
                #(29/12/2025) --> Si no se muestra el balance se realiza el calculo del debit - credit
                if dt.get('balance'):
                    initial_balance += dt.get('balance')
                else:
                    debit = dt.get('debit') if dt.get('debit') != None else 0
                    credit = dt.get('credit') if dt.get('credit') != None else 0
                    initial_balance += debit - credit
            if dt.get('ttype') == 'strict':
                #(29/12/2025) --> Si no se muestra el balance se realiza el calculo del debit - credit
                if dt.get('balance'):
                    initial_balance += dt.get('balance')
                else:
                    debit = dt.get('debit') if dt.get('debit') != None else 0
                    credit = dt.get('credit') if dt.get('credit') != None else 0
                    initial_balance += debit - credit
                dt['balance'] = initial_balance
        return data

    def prepare_values_for_component(self):
        self.onchange_date_range()
        model_id = self.env['ir.model'].sudo().search([('model', '=', 'ins.general.ledger')], limit=1)

        date_range = {'choices': [], 'selectedValue': {'value': self.date_range}}
        target_moves = {'choices': [], 'selectedValue': {'value': self.target_moves}}
        display_accounts = {'choices': [], 'selectedValue': {'value': self.display_accounts}}
        include_initial_balance = {'choices': [], 'selectedValue': {'value': self.include_initial_balance}}
        custom_rounding = {'choices': [], 'selectedValue': {'value': self.custom_rounding}}
        fiscal_currency = {'choices': [], 'selectedValue': {'value': self.fiscal_currency}}
        fiscal_moves = {'choices': [], 'selectedValue': {'value': self.fiscal_moves}}
        group_by_groups = {'choices': [], 'selectedValue': {'value': self.group_by_groups}}

        for field in model_id.field_id:
            if field.name == 'date_range':
                date_range['choices'] = [{'value': a.value, 'label': a.name} for a in field.selection_ids]
            if field.name == 'target_moves':
                target_moves['choices'] = [{'value': a.value, 'label': a.name} for a in field.selection_ids]
            if field.name == 'display_accounts':
                display_accounts['choices'] = [{'value': a.value, 'label': a.name} for a in field.selection_ids]
            if field.name == 'include_initial_balance':
                include_initial_balance['choices'] = [{'value': a.value, 'label': a.name} for a in field.selection_ids]
            if field.name == 'custom_rounding':
                custom_rounding['choices'] = [{'value': a.value, 'label': a.name} for a in field.selection_ids]
            if field.name == 'fiscal_currency':
                fiscal_currency['choices'] = [{'value': a.value, 'label': a.name} for a in field.selection_ids]
            if field.name == 'fiscal_moves':
                fiscal_moves['choices'] = [{'value': a.value, 'label': a.name} for a in field.selection_ids]
            if field.name == 'group_by_groups':
                group_by_groups['choices'] = [{'value': a.value, 'label': a.name} for a in field.selection_ids]

        #(29/12/2025) --> Se busca aplicar redondeo personalizado a los valores que se van a
        #                 mostrar en cada reporte dinámico.
        values_to_check = {
            'defaultAccountValues': [{'value': a.id, 'label': a.name, 'code': a.code} for a in self.account_ids],
            'defaultJournalValues': [{'value': a.id, 'label': a.name, 'code': a.code} for a in self.journal_ids],
            'defaultPartnerValues': [{'value': a.id, 'label': a.name} for a in self.partner_ids],
            'defaultAccountTagValues': [{'value': a.id, 'label': a.name} for a in self.account_tag_ids],
            'defaultAccountGroupValues': [{'value': a.id, 'label': a.name} for a in self.account_group_ids],
            'date_from': self.date_from,
            'date_to': self.date_to,
            'date_range': date_range,
            'target_moves': target_moves,
            'custom_rounding': custom_rounding,
            'fiscal_currency': fiscal_currency,
            'fiscal_moves': fiscal_moves,
            'group_by_groups': group_by_groups,
            'include_initial_balance': include_initial_balance,
            'display_accounts': display_accounts
        }

        #_logger.warning(f"Values to return: {values_to_check}")

        return {
            'defaultAccountValues': [{'value': a.id, 'label': a.name, 'code': a.code} for a in self.account_ids],
            'defaultJournalValues': [{'value': a.id, 'label': a.name, 'code': a.code} for a in self.journal_ids],
            'defaultPartnerValues': [{'value': a.id, 'label': a.name} for a in self.partner_ids],
            'defaultAccountTagValues': [{'value': a.id, 'label': a.name} for a in self.account_tag_ids],
            'defaultAccountGroupValues': [{'value': a.id, 'label': a.name} for a in self.account_group_ids],
            'date_from': self.date_from,
            'date_to': self.date_to,
            'date_range': date_range,
            'target_moves': target_moves,
            'custom_rounding': custom_rounding,
            'fiscal_currency': fiscal_currency,
            'fiscal_moves': fiscal_moves,
            'group_by_groups': group_by_groups,
            'include_initial_balance': include_initial_balance,
            'display_accounts': display_accounts
        }

    def update_values_from_component(self, vals):
        update_dict = {}
        model_id = self.env['ir.model'].sudo().search([('model', '=', 'ins.general.ledger')], limit=1)
        for field in model_id.field_id:
            if field.name in vals.keys():
                if field.ttype == 'many2many':
                    if vals[field.name]:
                        update_dict.update({field.name: [int(a['value']) for a in vals[field.name]]})
                    else:
                        update_dict.update({field.name: [(5,)]})
                if field.ttype == 'selection':
                    update_dict.update({field.name: vals[field.name]['selectedValue']['value']})
                if field.ttype == 'date':
                    update_dict.update({field.name: vals[field.name]})

        #_logger.warning(f"Values to write: {update_dict}")
        self.sudo().write(update_dict)
        self.onchange_date_range()
        return self.prepare_main_lines()
        # Query the account details and share here..

    ################################################################################
    ############################# Core Methods END #################################
    ################################################################################

    def action_pdf(self):
        return self.env.ref(
            'account_dynamic_reports'
            '.action_print_general_ledger').with_context(landscape=True).report_action(
                self, data={})

    def action_view(self):
        res = {
            'type': 'ir.actions.client',
            'name': 'GL View',
            'tag': 'account_dynamic_reports.action_general_ledger',
            'context': {'wizard_id': self.id},
            'params': {
                'wizard_id': self.id
            }
        }
        return res

    def action_xlsx(self):
        data = self.read()[0]
        # Initialize
        #############################################################
        output = io.BytesIO()
        workbook = xlsxwriter.Workbook(output, {'in_memory': True})
        sheet = workbook.add_worksheet('General Ledger')
        sheet.set_zoom(95)
        sheet_2 = workbook.add_worksheet('Filters')
        sheet_2.protect()

        # Get record and data
        record = self.env['ins.general.ledger'].browse(data.get('id', [])) or False

        filter = record.prepare_values_for_component()
        account_lines = record.prepare_main_lines()

        # Formats
        ############################################################
        sheet.set_column(0, 0, 18)
        sheet.set_column(1, 1, 12)
        sheet.set_column(2, 2, 35)
        sheet.set_column(3, 3, 22)
        sheet.set_column(4, 4, 13)
        sheet.set_column(5, 5, 13)
        sheet.set_column(6, 6, 13)

        sheet_2.set_column(0, 0, 35)
        sheet_2.set_column(1, 1, 25)
        sheet_2.set_column(2, 2, 25)
        sheet_2.set_column(3, 3, 25)
        sheet_2.set_column(4, 4, 25)
        sheet_2.set_column(5, 5, 25)
        sheet_2.set_column(6, 6, 25)

        sheet.freeze_panes(4, 0)

        sheet.screen_gridlines = False
        sheet_2.screen_gridlines = False

        format_title = workbook.add_format({
            'bold': True,
            'align': 'center',
            'font_size': 12,
            'font': 'Arial',
            'border': False
        })
        format_header = workbook.add_format({
            'bold': True,
            'font_size': 10,
            'font': 'Arial',
            'align': 'center',
            # 'border': True
        })
        content_header = workbook.add_format({
            'bold': False,
            'font_size': 10,
            'align': 'center',
            'font': 'Arial',
            'border': True,
            'text_wrap': True,
        })
        content_header_date = workbook.add_format({
            'bold': False,
            'font_size': 10,
            'border': True,
            'align': 'center',
            'font': 'Arial',
        })
        line_header = workbook.add_format({
            'bold': True,
            'font_size': 10,
            'align': 'center',
            'top': True,
            'font': 'Arial',
            'bottom': True,
        })
        line_header_left = workbook.add_format({
            'bold': True,
            'font_size': 10,
            'align': 'left',
            'top': True,
            'font': 'Arial',
            'bottom': True,
        })
        line_header_light = workbook.add_format({
            'bold': False,
            'font_size': 10,
            'align': 'center',
            # 'top': True,
            # 'bottom': True,
            'font': 'Arial',
            'text_wrap': True,
            #'valign': 'top'
        })
        line_header_light_date = workbook.add_format({
            'bold': False,
            'font_size': 10,
            # 'top': True,
            # 'bottom': True,
            'font': 'Arial',
            'align': 'center',
        })
        line_header_light_initial = workbook.add_format({
            'italic': True,
            'font_size': 10,
            'align': 'center',
            'font': 'Arial',
            'bottom': True,
            'text_wrap': True,
            'valign': 'top'
        })
        line_header_light_initial_bold = workbook.add_format({
            'bold': True,
            'italic': True,
            'font_size': 10,
            'align': 'center',
            'top': True,
            'font': 'Arial',
            'text_wrap': True,
            'valign': 'top'
        })
        line_header_light_ending = workbook.add_format({
            'italic': True,
            'font_size': 10,
            'align': 'center',
            'top': True,
            'font': 'Arial',
            'text_wrap': True,
            'valign': 'top'
        })
        line_header_light_ending_bold = workbook.add_format({
            'bold': True,
            'italic': True,
            'font_size': 10,
            'align': 'center',
            'top': True,
            'font': 'Arial',
            'text_wrap': True,
            'valign': 'top'
        })

        lang = self.env.user.lang
        lang_id = self.env['res.lang'].search([('code', '=', lang)])[0]
        currency_id = self.env.company.currency_id
        line_header.num_format = currency_id.excel_format
        line_header_light.num_format = currency_id.excel_format
        line_header_light_initial.num_format = currency_id.excel_format
        line_header_light_ending.num_format = currency_id.excel_format
        line_header_light_date.num_format = DATE_DICT.get(lang_id.date_format, 'dd/mm/yyyy')
        content_header_date.num_format = DATE_DICT.get(lang_id.date_format, 'dd/mm/yyyy')

        # Write data
        ################################################################
        row_pos_2 = 0
        row_pos = 0
        sheet.merge_range(0, 0, 0, 8, 'General Ledger' + ' - ' + data['company_id'][1], format_title)

        # Write filters
        sheet_2.write(row_pos_2, 0, _('Date from'),format_header)
        datestring = fields.Date.from_string(str(filter['date_from'])).strftime(lang_id.date_format)
        sheet_2.write(row_pos_2, 1, datestring or '', content_header_date)
        row_pos_2 += 1
        sheet_2.write(row_pos_2, 0, _('Date to'),format_header)
        datestring = fields.Date.from_string(str(filter['date_to'])).strftime(lang_id.date_format)
        sheet_2.write(row_pos_2, 1, datestring or '',content_header_date)
        row_pos_2 += 1
        sheet_2.write(row_pos_2, 0, _('Target moves'), format_header)
        for choice in filter['target_moves']['choices']:
            if choice['value'] == filter['target_moves']['selectedValue']['value']:
                sheet_2.write(row_pos_2, 1, choice['label'], content_header)
        row_pos_2 += 1
        sheet_2.write(row_pos_2, 0, _('Display accounts'),format_header)
        for choice in filter['display_accounts']['choices']:
            if choice['value'] == filter['display_accounts']['selectedValue']['value']:
                sheet_2.write(row_pos_2, 1, choice['label'], content_header)
        row_pos_2 += 1
        sheet_2.write(row_pos_2, 0, _('Initial Balance'),format_header)
        for choice in filter['include_initial_balance']['choices']:
            if choice['value'] == filter['include_initial_balance']['selectedValue']['value']:
                sheet_2.write(row_pos_2, 1, choice['label'], content_header)
        row_pos_2 += 1
        row_pos_2 += 2
        sheet_2.write(row_pos_2, 0, _('Journals'),format_header)
        j_list = ', '.join([lt['code'] or '' for lt in filter.get('defaultJournalValues')])
        sheet_2.write(row_pos_2, 1, j_list,content_header)
        row_pos_2 += 1
        sheet_2.write(row_pos_2, 0, _('Partners'),format_header)
        p_list = ', '.join([lt['label'] or '' for lt in filter.get('defaultPartnerValues')])
        sheet_2.write(row_pos_2, 1, p_list,content_header)
        row_pos_2 += 1
        sheet_2.write(row_pos_2, 0, _('Accounts'),format_header)
        a_list = ', '.join([lt['code'] or '' for lt in filter.get('defaultAccountValues')])
        sheet_2.write(row_pos_2, 1, a_list, content_header)
        row_pos_2 += 1
        sheet_2.write(row_pos_2, 0, _('Account Tags'),format_header)
        a_list = ', '.join([lt['label'] or '' for lt in filter.get('defaultAccountTagValues')])
        sheet_2.write(row_pos_2, 1, a_list, content_header)
        row_pos_2 += 1
        sheet_2.write(row_pos_2, 0, _('Account Groups'), format_header)
        a_list = ', '.join([lt['label'] or '' for lt in filter.get('defaultAccountGroupValues', [])])
        sheet_2.write(row_pos_2, 1, a_list, content_header)

        # Write Ledger details
        row_pos += 3
        sheet.write_string(row_pos, 0, _('Move'), format_header)
        sheet.write_string(row_pos, 1, _('Date'), format_header)
        sheet.write_string(row_pos, 2, _('Communication'), format_header)
        sheet.write_string(row_pos, 3, _('Partner'), format_header)
        sheet.write_string(row_pos, 4, _('Debit'), format_header)
        sheet.write_string(row_pos, 5, _('Credit'), format_header)
        sheet.write_string(row_pos, 6, _('Balance'), format_header)

        if account_lines:
            for line in account_lines:
                row_pos += 1
                sheet.merge_range(row_pos, 0, row_pos, 3, '            ' + line.get('account_code') + ' - ' + line.get('account_name'), line_header_left)
                sheet.write(row_pos, 4, float(line.get('debit') if not line.get('debit') == None else 0.0), line_header)
                sheet.write(row_pos, 5, float(line.get('credit') if not line.get('credit') == None else 0.0), line_header)
                sheet.write(row_pos, 6, float(line.get('balance')), line_header)

                #_logger.warning(f"ID list: {line.get('id_list')} Account ID: {line.get('account_id')}")
                if not line.get('id_list') == None and not line.get('id_list') == False:
                    sub_lines = record.prepare_detailed_lines(line.get('id_list'), [], line.get('account_id'))
                    #_logger.warning(f"Sub lines: {sub_lines}")
                    for sub_line in sub_lines:
                        if sub_line.get('ttype') == 'initial':
                            row_pos += 1
                            sheet.write(row_pos, 3, 'Initial Balance', line_header_light_ending_bold)
                            sheet.write(row_pos, 4, float(sub_line.get('debit') if not sub_line.get('debit') == None else 0.0), line_header_light_initial)
                            sheet.write(row_pos, 5, float(sub_line.get('credit') if not sub_line.get('credit') == None else 0.0), line_header_light_initial)
                            sheet.write(row_pos, 6, float(sub_line.get('balance')), line_header_light_initial)
                        elif sub_line.get('ttype') == 'strict':
                            row_pos += 1
                            #_logger.warning(f"Move name #1: {sub_line.get('move_name')}")
                            #line_name = sub_line.get('lname') if sub_line.get('lname', False) else sub_line.get('move_ref', '-')
                            line_name = ''
                            if sub_line.get('lname') not in [None, False] and sub_line.get('move_ref') not in [None, False]:
                                #line_name = f"{sub_line.get('lname', '')} {sub_line.get('move_ref', '')}"
                                line_name = f"{sub_line.get('lname', '')}"
                            elif sub_line.get('lname') not in [None, False]:
                                line_name = sub_line.get('lname')
                            elif sub_line.get('move_ref') not in [None, False]:
                                line_name = sub_line.get('move_ref')
                            else:
                                line_name = f"Sin descripción o referencia"

                            sheet.write(row_pos, 0, str(sub_line.get('move_name')), line_header_light)
                            datestring = fields.Date.from_string(str(sub_line.get('ldate')).strip()).strftime(lang_id.date_format)
                            sheet.write(row_pos, 1, datestring, line_header_light_date)
                            sheet.write(row_pos, 2, line_name, line_header_light)
                            sheet.write(row_pos, 3, sub_line.get('partner_name') or '', line_header_light)
                            sheet.write(row_pos, 4, float(sub_line.get('debit') if not sub_line.get('debit') == None else 0.0),line_header_light)
                            sheet.write(row_pos, 5, float(sub_line.get('credit') if not sub_line.get('credit') == None else 0.0),line_header_light)
                            sheet.write(row_pos, 6, float(sub_line.get('balance')),line_header_light)
                        else: # Ending Balance
                            row_pos += 1
                            sheet.write(row_pos, 3, 'Ending Balance', line_header_light_ending_bold)
                            sheet.write(row_pos, 4, float(sub_line.get('debit') if not sub_line.get('debit') == None else 0.0), line_header_light_ending)
                            sheet.write(row_pos, 5, float(sub_line.get('credit') if not sub_line.get('credit') == None else 0.0), line_header_light_ending)
                            sheet.write(row_pos, 6, float(sub_line.get('balance')), line_header_light_ending)

        # Close and return
        #################################################################
        workbook.close()
        output.seek(0)
        result = base64.b64encode(output.read())

        report_id = self.env['common.xlsx.out'].sudo().create({'filedata': result, 'filename': 'GL.xlsx'})
        return {
            'type': 'ir.actions.act_url',
            'url': '/web/binary/download_document?model=common.xlsx.out&field=filedata&id=%s&filename=%s.xlsx' % (
            report_id.id, 'General Ledger'),
            'target': 'new',
        }

        output.close()
    
    def action_xlsx_libro_mayor_bvc(self):
        """
        Libro Mayor con formato del cliente:
        | CUENTA | NOMBRE DE LA CUENTA | SALDO ANTERIOR | DEBITO | CREDITO | SALDO ACTUAL |

        Compatible con Odoo 17 / 18 / 19:
        - `code` de la cuenta se obtiene vía ORM (company-dependent, tabla account_code_mapping).
        - `name` se obtiene vía ORM (campo traducido JSONB).
        - En SQL solo se agregan importes por account_id.
        """
        self.ensure_one()
        self.onchange_date_range()

        date_from = self.date_from or date(1900, 1, 1)
        date_to = self.date_to or date.today()

        cr = self.env.cr
        cmpny_ids = self.env.company.ids + self.env.company.child_ids.ids

        # ---------- WHERE ----------
        where_parts = ["l.company_id IN %s" % (str(tuple(cmpny_ids) + (0,)),)]
        if self.target_moves == 'posted_only':
            where_parts.append("m.state = 'posted'")
        if self.journal_ids:
            where_parts.append("j.id IN %s" % (str(tuple(self.journal_ids.ids) + (0,)),))
        if self.partner_ids:
            where_parts.append("p.id IN %s" % (str(tuple(self.partner_ids.ids) + (0,)),))
        if self.account_ids:
            where_parts.append("a.id IN %s" % (str(tuple(self.account_ids.ids) + (0,)),))

        # Filtro por grupos de cuenta: se resuelve con ORM porque account.group no
        # está en la SQL base y necesitamos los ids reales de las cuentas.
        if self.account_group_ids:
            grouped_accounts = self.env['account.account'].search([
                ('group_id', 'in', self.account_group_ids.ids)
            ])
            allowed_ids = grouped_accounts.ids or [0]
            where_parts.append("a.id IN %s" % (str(tuple(allowed_ids)),))

        where_clause = " AND ".join(where_parts)

        # ---------- Moneda fiscal vs base ----------
        if self.fiscal_currency == 'yes':
            debit_col = 'l.fiscal_debit'
            credit_col = 'l.fiscal_credit'
        else:
            debit_col = 'l.debit'
            credit_col = 'l.credit'

        # ---------- SQL: solo agregados por cuenta ----------
        sql = """
            SELECT
                a.id AS account_id,
                COALESCE(SUM(CASE WHEN l.date <  %s THEN ({d} - {c}) ELSE 0 END), 0) AS saldo_anterior,
                COALESCE(SUM(CASE WHEN l.date >= %s AND l.date <= %s THEN {d} ELSE 0 END), 0) AS debito,
                COALESCE(SUM(CASE WHEN l.date >= %s AND l.date <= %s THEN {c} ELSE 0 END), 0) AS credito
            FROM account_move_line l
            JOIN account_move    m ON (l.move_id    = m.id)
            JOIN account_account a ON (l.account_id = a.id)
            JOIN account_journal j ON (l.journal_id = j.id)
            LEFT JOIN res_partner p ON (l.partner_id = p.id)
            WHERE {where}
            AND l.date <= %s
            GROUP BY a.id
        """.format(d=debit_col, c=credit_col, where=where_clause)

        params = (date_from, date_from, date_to, date_from, date_to, date_to)
        cr.execute(sql, params)
        rows = cr.dictfetchall()

        # ---------- Enriquecer code + name vía ORM ----------
        accounts_map = {}
        if rows:
            acc_ids = [r['account_id'] for r in rows]
            accounts = self.env['account.account'].browse(acc_ids)
            for acc in accounts:
                accounts_map[acc.id] = {
                    'code': acc.code or '',
                    'name': acc.name or '',
                }

        # ---------- Armar filas finales ----------
        data_rows = []
        for r in rows:
            info = accounts_map.get(r['account_id'], {})
            sa = float(r.get('saldo_anterior') or 0.0)
            d  = float(r.get('debito') or 0.0)
            c  = float(r.get('credito') or 0.0)
            sac = sa + d - c

            if self.display_accounts == 'balance_not_zero':
                if abs(sa) < 0.005 and abs(d) < 0.005 and abs(c) < 0.005:
                    continue

            data_rows.append({
                'code': info.get('code', ''),
                'name': info.get('name', ''),
                'sa': sa, 'd': d, 'c': c, 'sac': sac,
            })

        # Orden alfabético por código (respeta el "ORDER BY code asc" del wizard)
        data_rows.sort(key=lambda x: (x['code'] or ''))

        # ---------- Excel ----------
        output = io.BytesIO()
        workbook = xlsxwriter.Workbook(output, {'in_memory': True})
        sheet = workbook.add_worksheet('Libro Mayor')
        sheet.screen_gridlines = False
        sheet.set_zoom(95)

        sheet.set_column('A:A', 14)
        sheet.set_column('B:B', 45)
        sheet.set_column('C:C', 20)
        sheet.set_column('D:D', 20)
        sheet.set_column('E:E', 20)
        sheet.set_column('F:F', 20)

        currency = self.env.company.currency_id
        num_format = currency.excel_format or '#,##0.00'

        fmt_title = workbook.add_format({
            'bold': True, 'font_size': 12, 'align': 'center',
            'font': 'Arial', 'valign': 'vcenter',
        })
        fmt_header = workbook.add_format({
            'bold': True, 'font_size': 10, 'font': 'Arial',
            'align': 'center', 'valign': 'vcenter',
            'border': 1, 'bg_color': '#D9D9D9', 'text_wrap': True,
        })
        fmt_code = workbook.add_format({
            'font_size': 10, 'font': 'Arial',
            'align': 'center', 'border': 1,
        })
        fmt_text = workbook.add_format({
            'font_size': 10, 'font': 'Arial',
            'align': 'left', 'border': 1,
        })
        fmt_num = workbook.add_format({
            'font_size': 10, 'font': 'Arial',
            'align': 'right', 'border': 1, 'num_format': num_format,
        })
        fmt_total_label = workbook.add_format({
            'bold': True, 'font_size': 10, 'font': 'Arial',
            'align': 'right', 'border': 1, 'bg_color': '#D9D9D9',
        })
        fmt_total_num = workbook.add_format({
            'bold': True, 'font_size': 10, 'font': 'Arial',
            'align': 'right', 'border': 1,
            'bg_color': '#D9D9D9', 'num_format': num_format,
        })

        sheet.merge_range('A1:F1', 'LIBRO MAYOR', fmt_title)
        sheet.merge_range('A2:F2', 'AL %s' % date_to.strftime('%d/%m/%Y'), fmt_title)

        headers = ['CUENTA', 'NOMBRE DE LA CUENTA', 'SALDO ANTERIOR',
                'DEBITO', 'CREDITO', 'SALDO ACTUAL']
        for col, h in enumerate(headers):
            sheet.write(3, col, h, fmt_header)
        sheet.set_row(3, 28)

        row = 4
        t_sa = t_d = t_c = t_sac = 0.0

        for r in data_rows:
            sheet.write(row, 0, r['code'], fmt_code)
            sheet.write(row, 1, r['name'], fmt_text)
            sheet.write(row, 2, r['sa'],  fmt_num)
            sheet.write(row, 3, r['d'],   fmt_num)
            sheet.write(row, 4, r['c'],   fmt_num)
            sheet.write(row, 5, r['sac'], fmt_num)

            t_sa  += r['sa']
            t_d   += r['d']
            t_c   += r['c']
            t_sac += r['sac']
            row += 1

        sheet.merge_range(row, 0, row, 1, 'TOTALES', fmt_total_label)
        sheet.write(row, 2, t_sa,  fmt_total_num)
        sheet.write(row, 3, t_d,   fmt_total_num)
        sheet.write(row, 4, t_c,   fmt_total_num)
        sheet.write(row, 5, t_sac, fmt_total_num)

        workbook.close()
        output.seek(0)
        result = base64.b64encode(output.read())
        output.close()

        report_id = self.env['common.xlsx.out'].sudo().create({
            'filedata': result,
            'filename': 'Libro_Mayor.xlsx',
        })
        return {
            'type': 'ir.actions.act_url',
            'url': '/web/binary/download_document?model=common.xlsx.out'
                '&field=filedata&id=%s&filename=%s.xlsx' % (report_id.id, 'Libro Mayor'),
            'target': 'new',
        }