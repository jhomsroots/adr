/** @odoo-module **/

import { registry } from '@web/core/registry';
import { loadJS } from "@web/core/assets";
import { _t } from "@web/core/l10n/translation";
import { parseDate, formatDate } from "@web/core/l10n/dates";
import { formatFloat, formatFloatTime, formatMonetary } from "@web/views/fields/formatters";
import {
    Component,
    EventBus,
    onWillStart,
    onMounted,
    status,
    useEffect,
    useExternalListener,
    useRef,
    useState,
} from "@odoo/owl";
import { useService,  } from "@web/core/utils/hooks";
import { PycusFilters } from "../pycus_filters/pycus_filters";

export class PycusGeneralLedgerFilters extends PycusFilters {
    setup(){
        super.setup();
        //this.state.defaultCompanyValues = this.props.filterValues.defaultCompanyValues;
        this.state.include_initial_balance = {
                choices: [],
                selectedValue: {}
            };
        this.state.target_moves = {
                choices: [],
                selectedValue: {}
            };
        this.state.display_accounts = {
                choices: [],
                selectedValue: {}
            }
        this.state.custom_rounding = {
                choices: [],
                selectedValue: {}
            }
        this.state.fiscal_currency = {
                choices: [],
                selectedValue: {}
            }
        this.state.fiscal_moves = {
                choices: [],
                selectedValue: {}
            }
        this.state.group_by_groups = {
                choices: [],
                selectedValue: {}
            }

        onMounted(() => {
            this.state.target_moves = this.props.filterValues.target_moves
            this.state.include_initial_balance = this.props.filterValues.include_initial_balance
            this.state.display_accounts = this.props.filterValues.display_accounts
            this.state.custom_rounding = this.props.filterValues.custom_rounding
            this.state.fiscal_currency = this.props.filterValues.fiscal_currency
            this.state.fiscal_moves = this.props.filterValues.fiscal_moves
            this.state.group_by_groups = this.props.filterValues.group_by_groups
        });

        this.handleTargetMovesSelect = async (val) => {
            this.state.target_moves.selectedValue.value = val
            this.props.updateValues(this)
        }

        this.handleInitialBalanceSelect = async (val) => {
            this.state.include_initial_balance.selectedValue.value = val
            this.props.updateValues(this)
        }

        this.handleDisplayAccountsSelect = async (val) => {
            this.state.display_accounts.selectedValue.value = val
            this.props.updateValues(this)
        }

        this.handleCustomRoundingSelect = async (val) => {
            this.state.custom_rounding.selectedValue.value = val
            this.props.updateValues(this)
        }

        this.handleFiscalCurrencySelect = async (val) => {
            this.state.fiscal_currency.selectedValue.value = val
            this.props.updateValues(this)
        }

        this.handleFiscalMovesSelect = async (val) => {
            this.state.fiscal_moves.selectedValue.value = val
            this.props.updateValues(this)
        }

        // Grupos de cuentas
        this.state.defaultAccountGroupValues = this.props.filterValues.defaultAccountGroupValues || [];
        this.state.account_group_ids = [];

        this.selectedAccountGroups = (vals) => {
            this.state.account_group_ids = vals;
            this.props.updateValues(this);
        };
        
        this.onGroupByGroupsChange = async (val) => {
            this.state.group_by_groups.selectedValue.value = val
            this.props.updateValues(this)
        }
    }

//    selectedCompanies(vals) {
//        this.state.company_ids = vals
//        this.props.updateValues(this)
//    }
}
PycusGeneralLedgerFilters.template = 'account_dynamic_reports.PycusGeneralLedgerFilters';