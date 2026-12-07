/** @odoo-module **/

import { Component, useState } from "@odoo/owl";
import { formatMonetary } from "@web/views/fields/formatters";
import { PycusGeneralLedgerLine } from "../pycus_general_ledger/pycus_general_ledger_line"; // Ajusta la ruta si es necesario

export class PycusGeneralLedgerGroupLine extends Component {
    setup() {
        this.state = useState({
            expanded: false,
        });
    }

    toggleGroup() {
        this.state.expanded = !this.state.expanded;
    }

    formatFieldMonetary(value) {
        if (!value) {
            value = 0;
        }
        return formatMonetary(value, { currencyId: this.props.group.currency_id });
    }
}
PycusGeneralLedgerGroupLine.components = { PycusGeneralLedgerLine };
PycusGeneralLedgerGroupLine.template = 'account_dynamic_reports.generalLedgerGroupLine';