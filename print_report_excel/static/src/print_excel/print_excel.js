import { makeContext } from "@web/core/context";
import { _t } from "@web/core/l10n/translation";
import { download } from "@web/core/network/download";
import { registry } from "@web/core/registry";
import { user } from "@web/core/user";
import { patch } from "@web/core/utils/patch";
import { ActionMenus } from "@web/search/action_menus/action_menus";
import { session } from "@web/session";
import { getReportUrl } from "@web/webclient/actions/reports/utils";

// Context key telling the report handler below to download the Excel version.
export const EXCEL_EXPORT_KEY = "print_report_excel";

// Reports rendered from HTML convert to Excel; plain-text reports do not.
function isHtmlBasedReport(action) {
    return action.report_type?.startsWith("qweb-pdf") || action.report_type === "qweb-html";
}

patch(ActionMenus.prototype, {
    async loadAvailablePrintItems() {
        const items = await super.loadAvailablePrintItems();
        // Print items only know their report's name: its type is known once it is loaded,
        // when the item is clicked (see downloadExcelReport).
        return items.flatMap((item) => {
            if (!item.action) {
                return [item];
            }
            return [
                item,
                {
                    ...item,
                    action: { ...item.action, excelExport: true },
                    description: _t("%s (Excel)", item.description),
                    key: `${item.key}_excel`,
                },
            ];
        });
    },

    async executeAction(action) {
        if (!action.excelExport) {
            return super.executeAction(action);
        }
        // Same as the original, with the context key that selects the Excel version.
        let activeIds = this.props.getActiveIds();
        if (this.props.isDomainSelected) {
            activeIds = await this.orm.search(this.props.resModel, this.props.domain, {
                limit: session.active_ids_limit,
                context: this.props.context,
            });
        }
        const activeIdsContext = {
            active_id: activeIds[0],
            active_ids: activeIds,
            active_model: this.props.resModel,
            [EXCEL_EXPORT_KEY]: true,
        };
        if (this.props.domain) {
            activeIdsContext.active_domain = this.props.domain;
        }
        const context = makeContext([this.props.context, activeIdsContext]);
        return this.actionService.doAction(action.id, {
            additionalContext: context,
            onClose: this.props.onActionExecuted,
        });
    },
});

async function downloadExcelReport(action, options, env) {
    if (!action.context?.[EXCEL_EXPORT_KEY]) {
        return false;
    }
    if (!isHtmlBasedReport(action)) {
        env.services.notification.add(_t("This report has no Excel version: %s", action.name), {
            type: "warning",
        });
        return true;
    }
    const { [EXCEL_EXPORT_KEY]: _excel, ...context } = { ...user.context, ...action.context };
    const reportAction = { ...action, context };
    env.services.ui.block();
    try {
        await download({
            url: "/report/download",
            data: {
                data: JSON.stringify([getReportUrl(reportAction, "xlsx"), "xlsx"]),
                context: JSON.stringify(context),
            },
        });
    } finally {
        env.services.ui.unblock();
    }
    return true;
}

registry.category("ir.actions.report handlers").add("print_report_excel", downloadExcelReport);
