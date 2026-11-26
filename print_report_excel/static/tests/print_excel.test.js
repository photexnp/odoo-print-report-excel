import { afterEach, expect, queryAllTexts, test } from "@odoo/hoot";
import {
    contains,
    defineActions,
    defineModels,
    fields,
    models,
    mountView,
    onRpc,
    patchWithCleanup,
    webModels,
} from "@web/../tests/web_test_helpers";
import { download } from "@web/core/network/download";
import { downloadReport } from "@web/webclient/actions/reports/utils";

class Partner extends models.Model {
    _name = "partner";

    name = fields.Char();

    _records = [
        { id: 1, name: "First" },
        { id: 2, name: "Second" },
    ];
}

const { ResCompany, ResPartner, ResUsers } = webModels;
defineModels([Partner, ResCompany, ResPartner, ResUsers]);

const pdfReport = {
    id: 11,
    name: "Partner Sheet",
    type: "ir.actions.report",
    report_type: "qweb-pdf",
    report_name: "partner.report_sheet",
};
const textReport = {
    id: 12,
    name: "Partner Label",
    type: "ir.actions.report",
    report_type: "qweb-text",
    report_name: "partner.report_label",
};
defineActions([pdfReport, textReport]);
// Like the server, print bindings only give the id and name of their report
const printBindings = [pdfReport, textReport].map(({ id, name }) => ({ id, name }));

afterEach(() => {
    delete downloadReport.reportingEngineStatusProm;
});

async function openPrintMenu() {
    await mountView({
        type: "list",
        resModel: "partner",
        arch: `<list><field name="name"/></list>`,
        info: { actionMenus: { action: [], print: printBindings } },
        actionMenus: {},
    });
    await contains(".o_data_row:nth-child(2) .o_list_record_selector input").click();
    await contains(`.o_cp_action_menus button:has([data-icon="print"])`).click();
}

test.tags("desktop");
test("each report gets an Excel item right after it", async () => {
    await openPrintMenu();
    expect(queryAllTexts(".o-dropdown-item")).toEqual([
        "Partner Sheet",
        "Partner Sheet (Excel)",
        "Partner Label",
        "Partner Label (Excel)",
    ]);
});

test.tags("desktop");
test("a plain-text report says it has no Excel version", async () => {
    patchWithCleanup(download, {
        _download: () => expect.step("download"),
    });
    await openPrintMenu();
    await contains(".o-dropdown-item:contains(/^Partner Label .Excel.$/)").click();
    expect(".o_notification").toHaveText("This report has no Excel version: Partner Label");
    expect.verifySteps([]);
});

test.tags("desktop");
test("the Excel item downloads the xlsx version of the selected records", async () => {
    patchWithCleanup(download, {
        _download: ({ url, data }) => {
            expect.step([url, ...JSON.parse(data.data)]);
            expect("print_report_excel" in JSON.parse(data.context)).toBe(false);
            return Promise.resolve();
        },
    });
    await openPrintMenu();
    await contains(".o-dropdown-item:contains(/^Partner Sheet .Excel.$/)").click();
    expect.verifySteps([["/report/download", "/report/xlsx/partner.report_sheet/2", "xlsx"]]);
});

test.tags("desktop");
test("the PDF item still downloads the PDF", async () => {
    onRpc("/report/get_pdf_engine_state", () => "ok");
    patchWithCleanup(download, {
        _download: ({ url, data }) => {
            expect.step([url, ...JSON.parse(data.data)]);
            return Promise.resolve();
        },
    });
    await openPrintMenu();
    await contains(".o-dropdown-item:contains(/^Partner Sheet$/)").click();
    expect.verifySteps([["/report/download", "/report/pdf/partner.report_sheet/2", "qweb-pdf"]]);
});
