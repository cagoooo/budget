/**
 * Excel 動支及黏存單產生模組
 *
 * 雙模式運作：
 *  1. 本地模式（run.py）：呼叫 /api/generate，由 Python openpyxl 填寫
 *     → 完整保留原始格式（欄寬、列高、框線、合併儲存格）
 *  2. 靜態模式（GitHub Pages）：使用 JSZip 直接修補工作表 XML
 *     → 完整保留原始格式（不重新生成 XML，只替換特定儲存格值）
 *
 * 公式欄位（兩種模式皆不修改）：
 *   代收代辦: P4, H5-O5, F13, G15/G17/.../G29, G31, L31
 *   預算內:   O4, G5-N5, F13, G15/G19/.../G29, G31, K31
 *
 * 品項列（row 15,17,19,21,23,25,27,29）：
 *   A欄=名稱及規格, C欄=數量, E欄=單價
 *   代收代辦用途說明=J15, 預算內用途說明=I15
 *   代收代辦月=J13 日=L13, 預算內月=I13 日=K13
 */

const ExcelGenerator = (() => {

    const ITEM_ROWS = [15, 17, 19, 21, 23, 25, 27, 29];

    // sheet 檔案對應（由 workbook.xml 確認）
    const SHEET_FILES = {
        '代收代辦': 'xl/worksheets/sheet1.xml',
        '預算內':   'xl/worksheets/sheet2.xml'
    };

    // 各 sheet 的目標儲存格設定
    const SHEET_CELLS = {
        '預算內': {
            purposeCell: 'I15',
            monthCell:   'I13',
            dayCell:     'K13'
        },
        '代收代辦': {
            purposeCell: 'J15',
            monthCell:   'J13',
            dayCell:     'L13'
        }
    };

    // 黏存單（黏貼憑證用紙）用途說明格：以公式帶入動支區用途說明。
    // 範本原樣式無 wrapText，長字串不會自動換行，需改指向新增的換行樣式。
    //   代收代辦(sheet1) = P4，原樣式 s=147（fontId 6）
    //   預算內  (sheet2) = O4，原樣式 s=231（fontId 27）
    const VOUCHER_CELL = {
        '代收代辦': { cell: 'P4', from: 147 },
        '預算內':   { cell: 'O4', from: 231 }
    };

    // ===== 模式偵測 =====

    let _modeCache = null;

    async function isPythonMode() {
        if (_modeCache !== null) return _modeCache;
        try {
            const controller = new AbortController();
            const timer = setTimeout(() => controller.abort(), 3000);
            const resp = await fetch('/api/ping', {
                method: 'GET',
                signal: controller.signal
            });
            clearTimeout(timer);
            _modeCache = resp.ok;
            return _modeCache;
        } catch {
            _modeCache = false;
            return false;
        }
    }

    // ===== 本地 Python 模式 =====

    async function generateViaPython(params) {
        const resp = await fetch('/api/generate', {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify(params)
        });

        if (!resp.ok) {
            const msg = await resp.text().catch(() => '');
            throw new Error(`伺服器錯誤 ${resp.status}：${msg}`);
        }

        const buffer = await resp.arrayBuffer();
        return new Uint8Array(buffer);
    }

    // ===== 靜態 JSZip XML 修補模式 =====

    let _templateCache = null;

    async function loadTemplate() {
        if (_templateCache) return _templateCache;
        const response = await fetch('template/template.xlsx');
        if (!response.ok) throw new Error('無法載入範本檔案');
        _templateCache = await response.arrayBuffer();
        return _templateCache;
    }

    /** XML 特殊字元跳脫 */
    function escXml(str) {
        if (str === null || str === undefined) return '';
        return String(str)
            .replace(/&/g, '&amp;')
            .replace(/</g, '&lt;')
            .replace(/>/g, '&gt;')
            .replace(/"/g, '&quot;');
    }

    /**
     * 設定 inlineStr 型儲存格的文字值。
     * 支援：
     *  (a) 原本就是 inlineStr → 替換文字
     *  (b) 原本是空的 numeric (t="n") → 改為 inlineStr
     */
    function patchStr(xml, cellRef, value) {
        // 用函式當替換內容：使用者文字中的「$」（如 NT$、$1,200）不會被當成 $1/$2 群組代號而破壞 XML
        const esc = escXml(value);
        // (a) 已是 inlineStr
        const rxInline = new RegExp(
            `(<c r="${cellRef}"[^>]*t="inlineStr"[^>]*><is><t[^>]*>)[^<]*(</t></is></c>)`
        );
        if (rxInline.test(xml)) {
            return xml.replace(rxInline, (m, a, b) => a + esc + b);
        }
        // (b) 空的 numeric 儲存格 <c r="..." s="..." t="n"></c>
        const rxEmptyN = new RegExp(
            `(<c r="${cellRef}")([^>]*)t="n"([^>]*>)(</c>)`
        );
        if (rxEmptyN.test(xml)) {
            return xml.replace(
                rxEmptyN,
                (m, a, b, c) => `${a}${b}t="inlineStr"${c}<is><t xml:space="preserve">` + esc + '</t></is></c>'
            );
        }
        // (c) numeric 有值的儲存格 <c ...><v>...</v></c>
        const rxNumV = new RegExp(
            `(<c r="${cellRef}")([^>]*)t="n"([^>]*>)<v>[^<]*</v>(</c>)`
        );
        return xml.replace(
            rxNumV,
            (m, a, b, c) => `${a}${b}t="inlineStr"${c}<is><t xml:space="preserve">` + esc + '</t></is></c>'
        );
    }

    /**
     * 清除 inlineStr 或 numeric 儲存格的值（保留樣式與型別）。
     */
    function clearStr(xml, cellRef) {
        // inlineStr → 清空文字
        const rxInline = new RegExp(
            `(<c r="${cellRef}"[^>]*t="inlineStr"[^>]*><is><t[^>]*>)[^<]*(</t></is></c>)`
        );
        if (rxInline.test(xml)) {
            return xml.replace(rxInline, '$1$2');
        }
        // numeric 有 <v> → 移除 <v>
        return xml.replace(
            new RegExp(`(<c r="${cellRef}"[^>]*>)<v>[^<]*</v>(</c>)`),
            '$1$2'
        );
    }

    /**
     * 設定數值型儲存格的值。
     * 支援：有 <v> 的儲存格（替換）與空儲存格（插入）。
     */
    function patchNum(xml, cellRef, value) {
        // 有 <v> → 替換
        const rxHas = new RegExp(`(<c r="${cellRef}"[^>]*>)<v>[^<]*</v>(</c>)`);
        if (rxHas.test(xml)) {
            return xml.replace(rxHas, `$1<v>${value}</v>$2`);
        }
        // 空儲存格 → 插入 <v>
        return xml.replace(
            new RegExp(`(<c r="${cellRef}"[^>]*>)(</c>)`),
            `$1<v>${value}</v>$2`
        );
    }

    /** 清除數值型儲存格的值 */
    function clearNum(xml, cellRef) {
        return xml.replace(
            new RegExp(`(<c r="${cellRef}"[^>]*>)<v>[^<]*</v>(</c>)`),
            '$1$2'
        );
    }

    /**
     * 設定工作表的選取狀態（tabSelected）。
     * 解除「工作表群組」的關鍵：確保只有作用中工作表被選取，
     * 否則 active 與 selected 不一致時 Excel 會把多張表湊成群組，
     * 一按列印就全部一起印出。
     */
    function setTabSelected(xml, selected) {
        const val = selected ? '1' : '0';
        if (/<sheetView\b[^>]*\btabSelected="[01]"/.test(xml)) {
            return xml.replace(
                /(<sheetView\b[^>]*\b)tabSelected="[01]"/,
                `$1tabSelected="${val}"`
            );
        }
        // 範本若無 tabSelected 屬性 → 補上
        return xml.replace(/(<sheetView\b)/, `$1 tabSelected="${val}"`);
    }

    /**
     * 讓黏存單用途說明格自動換行：
     *  (1) 把該格樣式指向新增的「同屬性 + wrapText」樣式
     *  (2) 移除 row 4 固定列高，讓內容依換行自動撐高
     */
    function applyVoucherWrap(sheetXml, sheetName, wrapStyleIdx) {
        const v = VOUCHER_CELL[sheetName];
        if (!v) return sheetXml;
        sheetXml = sheetXml.replace(
            new RegExp(`(<c r="${v.cell}") s="${v.from}"`),
            `$1 s="${wrapStyleIdx}"`
        );
        sheetXml = sheetXml.replace(/(<row r="4"[^>]*)\bcustomHeight="1"\b/, '$1');
        return sheetXml;
    }

    async function generateViaJSZip(params) {
        const templateData = await loadTemplate();
        const zip = await JSZip.loadAsync(templateData);

        const sheetName = params.templateType;
        const cells = SHEET_CELLS[sheetName];
        const sheetFile = SHEET_FILES[sheetName];
        const otherName = sheetName === '預算內' ? '代收代辦' : '預算內';
        const otherFile = SHEET_FILES[otherName];

        if (!sheetFile) throw new Error(`未知的工作表類型：${sheetName}`);

        // ===== 為黏存單用途說明格建立「自動換行」樣式 =====
        // 在 styles.xml 末端附加兩個「與原樣式相同、只多 wrapText」的 cellXfs，
        // 再讓 P4(代收代辦)/O4(預算內) 指過去，長字串才會自動換行。
        let stylesXml = await zip.file('xl/styles.xml').async('string');
        const baseIdx = parseInt(stylesXml.match(/<cellXfs count="(\d+)">/)[1], 10);
        const WRAP_XF = {
            '代收代辦': baseIdx,       // xf147 的換行版（fontId 6）
            '預算內':   baseIdx + 1    // xf231 的換行版（fontId 27）
        };
        const newXfs =
            '<xf numFmtId="0" fontId="6" fillId="0" borderId="2" applyAlignment="1" applyProtection="1" pivotButton="0" quotePrefix="0" xfId="0"><alignment horizontal="center" vertical="center" wrapText="1"/><protection locked="0" hidden="1"/></xf>' +
            '<xf numFmtId="0" fontId="27" fillId="0" borderId="2" applyAlignment="1" applyProtection="1" pivotButton="0" quotePrefix="0" xfId="0"><alignment horizontal="center" vertical="center" wrapText="1"/><protection locked="0" hidden="1"/></xf>';
        stylesXml = stylesXml.replace(/(<cellXfs count=")\d+(">)/, `$1${baseIdx + 2}$2`);
        stylesXml = stylesXml.replace('</cellXfs>', newXfs + '</cellXfs>');
        zip.file('xl/styles.xml', stylesXml);

        // ===== 修補目標工作表 =====
        let xml = await zip.file(sheetFile).async('string');

        // 清除所有品項列（避免殘留舊資料）
        for (const row of ITEM_ROWS) {
            xml = clearStr(xml, `A${row}`);
            xml = clearNum(xml,  `C${row}`);
            xml = clearNum(xml,  `E${row}`);
        }

        // 填入品項
        const items = params.items.slice(0, 8);
        for (let i = 0; i < items.length; i++) {
            const row = ITEM_ROWS[i];
            const item = items[i];
            if (item.name)      xml = patchStr(xml, `A${row}`, item.name);
            if (item.quantity)  xml = patchNum(xml,  `C${row}`, Number(item.quantity));
            if (item.unitPrice) xml = patchNum(xml,  `E${row}`, Number(item.unitPrice));
        }

        // 用途說明
        if (params.purpose) xml = patchStr(xml, cells.purposeCell, params.purpose);

        // 黏存單用途說明格：套用自動換行樣式
        xml = applyVoucherWrap(xml, sheetName, WRAP_XF[sheetName]);

        // 單位別（B13）
        if (params.unit) xml = patchStr(xml, 'B13', params.unit);

        // 月、日（年由公式 YEAR(TODAY())-1911 自動帶入）
        if (params.month) xml = patchNum(xml, cells.monthCell, Number(params.month));
        if (params.day)   xml = patchNum(xml, cells.dayCell,   Number(params.day));

        // 所屬年度（B2）
        if (params.year) xml = patchNum(xml, 'B2', Number(params.year));

        // 預算科目（B4, B5）
        if (params.budgetCategory)    xml = patchStr(xml, 'B4', params.budgetCategory);
        if (params.budgetSubCategory) xml = patchStr(xml, 'B5', params.budgetSubCategory);

        // 解除工作表群組：本表設為唯一被選取的工作表
        xml = setTabSelected(xml, true);

        zip.file(sheetFile, xml);

        // ===== 清除另一張工作表的品項殘留 =====
        if (otherFile && zip.file(otherFile)) {
            let xmlOther = await zip.file(otherFile).async('string');
            for (const row of ITEM_ROWS) {
                xmlOther = clearStr(xmlOther, `A${row}`);
                xmlOther = clearNum(xmlOther,  `C${row}`);
                xmlOther = clearNum(xmlOther,  `E${row}`);
            }
            // 黏存單用途說明格：另一張表也套用自動換行樣式
            xmlOther = applyVoucherWrap(xmlOther, otherName, WRAP_XF[otherName]);
            // 解除工作表群組：另一張表取消選取
            xmlOther = setTabSelected(xmlOther, false);
            zip.file(otherFile, xmlOther);
        }

        // ===== 設定開啟時顯示正確工作表（workbook.xml） =====
        const activeIdx = sheetName === '預算內' ? 1 : 0;
        let wbXml = await zip.file('xl/workbook.xml').async('string');
        wbXml = wbXml.replace(
            /(<workbookView[^>]*)activeTab="\d+"([^>]*\/>)/,
            `$1activeTab="${activeIdx}"$2`
        );
        if (!wbXml.includes('activeTab=')) {
            wbXml = wbXml.replace(
                /(<workbookView)([^>]*\/>)/,
                `$1 activeTab="${activeIdx}"$2`
            );
        }
        zip.file('xl/workbook.xml', wbXml);

        const content = await zip.generateAsync({
            type: 'uint8array',
            compression: 'DEFLATE',
            compressionOptions: { level: 6 }
        });
        return content;
    }

    // ===== 主要入口 =====

    async function generate(params) {
        const pythonAvailable = await isPythonMode();
        if (pythonAvailable) {
            return await generateViaPython(params);
        } else {
            return await generateViaJSZip(params);
        }
    }

    function downloadFile(data, filename) {
        const blob = new Blob([data], {
            type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
        });
        const url = URL.createObjectURL(blob);
        const a = document.createElement('a');
        a.href = url;
        a.download = filename;
        document.body.appendChild(a);
        a.click();
        document.body.removeChild(a);
        URL.revokeObjectURL(url);
    }

    async function getMode() {
        return (await isPythonMode()) ? 'python' : 'static';
    }

    return { generate, downloadFile, getMode };
})();
