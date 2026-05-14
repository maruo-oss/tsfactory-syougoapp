// =====================================================
// OcrService.gs — Gemini Vision API を呼んで構造化抽出
//   プロンプトは「プロンプトシート」A1 セルから読込み（未設定時は下のデフォルト）
// =====================================================

const DEFAULT_OCR_PROMPT = [
  "あなたはカタログから商品情報を抽出するOCRアシスタントです。",
  "このカタログ画像から、ページ全体の情報と各商品の情報を抽出してJSON形式で返してください。",
  "",
  "重要：商品の並び順は紙面の以下の順で配列に格納してください。",
  "  ① 左上 → ② 左下 → ③ 右上 → ④ 右下",
  "（左列を上から下へ → 次に右列を上から下へ の縦列読み）",
  "",
  "抽出する項目:",
  "- ページ情報 (page_info):",
  "  - shipping_date: 入荷予定日 (右上、例「2026年9月入荷予定」)",
  "  - deadline: メーカー締切 (右上、例「メーカー締切5月13日」)",
  "- 各商品 (products[]):",
  "  - supplier_code: 発注先コード (各商品が記載されているページの右下にあるコード。",
  "    「15/701」「13/T03-T01」のような英数字＋記号のコード形式です。",
  "    横向き見開きで左右に2ページある場合は、",
  "      左ページに掲載されている商品 → 左ページ右下のコードを設定",
  "      右ページに掲載されている商品 → 右ページ右下のコードを設定",
  "    片面のみなら全商品にそのページの右下コードを設定。見つからなければ null)",
  "  - series: シリーズ・キャラクター名 (メーカー品番の上、例「リラックマ」)",
  "  - name: 商品名 (例「キャラバスケット」)",
  "  - quantity: 入数 (例「単柄36入り（出荷単位：単柄3コ）」)",
  "  - size: 商品サイズ (例「約 H130xW249xD180mm」)",
  "  - package_size: パッケージサイズ (表記揺れに注意。",
  "    「パッケージサイズ」「サイズパッケージサイズ」「パッケージ」など、",
  "    パッケージに関する寸法情報のラベルがあれば全てこの項目に入れてください。",
  "    複数記載がある場合はそのまま全て含めてください。記載が無ければ null)",
  "  - capacity: 容量 (記載がある場合のみ、例「500ml」「30g」)",
  "  - box_spec: BOX商品の構成 (記載がある場合のみ、例「1box15個入り 15種×各1こ」)",
  "  - weight: 重さ (例「約182g」)",
  "  - material: 材質 (例「PP」)",
  "  - origin: 原産国 (例「中国」)",
  "  - price: 上代 (例「¥880+税」)",
  "  - maker_code: メーカー品番 (バーコードの下の13桁数字)",
  "  - jan: JANコード (バーコード上の英数字、例「RK-5545507RK」)",
  "",
  "返却するJSONスキーマ:",
  "{",
  '  "page_info": {',
  '    "shipping_date": string|null,',
  '    "deadline": string|null',
  "  },",
  '  "products": [',
  "    {",
  '      "supplier_code": string|null,',
  '      "series": string|null, "name": string|null, "quantity": string|null,',
  '      "size": string|null, "package_size": string|null,',
  '      "capacity": string|null, "box_spec": string|null,',
  '      "weight": string|null, "material": string|null, "origin": string|null,',
  '      "price": string|null, "maker_code": string|null, "jan": string|null',
  "    }",
  "  ]",
  "}",
  "",
  "JSONのみを返してください。マークダウンのコードブロックは不要です。"
].join("\n");

const SHEET_PROMPT = "プロンプトシート";

const OcrService = (function () {

  function getPrompt_() {
    try {
      const ss = SpreadsheetApp.getActiveSpreadsheet();
      if (ss) {
        const sheet = ss.getSheetByName(SHEET_PROMPT);
        if (sheet) {
          const v = String(sheet.getRange(1, 1).getValue() || "").trim();
          if (v) return v;
        }
      }
    } catch (e) {
      // フォールバックでデフォルトプロンプトを使う
    }
    return DEFAULT_OCR_PROMPT;
  }

  function extract(imageBase64, mimeType) {
    if (!imageBase64) throw new Error("imageBase64 が空です");

    const apiKey = getProp_("GEMINI_API_KEY", true);
    const model = getProp_("GEMINI_MODEL", false) || "gemini-2.5-flash";
    const prompt = getPrompt_();

    const url = "https://generativelanguage.googleapis.com/v1beta/models/" +
                encodeURIComponent(model) + ":generateContent?key=" + encodeURIComponent(apiKey);

    const body = {
      contents: [{
        parts: [
          { text: prompt },
          { inline_data: { mime_type: mimeType || "image/jpeg", data: imageBase64 } }
        ]
      }],
      generationConfig: {
        temperature: 0,
        response_mime_type: "application/json"
      }
    };

    const res = UrlFetchApp.fetch(url, {
      method: "post",
      contentType: "application/json",
      payload: JSON.stringify(body),
      muteHttpExceptions: true
    });
    const code = res.getResponseCode();
    const text = res.getContentText();
    if (code < 200 || code >= 300) {
      throw new Error("Gemini API HTTP " + code + ": " + text.slice(0, 500));
    }
    const data = JSON.parse(text);
    const raw = data && data.candidates && data.candidates[0] &&
                data.candidates[0].content && data.candidates[0].content.parts &&
                data.candidates[0].content.parts[0] && data.candidates[0].content.parts[0].text;
    if (!raw) throw new Error("Gemini応答にtextがありません: " + text.slice(0, 300));

    let parsed;
    try {
      parsed = JSON.parse(raw);
    } catch (e) {
      const m = raw.match(/\{[\s\S]*\}/);
      if (!m) throw new Error("JSONパース失敗: " + raw.slice(0, 200));
      parsed = JSON.parse(m[0]);
    }

    if (!parsed.page_info) parsed.page_info = { shipping_date: null, deadline: null };
    if (!Array.isArray(parsed.products)) parsed.products = [];
    return parsed;
  }

  return { extract: extract };
})();
