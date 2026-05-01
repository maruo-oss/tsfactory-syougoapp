// =====================================================
// OcrService.gs — Gemini Vision API を呼んで構造化抽出
// =====================================================

const OcrService = (function () {

  const PROMPT = [
    "あなたはカタログから商品情報を抽出するOCRアシスタントです。",
    "このカタログ画像から、ページ全体の情報と各商品の情報を抽出してJSON形式で返してください。",
    "",
    "抽出する項目:",
    "- ページ情報 (page_info):",
    "  - shipping_date: 入荷予定日 (右上、例「2026年9月入荷予定」)",
    "  - deadline: メーカー締切 (右上、例「メーカー締切5月13日」)",
    "  - supplier_code: 発注先コード (右下、見つからなければ null)",
    "- 各商品 (products[]):",
    "  - series: シリーズ・キャラクター名 (メーカー品番の上、例「リラックマ」)",
    "  - name: 商品名 (例「キャラバスケット」)",
    "  - quantity: 入数 (例「単柄36入り（出荷単位：単柄3コ）」)",
    "  - size: 商品サイズ (例「約 H130xW249xD180mm」)",
    "  - package_size: パッケージサイズ (記載がある場合のみ)",
    "  - weight: 重さ (例「約182g」)",
    "  - material: 材質 (例「PP」)",
    "  - origin: 原産国 (例「中国」)",
    "  - target_age: 対象年令 (例「6才以上」)",
    "  - price: 上代 (例「¥880+税」)",
    "  - maker_code: メーカー品番 (バーコード上の英数字、例「RK-5545507RK」)",
    "  - jan: JANコード (バーコードの下の13桁数字)",
    "",
    "返却するJSONスキーマ:",
    "{",
    '  "page_info": {',
    '    "shipping_date": string|null,',
    '    "deadline": string|null,',
    '    "supplier_code": string|null',
    "  },",
    '  "products": [',
    "    {",
    '      "series": string|null, "name": string|null, "quantity": string|null,',
    '      "size": string|null, "package_size": string|null, "weight": string|null,',
    '      "material": string|null, "origin": string|null, "target_age": string|null,',
    '      "price": string|null, "maker_code": string|null, "jan": string|null',
    "    }",
    "  ]",
    "}",
    "",
    "JSONのみを返してください。マークダウンのコードブロックは不要です。"
  ].join("\n");

  function extract(imageBase64, mimeType) {
    if (!imageBase64) throw new Error("imageBase64 が空です");

    const apiKey = getProp_("GEMINI_API_KEY", true);
    const model = getProp_("GEMINI_MODEL", false) || "gemini-2.5-flash";

    const url = "https://generativelanguage.googleapis.com/v1beta/models/" +
                encodeURIComponent(model) + ":generateContent?key=" + encodeURIComponent(apiKey);

    const body = {
      contents: [{
        parts: [
          { text: PROMPT },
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

    if (!parsed.page_info) parsed.page_info = { shipping_date: null, deadline: null, supplier_code: null };
    if (!Array.isArray(parsed.products)) parsed.products = [];
    return parsed;
  }

  return { extract: extract };
})();
