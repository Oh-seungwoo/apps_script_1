/**
 * 매일 아침 Google 뉴스 RSS만을 활용하여
 * 1) 특징주 기사에서 상한가 / 15% 이상 / 8% 이상 종목명을 중복 없이 자동 추출(등급별 최대 7종목)하고
 * 2) 추출된 각 종목별 대표 뉴스를 최대 2건씩 수집하여 시트 기록 및 HTML 메일을 발송하는 메인 함수
 */
function runMorningBriefing() {
  // 주말(토: 6, 일: 0)에는 실행하지 않고 종료
  const now = new Date();
  const day = now.getDay();
  if (day === 0 || day === 6) return;

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const configSheet = ss.getSheetByName("설정_및_요약");
  const briefingSheet = ss.getSheetByName("급등주_브리핑");
  const logSheet = ss.getSheetByName("발송_이력");

  // 1. '설정_및_요약' 시트의 설정값 읽기
  const recipientEmail = String(configSheet.getRange("B16").getValue()).trim();
  const maxItemsPerGroup = Number(configSheet.getRange("B21").getValue()) || 7;
  const maxNewsPerItem = Number(configSheet.getRange("B22").getValue()) || 2;
  const timestamp = Utilities.formatDate(now, "Asia/Seoul", "yyyy-MM-dd HH:mm");

  // 월요일(1) 아침 실행 시 금요일 장 마감 기사를 포함하기 위해 검색 기간을 3일(when:3d)로 확장
  const timeWindow = day === 1 ? "when:3d" : "when:1d";

  // 2. 특징주 뉴스 RSS에서 상한가·급등·상승 종목명 및 추정 등락률 추출
  const stockMap = new Map();
  const queries = [
    `특징주 상한가 ${timeWindow}`,
    `특징주 급등 ${timeWindow}`,
    `특징주 상승 ${timeWindow}`,
  ];

  queries.forEach((q) => {
    const items = fetchRawRssItems(q, 50);
    items.forEach((item) => {
      const parsed = extractStockFromHeadline(item.title);
      if (!parsed) return;

      const normKey = normalizeStockKey(parsed.name);
      if (!normKey) return;

      if (!stockMap.has(normKey)) {
        stockMap.set(normKey, {
          name: parsed.name,
          grade: parsed.grade,
          rateText: parsed.rateText,
          priority: parsed.priority,
          firstNews: { title: item.title, link: item.link },
        });
      } else {
        const existing = stockMap.get(normKey);
        if (parsed.priority > existing.priority) {
          existing.grade = parsed.grade;
          existing.rateText = parsed.rateText;
          existing.priority = parsed.priority;
        }
      }
    });
    Utilities.sleep(250);
  });

  const allExtracted = Array.from(stockMap.values());

  // 3. 등급별(상한가 / 15% 이상 / 8% 이상) 분류 및 상위 7종목 제한
  const upperGroup = allExtracted
    .filter((s) => s.grade === "상한가")
    .slice(0, maxItemsPerGroup)
    .map((s, idx) => ({ ...s, rank: idx + 1 }));

  const midGroup = allExtracted
    .filter((s) => s.grade === "15% 이상")
    .slice(0, maxItemsPerGroup)
    .map((s, idx) => ({ ...s, rank: idx + 1 }));

  const lowGroup = allExtracted
    .filter((s) => s.grade === "8% 이상")
    .slice(0, maxItemsPerGroup)
    .map((s, idx) => ({ ...s, rank: idx + 1 }));

  const targetStocks = [...upperGroup, ...midGroup, ...lowGroup];

  // 4. 추려진 각 종목별로 Google 뉴스 RSS를 조회하여 대표 뉴스 최대 2건 매칭
  targetStocks.forEach((stock) => {
    const newsList = fetchStockSpecificNews(
      stock.name,
      timeWindow,
      maxNewsPerItem,
    );
    if (newsList.length === 0) {
      stock.news = [stock.firstNews];
    } else {
      stock.news = newsList;
    }
    Utilities.sleep(200);
  });

  // 5. '급등주_브리핑' 시트 기존 데이터 초기화 후 새 데이터 기록 (3행부터 기록)
  const lastRow = briefingSheet.getLastRow();
  if (lastRow >= 3) {
    briefingSheet.getRange(3, 1, lastRow - 2, 12).clearContent();
  }

  if (targetStocks.length > 0) {
    const rows = targetStocks.map((s) => [
      timestamp,
      s.grade,
      s.rank,
      "-",
      s.name,
      "-",
      s.rateText,
      "-",
      s.news[0] ? s.news[0].title : "관련 뉴스 없음",
      s.news[0] ? s.news[0].link : "",
      s.news[1] ? s.news[1].title : "",
      s.news[1] ? s.news[1].link : "",
    ]);
    briefingSheet.getRange(3, 1, rows.length, 12).setValues(rows);
  }

  // 6. HTML 이메일 발송 및 '발송_이력' 시트 기록
  let status = "성공";
  let note = `RSS 중복제거 발송 [상한가:${upperGroup.length}종목, 15%↑:${midGroup.length}종목, 8%↑:${lowGroup.length}종목]`;

  try {
    if (!recipientEmail || !recipientEmail.includes("@")) {
      throw new Error(
        "설정_및_요약 탭(B16)의 수신 이메일 주소를 확인해주세요.",
      );
    }
    const htmlBody = buildEmailHtml(timestamp, upperGroup, midGroup, lowGroup);
    const subject = `[장전 급등주 브리핑] 상한가 ${upperGroup.length} / 15%↑ ${midGroup.length} / 8%↑ ${lowGroup.length}`;

    MailApp.sendEmail({
      to: recipientEmail,
      subject: subject,
      htmlBody: htmlBody,
    });
  } catch (e) {
    status = "실패";
    note = e.message;
  }

  // 발송 이력 추가
  const nextLogRow = logSheet.getLastRow() + 1;
  logSheet
    .getRange(nextLogRow, 1, 1, 8)
    .setValues([
      [
        timestamp,
        recipientEmail,
        upperGroup.length,
        midGroup.length,
        lowGroup.length,
        `=SUM(C${nextLogRow}:E${nextLogRow})`,
        status,
        note,
      ],
    ]);
}

/**
 * 웹 앱 URL 접속 시 '급등주_브리핑' 시트의 최신 데이터를 HTML 대시보드로 출력
 */
function doGet(e) {
  // 수동 새로고침 버튼 클릭 시(?action=run) 브리핑 수집 및 메일 발송 실행
  if (e && e.parameter && e.parameter.action === "run") {
    runMorningBriefing();
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const briefingSheet = ss.getSheetByName("급등주_브리핑");
  const lastRow = briefingSheet.getLastRow();

  let tableRowsHtml = "";
  let collectedTime = "데이터 없음";

  if (lastRow >= 3) {
    const data = briefingSheet.getRange(3, 1, lastRow - 2, 12).getValues();
    collectedTime = data[0][0] || "-";

    tableRowsHtml = data
      .map((row) => {
        const grade = row[1];
        const rank = row[2];
        const name = row[4];
        const rateText = row[6];
        const news1Title = row[8];
        const news1Link = row[9];
        const news2Title = row[10];
        const news2Link = row[11];

        let bgColor = "#FEF9C3";
        let badgeColor = "#854D0E";
        if (grade === "상한가") {
          bgColor = "#FEE2E2";
          badgeColor = "#991B1B";
        } else if (grade === "15% 이상") {
          bgColor = "#FFEDD5";
          badgeColor = "#C2410C";
        }

        const n1 = news1Link
          ? `<a href="${news1Link}" target="_blank" style="color:#1a73e8; text-decoration:none;">• ${news1Title}</a>`
          : news1Title;
        const n2 = news2Link
          ? `<br><a href="${news2Link}" target="_blank" style="color:#1a73e8; text-decoration:none;">• ${news2Title}</a>`
          : "";

        return `
          <tr style="border-bottom:1px solid #e0e0e0;">
            <td style="padding:10px; text-align:center; background:${bgColor}; color:${badgeColor}; font-weight:bold;">${grade} (${rank})</td>
            <td style="padding:10px; font-weight:bold;">${name}</td>
            <td style="padding:10px; text-align:center; color:#d93025; font-weight:bold;">${rateText}</td>
            <td style="padding:10px; font-size:13px; line-height:1.6;">${n1}${n2}</td>
          </tr>`;
      })
      .join("");
  } else {
    tableRowsHtml = `<tr><td colspan="4" style="padding:20px; text-align:center; color:#666;">기록된 급등주 데이터가 없습니다. 상단 버튼을 눌러 수집을 실행하세요.</td></tr>`;
  }

  const webAppUrl = ScriptApp.getService().getUrl();
  const html = `
    <!DOCTYPE html>
    <html>
    <head>
      <meta charset="UTF-8">
      <title>장전 급등주 브리핑 대시보드</title>
    </head>
    <body style="font-family:'Malgun Gothic', sans-serif; max-width:960px; margin:20px auto; padding:0 16px; color:#222;">
      <div style="display:flex; justify-content:space-between; align-items:center; border-bottom:2px solid #344479; padding-bottom:12px;">
        <div>
          <h2 style="margin:0; color:#344479;">장전 급등주 및 핵심 재료 브리핑</h2>
          <p style="margin:6px 0 0; font-size:13px; color:#555;">최종 수집 시각: <strong>${collectedTime}</strong></p>
        </div>
        <a href="${webAppUrl}?action=run" style="background:#344479; color:#fff; padding:10px 16px; text-decoration:none; border-radius:6px; font-size:13px; font-weight:bold;">지금 새로 수집 및 메일 발송</a>
      </div>
      <table style="width:100%; border-collapse:collapse; margin-top:20px; font-size:14px;">
        <thead>
          <tr style="background:#f1f3f4; border-top:2px solid #344479; border-bottom:1px solid #ccc;">
            <th style="padding:10px; width:110px;">등급(순위)</th>
            <th style="padding:10px; width:140px; text-align:left;">종목명</th>
            <th style="padding:10px; width:90px;">등락(추출)</th>
            <th style="padding:10px; text-align:left;">대표 뉴스 (최대 2건)</th>
          </tr>
        </thead>
        <tbody>${tableRowsHtml}</tbody>
      </table>
    </body>
    </html>`;

  return HtmlService.createHtmlOutput(html).setTitle(
    "장전 급등주 브리핑 대시보드",
  );
}

/**
 * 동일 종목 판별을 위해 공백, 보이지 않는 제어문자, 특수기호를 제거한 표준 키 생성
 */
function normalizeStockKey(name) {
  return String(name || "")
    .replace(/[\s\u200B-\u200D\uFEFF]/g, "")
    .replace(/[^가-힣a-zA-Z0-9]/g, "")
    .toUpperCase();
}

/**
 * 특징주 기사 제목에서 종목명과 등급(상한가 / 15% 이상 / 8% 이상)을 추출
 */
function extractStockFromHeadline(title) {
  let cleaned = title
    .replace(/^[\[\(【<][^\]\)】>]+[\]\)】>]\s*/g, "")
    .replace(/^(?:[A-Z가-힣]*특징주)\s*[:·-]?\s*/g, "")
    .trim();

  const commaIdx = cleaned.indexOf(",");
  if (commaIdx === -1) return null;

  let stockName = cleaned
    .substring(0, commaIdx)
    .replace(/[\u200B-\u200D\uFEFF]/g, "")
    .replace(/\s+/g, " ")
    .trim();

  if (!stockName || stockName.length < 2 || stockName.length > 15) return null;
  if (/[0-9%'"“”‘’?!·…]/.test(stockName)) return null;
  if (stockName.split(/\s+/).length > 2) return null;

  const excludeKeywords = [
    "스팩",
    "ETF",
    "ETN",
    "KODEX",
    "TIGER",
    "인버스",
    "레버리지",
    "코스피",
    "코스닥",
    "증시",
    "주가",
    "관련주",
    "테마주",
    "수혜주",
  ];
  for (let kw of excludeKeywords) {
    if (stockName.includes(kw)) return null;
  }
  if (
    stockName.endsWith("우") ||
    stockName.endsWith("우B") ||
    stockName.endsWith("주")
  )
    return null;

  const rateMatch = title.match(/(\d+(?:\.\d+)?)\s*%/);
  const parsedRate = rateMatch ? parseFloat(rateMatch[1]) : 0;

  if (title.includes("상한가") || parsedRate >= 29.5) {
    return {
      name: stockName,
      grade: "상한가",
      rateText: parsedRate ? `${parsedRate}%` : "상한가",
      priority: 3,
    };
  }
  if (parsedRate >= 15.0 || (parsedRate === 0 && title.includes("급등"))) {
    return {
      name: stockName,
      grade: "15% 이상",
      rateText: parsedRate ? `${parsedRate}%` : "급등(기사)",
      priority: 2,
    };
  }
  if (
    parsedRate >= 8.0 ||
    (parsedRate === 0 && (title.includes("강세") || title.includes("상승")))
  ) {
    return {
      name: stockName,
      grade: "8% 이상",
      rateText: parsedRate ? `${parsedRate}%` : "상승(기사)",
      priority: 1,
    };
  }

  return null;
}

/**
 * 특정 종목명으로 Google 뉴스 RSS를 검색하여 대표 뉴스 최대 maxCount건 반환
 */
function fetchStockSpecificNews(stockName, timeWindow, maxCount) {
  const query = `${stockName} 주가 OR 특징주 OR 급등 OR 상한가 ${timeWindow}`;
  const items = fetchRawRssItems(query, maxCount + 4);
  const results = [];
  const seen = new Set();

  for (let item of items) {
    if (results.length >= maxCount) break;
    const key = item.title.replace(/\s+/g, "").substring(0, 18);
    if (seen.has(key)) continue;
    seen.add(key);
    results.push({ title: item.title, link: item.link });
  }
  return results;
}

/**
 * Google 뉴스 RSS 원본 항목 조회 공통 함수
 */
function fetchRawRssItems(queryStr, limit) {
  const rssUrl = `https://news.google.com/rss/search?q=${encodeURIComponent(queryStr)}&hl=ko&gl=KR&ceid=KR:ko`;
  const results = [];

  try {
    const response = UrlFetchApp.fetch(rssUrl, { muteHttpExceptions: true });
    if (response.getResponseCode() !== 200) return results;

    const xmlText = response.getContentText("UTF-8");
    const document = XmlService.parse(xmlText);
    const channel = document.getRootElement().getChild("channel");
    if (!channel) return results;

    const items = channel.getChildren("item");
    for (let i = 0; i < Math.min(items.length, limit); i++) {
      const rawTitle = items[i].getChildText("title") || "";
      const link = items[i].getChildText("link") || "";
      const cleanTitle = rawTitle.replace(/\s+-\s+[^-]+$/, "").trim();
      if (cleanTitle && link) {
        results.push({ title: cleanTitle, link: link });
      }
    }
  } catch (e) {
    Logger.log(`RSS 조회 오류(${queryStr}): ${e.message}`);
  }
  return results;
}

/**
 * 3단계 색상 구분(빨강/주황/노랑)이 적용된 HTML 이메일 본문 생성
 */
function buildEmailHtml(timestamp, upperGroup, midGroup, lowGroup) {
  const renderSection = (title, bgColor, badgeColor, list) => {
    if (list.length === 0) {
      return `<h3 style="color:${badgeColor}; margin-top:20px;">■ ${title} (0종목)</h3><p style="color:#666;">해당 조건으로 포착된 종목이 없습니다.</p>`;
    }
    const rowsHtml = list
      .map((s) => {
        const news1 = s.news[0]
          ? `<a href="${s.news[0].link}" target="_blank" style="color:#1a73e8; text-decoration:none;">• ${s.news[0].title}</a>`
          : "-";
        const news2 = s.news[1]
          ? `<br><a href="${s.news[1].link}" target="_blank" style="color:#1a73e8; text-decoration:none;">• ${s.news[1].title}</a>`
          : "";
        return `
        <tr style="border-bottom:1px solid #e0e0e0;">
          <td style="padding:8px; text-align:center; background:${bgColor}; color:${badgeColor}; font-weight:bold; width:85px;">${s.grade}</td>
          <td style="padding:8px; font-weight:bold; width:130px;">${s.name}</td>
          <td style="padding:8px; text-align:center; color:#d93025; font-weight:bold; width:85px;">${s.rateText}</td>
          <td style="padding:8px; font-size:13px; line-height:1.6;">${news1}${news2}</td>
        </tr>`;
      })
      .join("");

    return `
      <h3 style="color:${badgeColor}; margin-top:24px; margin-bottom:8px;">■ ${title} (상위 ${list.length}종목)</h3>
      <table style="width:100%; border-collapse:collapse; font-size:14px;">
        <thead>
          <tr style="background:#f1f3f4; border-top:2px solid ${badgeColor}; border-bottom:1px solid #ccc;">
            <th style="padding:8px;">등급</th>
            <th style="padding:8px; text-align:left;">종목명</th>
            <th style="padding:8px;">등락(추출)</th>
            <th style="padding:8px; text-align:left;">대표 뉴스 (최대 2건)</th>
          </tr>
        </thead>
        <tbody>${rowsHtml}</tbody>
      </table>`;
  };

  return `
    <div style="font-family:'Malgun Gothic', sans-serif; max-width:900px; margin:0 auto; color:#222;">
      <h2 style="border-bottom:2px solid #344479; padding-bottom:10px; color:#344479;">전일 급등주 및 핵심 재료 브리핑</h2>
      <p style="font-size:13px; color:#555;">수집 기준 시각: ${timestamp} | 출처: Google 뉴스 RSS 특징주 분석 (중복 종목 제거 · 등급별 최대 7종목)</p>
      ${renderSection("상한가 종목", "#FEE2E2", "#991B1B", upperGroup)}
      ${renderSection("15% 이상 급등 종목", "#FFEDD5", "#C2410C", midGroup)}
      ${renderSection("8% 이상 상승 종목", "#FEF9C3", "#854D0E", lowGroup)}
    </div>`;
}
