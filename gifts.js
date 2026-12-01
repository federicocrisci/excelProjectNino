(function (root, factory) {
  const api = factory();
  if (typeof module === "object" && module.exports) module.exports = api;
  else root.CanvasGifts = api;
})(typeof globalThis === "object" ? globalThis : this, function () {
  "use strict";

  const headers = [
    "Linea o prodotti", "Testo originale della condizione", "Soglia di acquisto",
    "Unità di acquisto", "Testo originale dell’omaggio", "Codice omaggio",
    "Descrizione omaggio", "Quantità omaggio", "Unità omaggio",
    "Foglio originale", "Righe originali", "Collegamento", "Dubbi e informazioni mancanti"
  ];

  const columns = {
    line: 0,
    code: 2,
    title: 3,
    text: 6,
    giftDescription: 9,
    firstNote: 7,
    lastNote: 13
  };
  const purchaseStart = /^\s*(?:(?:acquistando|comprando)\b|(?:con\s+)?(?:l['’]\s*)?acquisto\b|(?:per\s+)?ogni\b)/i;
  const everyStart = /^\s*(?:per\s+)?ogni\b/i;
  const rewardMarker = /\b(?:in\s+omaggio|in\s+regalo|in\s+dono)\b|^\s*omaggi[oi](?=\s*(?:[:\-]|\d|$))/i;
  const unitSource = "(carton[ei]|ct\\.?|pezz[oi]|pz\\.?|coll[oi]|confezion[ei]|conf\\.?|espositor[ei]|euro|€)(?![\\p{L}\\d])";
  const quantitySource = "(\\d+(?:[,.]\\d+)?)\\s*" + unitSource;
  const quantityStart = new RegExp("^\\s*" + quantitySource, "iu");
  const quantityEnd = new RegExp(quantitySource + "\\s*$", "iu");
  const unitOnly = new RegExp("^\\s*" + unitSource, "iu");
  const continuation = new RegExp("^\\s*\\+\\s*" + quantitySource, "iu");
  const giftCode = /\bcod(?:ice)?\.?\s*[:#]?\s*(\w*[0-9]\w*(?:[./-]\w+)*)(?=\s|[,;)]|$)/i;

  function cellText(value) {
    return typeof value === "string" && value.trim() ? value : "";
  }

  function hasCode(value) {
    return value !== undefined && value !== null && value !== "";
  }

  function unitName(unit) {
    const spelling = unit.toLowerCase().replace(/\.$/, "");
    if (/^(?:ct|carton[ei])$/.test(spelling)) return "cartoni";
    if (/^(?:pz|pezz[oi])$/.test(spelling)) return "pezzi";
    if (/^(?:conf|confezion[ei])$/.test(spelling)) return "confezioni";
    if (/^espositor[ei]$/.test(spelling)) return "espositori";
    if (/^coll[oi]$/.test(spelling)) return "colli";
    return "euro";
  }

  function quantityFrom(match) {
    return match ? { amount: Number(match[1].replace(",", ".")), unit: unitName(match[2]) } : {};
  }

  function firstMarker(row, pattern) {
    // The usual marker is in G. The other cells may contain an explicit note.
    const candidates = [columns.text];
    for (let index = columns.title; index < row.length; index += 1) {
      if (index !== columns.text) candidates.push(index);
    }
    for (const index of candidates) {
      const text = cellText(row[index]);
      const match = pattern.exec(text);
      if (match) return { index, text, match };
    }
    return null;
  }

  function purchaseQuantity(purchase) {
    if (!purchase) return {};
    const tail = purchase.text.slice(purchase.match[0].length)
      .replace(/^\s*(?:di\b\s*|(?:almeno|minimo|un minimo di)\b\s*)?[:\-]?\s*/i, "");
    const explicit = quantityStart.exec(tail);
    if (explicit) return quantityFrom(explicit);
    const perUnit = everyStart.test(purchase.text) && unitOnly.exec(tail);
    return perUnit ? { amount: 1, unit: unitName(perUnit[1]) } : {};
  }

  function giftDetails(entry) {
    const { row, purchase, reward, added } = entry;
    const marker = reward || added;
    const descriptionCell = marker.index === columns.giftDescription ? "" : cellText(row[columns.giftDescription]);
    const prefix = marker.text.slice(0, marker.match.index).trim();
    const tail = marker.text.slice(marker.match.index + marker.match[0].length).replace(/^\s*[:\-]?\s*/, "");
    const trailingQuantity = reward && quantityStart.exec(tail);
    const leadingQuantity = reward && !purchase && quantityEnd.exec(prefix);
    const quantity = quantityFrom(reward ? trailingQuantity || leadingQuantity : marker.match);
    const separateGift = !purchase && marker.index === columns.text &&
      (!prefix || (leadingQuantity && leadingQuantity.index === 0));
    const explicitCode = giftCode.exec(tail);
    const code = explicitCode ? explicitCode[1] : (separateGift ? row[columns.code] : "");
    const afterQuantity = tail.slice(trailingQuantity ? trailingQuantity[0].length : 0)
      .replace(/^\s*(?:di\b\s*|ricevi\b\s*)?[:\-]?\s*/i, "")
      .replace(giftCode, "")
      .trim();

    return {
      code: hasCode(code) ? code : "",
      description: separateGift ? descriptionCell || afterQuantity : afterQuantity,
      ...quantity
    };
  }

  function originalNotes(entry) {
    if (!entry || entry.reward) return [];
    return entry.row.slice(columns.firstNote, columns.lastNote + 1)
      .map((value, index) => index + columns.firstNote === entry.purchase.index ? "" : cellText(value))
      .filter(Boolean);
  }

  function ranges(numbers) {
    const groups = [];
    for (const number of numbers) {
      const previous = groups[groups.length - 1];
      if (previous && previous.end + 1 === number) previous.end = number;
      else groups.push({ start: number, end: number });
    }
    return groups.map(({ start, end }) => start === end ? String(start) : start + "–" + end).join(", ");
  }

  function reportPromotion(output, sheetName, title, promotion) {
    const { condition, products, benefits } = promotion;
    const purchase = condition && condition.purchase;
    const threshold = purchaseQuantity(purchase);
    const notes = originalNotes(condition);
    const primaryBenefits = benefits.filter(entry => entry.reward).length;
    for (const benefit of benefits.length ? benefits : [null]) {
      const context = condition || benefit;
      const gift = benefit ? giftDetails(benefit) : {};
      const marker = benefit && (benefit.reward || benefit.added);
      const issues = [];
      const references = [];
      const sharedLine = Boolean(title || cellText(context.row[columns.line]));
      let linked = "Da verificare";

      if (title) references.push("Titolo " + title.number);
      if (condition) references.push("Condizione " + condition.number);
      if (products.length) references.push("Prodotti " + ranges(products));
      if (benefit) {
        if (benefit.added && benefit.previousBenefit) references.push("Omaggio precedente " + benefit.previousBenefit);
        references.push("Omaggio " + benefit.number);
      }

      if (!condition) issues.push("condizione di acquisto assente nel blocco");
      else if (!threshold.unit) issues.push("soglia o unità di acquisto non riconosciuta");
      if (!benefit) issues.push("riga di omaggio assente nel blocco");
      else {
        if (!gift.unit) issues.push("quantità o unità dell’omaggio non riconosciuta");
        if (!hasCode(gift.code)) issues.push("codice dell’omaggio assente");
        if (!gift.description) issues.push("descrizione dell’omaggio assente");
        if (benefit.added && !benefit.previousBenefit) issues.push("riga con «+» senza un omaggio immediatamente precedente");
      }

      if (condition && benefit && condition.number === benefit.number) {
        linked = purchase.index === marker.index ? "Esplicito nella stessa cella" : "Dedotto da celle della stessa riga";
      } else if (condition && benefit && sharedLine && primaryBenefits === 1 && (!benefit.added || benefit.previousBenefit)) {
        linked = benefit.added ? "Dedotto dalla riga successiva con «+» nello stesso blocco" :
          "Dedotto dalla sequenza delle righe nello stesso blocco";
      } else if (condition && benefit) {
        issues.push("collegamento tra acquisto e omaggio non univoco");
      }
      if (notes.length) issues.push("significato delle note associate non esplicitato: " + notes.map(note => "«" + note + "»").join(", "));

      output.push([
        title ? title.text : cellText(context.row[columns.line]),
        purchase ? [purchase.text, ...notes].join("\n") : "",
        threshold.amount,
        threshold.unit,
        marker ? marker.text : "",
        gift.code,
        gift.description,
        gift.amount,
        gift.unit,
        sheetName,
        references.join("; "),
        linked,
        issues.length ? "Da verificare: " + issues.join("; ") + "." : ""
      ]);
    }
  }

  function freshPromotion(condition = null) {
    return { condition, products: [], benefits: [] };
  }

  function analyze(sheets) {
    const output = [headers.slice()];

    for (const { name, rows } of sheets) {
      let promotion = freshPromotion();
      let title = null;
      let currentLine = "";
      function finishPromotion() {
        if (promotion.condition || promotion.benefits.length) reportPromotion(output, name, title, promotion);
        promotion = freshPromotion();
      }

      rows.forEach((row, index) => {
        if (!row) return;
        const number = index + 1;
        const line = cellText(row[columns.line]).trim();
        const titleText = cellText(row[columns.title]);
        const itemCode = row[columns.code];
        const purchase = firstMarker(row, purchaseStart);
        const reward = firstMarker(row, rewardMarker);
        const sectionHeading = titleText && !hasCode(itemCode) && !purchase && !reward;
        const changedLine = line && currentLine && line !== currentLine;
        if (sectionHeading || changedLine) {
          finishPromotion();
          title = sectionHeading ? { text: titleText, number } : null;
          currentLine = "";
        }
        if (line) currentLine = line;

        const lastBenefit = promotion.benefits[promotion.benefits.length - 1];
        const previousBenefit = lastBenefit && lastBenefit.number + 1 === number ? lastBenefit.number : null;
        const added = previousBenefit || cellText(row[columns.giftDescription]) ?
          firstMarker(row, continuation) : null;
        const entry = { row, number, purchase, reward, added, previousBenefit };

        if (purchase) {
          finishPromotion();
          promotion = freshPromotion(entry);
        }
        if (reward || added) {
          promotion.benefits.push(entry);
        } else if (promotion.condition && !promotion.benefits.length && hasCode(itemCode) && cellText(row[columns.text])) {
          promotion.products.push(number);
        }
      });

      finishPromotion();
    }

    if (output.length === 1) output.push(["Nessuna condizione di omaggio riconosciuta."]);
    return output;
  }

  return { analyze };
});
