/**
 * ==========================================
 * BROKER SYNC — pluggable position feeds
 * ==========================================
 * Optional. Nothing here runs unless a user configures a provider, and the menu
 * item stays hidden until they do. WealthScript works exactly as before for
 * anyone who tracks holdings by hand.
 *
 * Provider 1: IBKR Flex Web Service.
 *
 * Design contract, inherited from repairFormulas(): sync UPDATES what it owns
 * and never deletes. Tickers that disappear are zeroed and flagged, not
 * removed. Rows belonging to other accounts are never touched. A user override
 * in a cell sync doesn't own survives untouched.
 */

const FLEX_BASE = "https://ndcdyn.interactivebrokers.com/AccountManagement/FlexWebService";
const FLEX_VERSION = "3";
const FLEX_PROP_TOKEN = "wealthscript.flex.token";
const FLEX_PROP_QUERY = "wealthscript.flex.queryId";
const FLEX_PROP_ACCOUNT = "wealthscript.flex.accountName";

/** A sync that would shrink an account's block by more than this needs confirming. */
const SYNC_MAX_SHRINK = 0.30;

/* ------------------------------------------------------------------ *
 * PURE HELPERS
 * ------------------------------------------------------------------ */

/**
 * Builds the OCC-style option symbol used as the sheet's ticker for options.
 * GOOGLEFINANCE cannot price these, which is exactly why sync writes a literal
 * mark instead of a formula for option rows.
 *
 * @param {string} root - underlying symbol, e.g. "MSFT"
 * @param {string} expiry - yyyymmdd from Flex
 * @param {string} putCall - "C" or "P"
 * @param {number} strike
 * @returns {string} e.g. "MSFT260918C00545000"
 */
function _buildOccSymbol(root, expiry, putCall, strike) {
  const yymmdd = String(expiry || "").slice(2, 8);
  const cp = String(putCall || "").toUpperCase().charAt(0);
  const strikeInt = Math.round(Number(strike) * 1000);
  let padded = String(strikeInt);
  while (padded.length < 8) padded = "0" + padded;
  return `${String(root || "").toUpperCase()}${yymmdd}${cp}${padded}`;
}

/** Pure helper: a Flex numeric attribute, or NaN when it is absent or blank. */
function _flexNumber(value) {
  const text = String(value === undefined || value === null ? "" : value).trim();
  return text ? Number(text) : NaN;
}

/**
 * Pure helper: explains why _normaliseFlexPosition() returned null.
 *
 * Harmless rows must not block a sync: an explicit zero quantity is a closed
 * position, and a zero mark with a zero value is a worthless one. Neither
 * changes net worth. Anything else is unreadable and must stop the sync.
 *
 * @param {Object<string,string>} attrs
 * @returns {{harmless: boolean, worthless: boolean, label: string, reason: string}}
 */
function _explainUnreadPosition(attrs) {
  const label = String(attrs.symbol || attrs.underlyingSymbol || "").trim() || "(no symbol)";
  const verdict = (harmless, worthless, reason) =>
    ({ harmless: harmless, worthless: worthless, label: label, reason: reason });

  const qty = _flexNumber(attrs.position);
  const mark = _flexNumber(attrs.markPrice);
  const value = _flexNumber(attrs.positionValue);

  if (qty === 0) return verdict(true, false, "closed");
  if (isFinite(qty)) return verdict(false, false, "no Symbol");
  if (mark === 0 && value === 0) return verdict(true, true, "worth 0 and no Quantity in the report");
  if (!isFinite(mark)) return verdict(false, false, "no Quantity, and no MarkPrice to work it out from");
  if (!isFinite(value)) return verdict(false, false, "no Quantity, and no PositionValue to work it out from");
  return verdict(false, false, `no Quantity, and it can't be worked out (mark ${mark}, value ${value})`);
}

/**
 * Normalises one Flex OpenPosition into a sheet row spec.
 *
 * Options are quoted per share by Flex; the sheet carries price per CONTRACT so
 * that quantity stays in contracts and matches your brokerage statement. Hence
 * price = markPrice * multiplier.
 *
 * @param {Object} attrs - attribute map from an <OpenPosition> element
 * @returns {{ticker: string, quantity: number, price: number, category: string, isOption: boolean}|null}
 */
function _normaliseFlexPosition(attrs) {
  if (!attrs) return null;

  const cat = String(attrs.assetCategory || "").toUpperCase();
  const mark = _flexNumber(attrs.markPrice);
  const isOption = (cat === "OPT" || cat === "FOP");
  const multiplier = Number(attrs.multiplier) || (isOption ? 100 : 1);

  // Quantity is only present when the Flex Query includes the Position field.
  // When it is absent, derive it: positionValue = qty * markPrice * multiplier.
  // Reporting a position with an unknowable quantity as "closed" would be far
  // worse than refusing, so return null and let the caller count the failure.
  // A blank attribute counts as absent: Number("") is 0, not NaN.
  let qty = _flexNumber(attrs.position);
  if (!isFinite(qty)) {
    const value = _flexNumber(attrs.positionValue);
    if (isFinite(value) && isFinite(mark) && mark !== 0 && multiplier !== 0) {
      qty = value / (mark * multiplier);
      // Share counts are whole or finely fractional; scrub float noise.
      qty = Math.abs(qty - Math.round(qty)) < 1e-6 ? Math.round(qty) : Number(qty.toFixed(6));
    }
  }
  if (!isFinite(qty) || qty === 0) return null;

  const ticker = isOption
    ? _buildOccSymbol(attrs.underlyingSymbol || attrs.symbol, attrs.expiry || attrs.expirationDate,
                      attrs.putCall, attrs.strike)
    : String(attrs.symbol || "").trim();

  if (!ticker) return null;

  return {
    ticker: ticker,
    quantity: qty,
    price: isFinite(mark) ? mark * (isOption ? multiplier : 1) : null,
    category: isOption ? "Option" : (cat === "STK" ? "Stock" : (cat || "Other")),
    isOption: isOption
  };
}

/**
 * Turns a Flex cash balance into a sheet row spec.
 * USD cash is priced at 1; foreign cash gets a live FX formula so the sheet
 * keeps converting after the sync run.
 *
 * @param {string} currency
 * @param {number} amount
 * @returns {{ticker: string, quantity: number, priceFormula: string, category: string}|null}
 */
function _normaliseFlexCash(currency, amount) {
  const cur = String(currency || "").toUpperCase().trim();
  const qty = Number(amount);
  if (!cur || cur === "BASE_SUMMARY" || !isFinite(qty) || qty === 0) return null;

  return {
    ticker: "Cash",
    quantity: qty,
    priceFormula: cur === "USD" ? "=1" : `=IFERROR(GOOGLEFINANCE("CURRENCY:${cur}USD"),1)`,
    category: "Cash",
    currency: cur
  };
}

/**
 * Plans a wholesale rebuild of one account's block on the Holdings grid.
 *
 * The feed is authoritative for the account it owns, so the block is rewritten
 * rather than reconciled row by row. Match-and-update produced a worse failure
 * mode: a feed that returned nothing looked identical to every position having
 * been closed, and quietly zeroed the lot.
 *
 * Guards, in order:
 *  - a feed carrying no positions is a failed feed, never an emptied account
 *  - a feed that would shrink the block by more than SYNC_MAX_SHRINK is
 *    reported as unsafe and applied only on explicit confirmation
 *  - the target block must be contiguous and consist only of rows this account
 *    already owns plus blank rows, so another account is never overwritten
 *
 * An account with no existing rows is bootstrapped into the first writable run
 * long enough to hold it — nothing has to be laid out by hand first. If the
 * account's current position can't fit the feed, the block relocates to a run
 * that can, and the old rows are cleared.
 *
 * @param {Array<Array<*>>} existingRows - A..G values starting at firstRow
 * @param {Array<Object>} positions - normalised specs
 * @param {string} accountName
 * @param {number} firstRow
 * @param {number} lastRow
 * @returns {{ok: boolean, reason: string, startRow: number, writes: Array, clears: Array, removed: Array, shrinkRatio: number}}
 */
function _planBlockSync(existingRows, positions, accountName, firstRow, lastRow) {
  const acct = String(accountName).trim();
  const fail = reason => ({ ok: false, reason: reason, startRow: 0, writes: [], clears: [], removed: [], shrinkRatio: 0 });

  if (!positions || !positions.length) {
    return fail("The feed returned no positions. Nothing was changed — a feed carrying " +
                "nothing is a failed request, not an emptied account.");
  }

  const ownedSet = {}, blankSet = {};
  const owned = [];
  for (let i = 0; i < existingRows.length; i++) {
    const row = firstRow + i;
    const a = String(existingRows[i][0] || "").trim();
    if (a === acct) {
      owned.push({ row: row, ticker: String(existingRows[i][2] || "").trim() });
      ownedSet[row] = true;
    } else if (!a) {
      blankSet[row] = true;
    }
  }

  const needed = positions.length;
  const writable = r => !!(ownedSet[r] || blankSet[r]);

  /** Length of the writable run starting at `start`. */
  const runFrom = start => {
    let n = 0;
    for (let r = start; r <= lastRow && writable(r); r++) n++;
    return n;
  };

  // Prefer to rewrite in place, anchored on the account's first existing row.
  // Otherwise look for any writable run long enough — which is also how an
  // account with NO existing rows gets bootstrapped.
  let startRow = null, relocated = false;

  if (owned.length && runFrom(owned[0].row) >= needed) {
    startRow = owned[0].row;
  } else {
    for (let r = firstRow; r <= lastRow - needed + 1; r++) {
      if (runFrom(r) >= needed) { startRow = r; relocated = owned.length > 0; break; }
    }
  }

  if (startRow === null) {
    return fail(`Need ${needed} consecutive rows for "${acct}" but the Holdings tab has ` +
                `no run that long. Free up space (or add rows) and re-run.`);
  }

  const bootstrap = owned.length === 0;
  const endRow = startRow + needed - 1;
  const writes = positions.map((spec, i) => ({ row: startRow + i, spec: spec }));

  // Owned rows outside the new block are stale and get cleared.
  const clears = [], removed = [];
  owned.forEach(o => {
    if (o.row >= startRow && o.row <= endRow) return;
    clears.push(o.row);
    if (o.ticker) removed.push(o.ticker);
  });

  const shrinkRatio = owned.length ? Math.max(0, (owned.length - needed) / owned.length) : 0;

  return { ok: true, reason: "", startRow: startRow, writes: writes, clears: clears,
           removed: removed, shrinkRatio: shrinkRatio, bootstrap: bootstrap, relocated: relocated };
}

/**
 * Plans a sync against the existing Holdings grid.
 *
 * Matching key is (account, ticker). For cash the key includes currency, since
 * one account can hold several currencies all tickered "Cash".
 *
 * @param {Array<Array<*>>} existingRows - A..G values starting at firstRow
 * @param {Array<Object>} positions - normalised specs
 * @param {string} accountName - the Holdings column A value this sync owns
 * @param {number} firstRow
 * @param {number} maxRow - last usable row
 * @returns {{updates: Array, additions: Array, zeroed: Array, notes: Array}}
 */
function _planHoldingsSync(existingRows, positions, accountName, firstRow, maxRow) {
  const updates = [], additions = [], zeroed = [], notes = [];
  const acct = String(accountName).trim();
  const keyOf = p => `${p.ticker}||${p.currency || ""}`;

  // Index existing rows owned by this account.
  const owned = {};
  const firstFree = [];
  for (let i = 0; i < existingRows.length; i++) {
    const row = firstRow + i;
    const rowAcct = String(existingRows[i][0] || "").trim();
    if (!rowAcct) { firstFree.push(row); continue; }
    if (rowAcct !== acct) continue;
    const ticker = String(existingRows[i][2] || "").trim();
    const cur = String(existingRows[i][6] || "").trim().toUpperCase();
    owned[`${ticker}||${ticker === "Cash" ? cur : ""}`] = { row: row, quantity: existingRows[i][3] };
  }

  const seen = {};
  positions.forEach(p => {
    const key = keyOf(p);
    seen[key] = true;
    const match = owned[key];

    if (match) {
      updates.push({ row: match.row, spec: p, wasQuantity: match.quantity });
    } else {
      const row = firstFree.shift();
      if (row === undefined || row > maxRow) {
        notes.push(`No free row for ${p.ticker} — add rows to the Holdings tab and re-run.`);
        return;
      }
      additions.push({ row: row, spec: p });
    }
  });

  // Positions that vanished: zero the quantity, never delete the row. A closed
  // position is information; a missing row is a gap you can't audit.
  Object.keys(owned).forEach(key => {
    if (seen[key]) return;
    if (Number(owned[key].quantity) === 0) return;
    zeroed.push({ row: owned[key].row, ticker: key.split("||")[0] });
  });

  return { updates: updates, additions: additions, zeroed: zeroed, notes: notes };
}

/**
 * Pure helper: extracts attribute maps for a given element name from Flex XML.
 * Written against a string rather than XmlService so it is unit testable.
 *
 * @param {string} xml
 * @param {string} tagName - e.g. "OpenPosition"
 * @returns {Array<Object<string,string>>}
 */
function _extractFlexElements(xml, tagName) {
  const out = [];
  const re = new RegExp(`<${tagName}\\b([^>]*?)/?>`, "g");
  let m;
  while ((m = re.exec(String(xml || ""))) !== null) {
    const attrs = {};
    const attrRe = /([A-Za-z_][\w:.-]*)\s*=\s*"([^"]*)"/g;
    let a;
    while ((a = attrRe.exec(m[1])) !== null) attrs[a[1]] = a[2];
    out.push(attrs);
  }
  return out;
}

/**
 * Pure helper: parses the wizard's account setting.
 *
 * Two forms are accepted:
 *  - "IBKR"                          one account, everything goes under this name
 *  - "U111=Taxable, U222=Roth IRA"   one Holdings name per IBKR account id
 * Two ids may share a name, which deliberately combines them into one block.
 *
 * @param {string} text
 * @returns {{ok: boolean, error: string, single: string, byId: Object<string,string>, names: Array<string>}}
 */
function _parseFlexAccounts(text) {
  const raw = String(text || "").trim();
  const fail = error => ({ ok: false, error: error, single: "", byId: {}, names: [] });
  if (!raw) return fail("No account name entered.");
  if (raw.indexOf("=") === -1) return { ok: true, error: "", single: raw, byId: {}, names: [raw] };

  const byId = {}, names = [];
  const entries = raw.split(/[,;\n]/).map(e => e.trim()).filter(e => e);
  for (let i = 0; i < entries.length; i++) {
    const at = entries[i].indexOf("=");
    const id = entries[i].slice(0, Math.max(at, 0)).trim().toUpperCase();
    const name = entries[i].slice(at + 1).trim();
    if (at === -1 || !id || !name) {
      return fail(`Could not read "${entries[i]}". Use AccountID=Name, separated by commas.`);
    }
    if (byId[id]) return fail(`Account ${id} is listed twice.`);
    byId[id] = name;
    if (names.indexOf(name) === -1) names.push(name);
  }
  return { ok: true, error: "", single: "", byId: byId, names: names };
}

/**
 * Pure helper: reads a Flex report into positions per IBKR account id.
 *
 * A multi-account query nests each account in its own <FlexStatement>. An
 * element's own accountId wins when present, so a consolidated statement still
 * splits correctly provided the query includes that field.
 *
 * @param {string} xml
 * @returns {{byId: Object<string,Array<Object>>, unreadable: Array<string>, skipped: Array<string>}}
 */
function _readFlexAccounts(xml) {
  const text = String(xml || "");
  const byId = {};
  const unreadable = [], skipped = [];

  const starts = [];
  const re = /<FlexStatement\b[^>]*>/g;
  let m;
  while ((m = re.exec(text)) !== null) starts.push(m.index);
  const chunks = starts.length ? starts.map((at, i) => text.slice(at, starts[i + 1])) : [text];

  chunks.forEach(chunk => {
    const head = _extractFlexElements(chunk, "FlexStatement")[0] || {};
    const statementId = String(head.accountId || "").trim().toUpperCase();
    const idOf = attrs => {
      const own = String(attrs.accountId || "").trim().toUpperCase();
      return own && own !== "-" ? own : statementId;
    };
    const bucket = attrs => byId[idOf(attrs)] || (byId[idOf(attrs)] = []);
    const before = Object.keys(byId).length;

    _extractFlexElements(chunk, "OpenPosition").forEach(a => {
      const p = _normaliseFlexPosition(a);
      if (p) { bucket(a).push(p); return; }
      const why = _explainUnreadPosition(a);
      const text = `${idOf(a) ? idOf(a) + " " : ""}${why.label}: ${why.reason}`;
      if (!why.harmless) unreadable.push(text);
      else if (why.worthless) skipped.push(text);
    });
    _extractFlexElements(chunk, "CashReportCurrency").forEach(a => {
      const c = _normaliseFlexCash(a.currency, a.endingCash || a.endingSettledCash);
      if (c) bucket(a).push(c);
    });

    // Remember an account that reported nothing, so it is named rather than lost.
    if (statementId && Object.keys(byId).length === before) bucket(head);
  });

  return { byId: byId, unreadable: unreadable, skipped: skipped };
}

/**
 * Pure helper: assigns each reported account's positions to a Holdings name.
 *
 * Refuses the whole feed on any mismatch between the report and the mapping.
 * Guessing would either merge accounts with different tax treatment or leave
 * money off the sheet without saying so.
 *
 * @param {Object<string,Array<Object>>} byId - from _readFlexAccounts()
 * @param {Object} accounts - from _parseFlexAccounts()
 * @returns {{ok: boolean, reason: string, groups: Array<{name: string, positions: Array}>, empty: Array<string>}}
 */
function _groupFlexAccounts(byId, accounts) {
  const fail = reason => ({ ok: false, reason: reason, groups: [], empty: [] });
  const ids = Object.keys(byId);

  if (accounts.single) {
    if (ids.length > 1) {
      return fail(`The Flex report contains ${ids.length} accounts, but only one name ` +
        `("${accounts.single}") is configured.\n\nRun ⚙️ Reconfigure IBKR Flex and, in step 3, ` +
        `enter a name for each account:\n\n${ids.map(id => `${id}=Name`).join(", ")}`);
    }
    return { ok: true, reason: "", empty: [],
             groups: [{ name: accounts.single, positions: ids.length ? byId[ids[0]] : [] }] };
  }

  const unmapped = ids.filter(id => !accounts.byId[id]);
  if (unmapped.length) {
    return fail(`The Flex report contains account(s) with no name configured: ` +
      `${unmapped.map(id => id || "(no account id)").join(", ")}.\n\nAdd them in step 3 of ` +
      `⚙️ Reconfigure IBKR Flex, or remove them from the Flex Query.`);
  }
  const missing = Object.keys(accounts.byId).filter(id => !byId[id]);
  if (missing.length) {
    return fail(`The Flex report is missing configured account(s): ${missing.join(", ")}.\n\n` +
      `In Client Portal, edit the Flex Query and select every account under Accounts.`);
  }

  const all = accounts.names.map(name => ({
    name: name,
    positions: ids.filter(id => accounts.byId[id] === name)
      .reduce((acc, id) => acc.concat(byId[id]), [])
  }));
  const groups = all.filter(g => g.positions.length);
  if (!groups.length) return fail("The feed returned no positions for any account. Nothing was changed.");
  return { ok: true, reason: "", groups: groups,
           empty: all.filter(g => !g.positions.length).map(g => g.name) };
}

/**
 * Pure helper: plans every account's block before anything is written, so one
 * account that doesn't fit cannot leave the sheet half synced. Each plan sees
 * the grid as the previous ones will leave it; apply them in order.
 *
 * @param {Array<Array<*>>} existingRows - A..G values starting at firstRow
 * @param {Array<{name: string, positions: Array}>} groups
 * @param {number} firstRow
 * @param {number} lastRow
 * @returns {{ok: boolean, reason: string, plans: Array<Object>}}
 */
function _planAccountSyncs(existingRows, groups, firstRow, lastRow) {
  const grid = existingRows.map(r => r.slice());
  const plans = [];
  for (let i = 0; i < groups.length; i++) {
    const plan = _planBlockSync(grid, groups[i].positions, groups[i].name, firstRow, lastRow);
    if (!plan.ok) return { ok: false, reason: plan.reason, plans: [] };
    plan.accountName = groups[i].name;
    plan.writes.forEach(w => {
      grid[w.row - firstRow][0] = plan.accountName;
      grid[w.row - firstRow][2] = w.spec.ticker;
    });
    plan.clears.forEach(r => { grid[r - firstRow][0] = ""; grid[r - firstRow][2] = ""; });
    plans.push(plan);
  }
  return { ok: true, reason: "", plans: plans };
}

/**
 * Pure helper: reads Status / ErrorCode / ErrorMessage from a Flex response.
 * @param {string} xml
 * @returns {{ok: boolean, referenceCode: string, error: string}}
 */
function _parseFlexEnvelope(xml) {
  const pick = tag => {
    const m = new RegExp(`<${tag}>([^<]*)</${tag}>`).exec(String(xml || ""));
    return m ? m[1].trim() : "";
  };
  const status = pick("Status");
  const code = pick("ErrorCode");
  const message = pick("ErrorMessage");

  return {
    ok: status === "Success",
    referenceCode: pick("ReferenceCode"),
    error: status === "Success" ? "" : (code ? `${code}: ${message}` : (message || "Unknown Flex error"))
  };
}

/* ------------------------------------------------------------------ *
 * WIZARD & FETCH
 * ------------------------------------------------------------------ */

/** True when a Flex token, query id and account setting are all configured. */
function isIbkrFlexConfigured() {
  const p = PropertiesService.getDocumentProperties();
  return !!(p.getProperty(FLEX_PROP_TOKEN) && p.getProperty(FLEX_PROP_QUERY) && p.getProperty(FLEX_PROP_ACCOUNT));
}

/**
 * Menu action: collects Flex credentials.
 * Stored in DocumentProperties, never in a cell — a token in a sheet is visible
 * to every collaborator and would ride along into the Gist/Drive backups.
 */
function setupIbkrFlexWizard() {
  const ui = SpreadsheetApp.getUi();
  const props = PropertiesService.getDocumentProperties();

  // On reconfigure a blank answer keeps the stored value, so renewing an
  // expired token doesn't mean re-entering everything else.
  const oldToken = props.getProperty(FLEX_PROP_TOKEN) || "";
  const oldQuery = props.getProperty(FLEX_PROP_QUERY) || "";
  const oldAccounts = props.getProperty(FLEX_PROP_ACCOUNT) || "";

  const tokenRes = ui.prompt("IBKR Flex — step 1 of 3",
    "Paste your Flex Web Service token.\n\n" +
    "Client Portal > Performance & Reports > Flex Queries >\n" +
    "Flex Web Service Configuration > Generate New Token.\n\n" +
    "IMPORTANT: set 'Should Expire After' to the longest option. The\n" +
    "default is 6 hours, which will break scheduled syncs.\n" +
    "Leave 'Valid For IP Address' BLANK — Google's servers change IP." +
    (oldToken ? "\n\nLeave blank to keep the current token." : ""),
    ui.ButtonSet.OK_CANCEL);
  if (tokenRes.getSelectedButton() !== ui.Button.OK) return;
  const token = String(tokenRes.getResponseText()).trim() || oldToken;
  if (!token) { ui.alert("No token entered — setup cancelled."); return; }

  const queryRes = ui.prompt("IBKR Flex — step 2 of 3",
    "Paste your Flex Query ID (the numeric id shown next to the query)." +
    (oldQuery ? `\n\nLeave blank to keep the current one (${oldQuery}).` : ""),
    ui.ButtonSet.OK_CANCEL);
  if (queryRes.getSelectedButton() !== ui.Button.OK) return;
  const queryId = String(queryRes.getResponseText()).trim() || oldQuery;

  const acctRes = ui.prompt("IBKR Flex — step 3 of 3",
    "Which Account Name on the Brokerage Holdings tab does this feed own?\n\n" +
    "One account: enter its name, e.g. IBKR\n" +
    "Several accounts: enter ID=Name pairs separated by commas, e.g.\n" +
    "U1111111=IBKR, U2222222=IBKR Roth, U3333333=IBKR Joint\n\n" +
    "Names must match column A exactly. Sync only ever writes to rows\n" +
    "carrying these names; everything else is left alone." +
    (oldAccounts ? `\n\nLeave blank to keep the current setting (${oldAccounts}).` : ""),
    ui.ButtonSet.OK_CANCEL);
  if (acctRes.getSelectedButton() !== ui.Button.OK) return;
  const accountText = String(acctRes.getResponseText()).trim() || oldAccounts;

  if (!queryId || !accountText) { ui.alert("Incomplete — setup cancelled."); return; }
  const accounts = _parseFlexAccounts(accountText);
  if (!accounts.ok) { ui.alert(`${accounts.error}\n\nSetup cancelled — nothing was changed.`); return; }

  // Rows under a name the sync no longer owns stay put and would be counted
  // alongside the same positions written under the new name.
  const dropped = _parseFlexAccounts(oldAccounts).names.filter(n => accounts.names.indexOf(n) === -1);

  props.setProperty(FLEX_PROP_TOKEN, token);
  props.setProperty(FLEX_PROP_QUERY, queryId);
  props.setProperty(FLEX_PROP_ACCOUNT, accountText);

  ui.alert("✅ IBKR Flex configured.\n\n" +
    (dropped.length ? `⚠️ Sync no longer manages: ${dropped.join(", ")}. Delete any leftover rows under ` +
      "that name on the Holdings tab, or those positions will be counted twice.\n\n" : "") +
    "Reload the sheet to see '🔗 Sync IBKR Positions' in the menu.\n\n" +
    "Run it manually first and read the report before scheduling it.");
}

/**
 * Two-step Flex fetch: request a report, wait, then retrieve it.
 * @returns {{ok: boolean, xml: string, error: string}}
 */
function _fetchFlexStatement() {
  const props = PropertiesService.getDocumentProperties();
  const token = props.getProperty(FLEX_PROP_TOKEN);
  const queryId = props.getProperty(FLEX_PROP_QUERY);
  if (!token || !queryId) return { ok: false, xml: "", error: "IBKR Flex is not configured." };

  // Flex rejects requests without a User-Agent identifying the client.
  const opts = { method: "get", muteHttpExceptions: true, headers: { "User-Agent": "GoogleAppsScript/1.0" } };

  try {
    const sendUrl = `${FLEX_BASE}/SendRequest?t=${encodeURIComponent(token)}&q=${encodeURIComponent(queryId)}&v=${FLEX_VERSION}`;
    const sendXml = UrlFetchApp.fetch(sendUrl, opts).getContentText();
    const env = _parseFlexEnvelope(sendXml);
    if (!env.ok) return { ok: false, xml: "", error: env.error };

    // The report generates asynchronously; large queries need longer.
    for (let attempt = 0; attempt < 5; attempt++) {
      Utilities.sleep(5000);
      const getUrl = `${FLEX_BASE}/GetStatement?t=${encodeURIComponent(token)}&q=${encodeURIComponent(env.referenceCode)}&v=${FLEX_VERSION}`;
      const xml = UrlFetchApp.fetch(getUrl, opts).getContentText();
      if (xml.indexOf("<FlexQueryResponse") > -1) return { ok: true, xml: xml, error: "" };

      const err = _parseFlexEnvelope(xml);
      // 1019 = statement still generating; anything else is terminal.
      if (err.error.indexOf("1019") === -1) return { ok: false, xml: "", error: err.error };
    }
    return { ok: false, xml: "", error: "Flex report did not finish generating in time. Try again." };
  } catch (e) {
    return { ok: false, xml: "", error: String(e) };
  }
}

/* ------------------------------------------------------------------ *
 * SYNC
 * ------------------------------------------------------------------ */

/**
 * Menu action: rebuilds each configured IBKR account's block on the Brokerage Holdings tab.
 *
 * Column B is never written. In the stock layout it is a plain text category;
 * many users replace it with their own classification formula, and the sync has
 * no business overwriting either.
 *
 * @param {SpreadsheetApp.Spreadsheet} [ss_inject]
 * @param {boolean} [silent=false]
 * @returns {{written: number, cleared: number, notes: Array<string>}}
 */
function syncIbkrPositions(ss_inject, silent = false) {
  silent = _resolveSilent(silent, _isInteractive());
  const ss = _resolveSpreadsheet(ss_inject);
  const sheet = ss.getSheetByName("Brokerage Holdings");
  const props = PropertiesService.getDocumentProperties();
  const accounts = _parseFlexAccounts(props.getProperty(FLEX_PROP_ACCOUNT));
  const ui = silent ? null : SpreadsheetApp.getUi();

  const bail = notes => ({ written: 0, cleared: 0, notes: notes });

  if (!sheet) return bail(["Brokerage Holdings tab not found."]);
  if (!accounts.ok) return bail(["IBKR Flex is not configured."]);

  const headerProblems = _auditHeaders(ss);
  if (headerProblems.length) {
    const msg = ["🛑 Sync aborted — the Holdings header row doesn't match the expected layout.", ""]
      .concat(headerProblems.map(h => "  • " + h))
      .concat(["", "Sync writes by column position. Fix the headers first."]).join("\n");
    if (ui) ui.alert(msg);
    return bail(headerProblems);
  }

  const fetched = _fetchFlexStatement();
  if (!fetched.ok) {
    const hint = fetched.error.indexOf("1012") === 0
      ? "\n\nGenerate a new token in Client Portal (Performance & Reports > Flex Queries >\n" +
        "Flex Web Service Configuration), then run ⚙️ Reconfigure IBKR Flex and paste it.\n" +
        "Leave the other two steps blank to keep them."
      : "";
    if (ui) ui.alert(`🛑 IBKR Flex request failed.\n\n${fetched.error}${hint}`);
    return bail([fetched.error]);
  }

  const report = _readFlexAccounts(fetched.xml);

  // If the report carried positions we could not read, stop. Writing a partial
  // block would silently drop whatever failed to parse.
  if (report.unreadable.length) {
    const msg = [`🛑 Sync aborted — ${report.unreadable.length} position(s) in the Flex report could not be read.`, ""]
      .concat(report.unreadable.slice(0, 15).map(t => "  • " + t))
      .concat(["", "In Client Portal, edit the Flex Query and enable Quantity (Position) in the",
        "Open Positions section, along with Symbol, MarkPrice, PositionValue and Multiplier.",
        "", "Nothing was changed."]).join("\n");
    if (ui) ui.alert(msg);
    return bail(report.unreadable);
  }

  const rows = sheet.getRange(HOLDINGS_FIRST_ROW, 1, HOLDINGS_NUM_ROWS, 7).getValues();
  const grouped = _groupFlexAccounts(report.byId, accounts);
  const planned = grouped.ok
    ? _planAccountSyncs(rows, grouped.groups, HOLDINGS_FIRST_ROW, HOLDINGS_LAST_ROW)
    : grouped;

  if (!planned.ok) {
    if (ui) ui.alert(`🛑 Sync aborted.\n\n${planned.reason}`);
    return bail([planned.reason]);
  }
  const plans = planned.plans;

  const shrinking = plans.filter(p => p.shrinkRatio > SYNC_MAX_SHRINK);
  if (shrinking.length) {
    const summary = shrinking.map(p => `${p.accountName}: ${Math.round(p.shrinkRatio * 100)}%`).join(", ");
    const question = ["⚠️ This sync would remove a large share of existing rows.", ""]
      .concat(shrinking.map(p => `  • ${p.accountName}: ${Math.round(p.shrinkRatio * 100)}% fewer rows, ` +
        `${p.writes.length} position(s) in the feed` +
        (p.removed.length ? `. Disappearing: ${p.removed.slice(0, 20).join(", ")}` : "")))
      .concat(["", "A drop this large usually means an incomplete feed rather than closed",
        "positions. Proceed anyway?"]).join("\n");
    if (!ui) return bail([`Refused: would remove too many rows (${summary}) (silent mode)`]);
    if (ui.alert("Unusually large change", question, ui.ButtonSet.YES_NO) !== ui.Button.YES) {
      ui.alert("Cancelled — nothing was changed.");
      return bail(["Cancelled by user"]);
    }
  }

  plans.forEach(plan => _applyBlockPlan(sheet, plan));

  // Sync legitimately reshapes the grid, so the accepted baseline moves with it.
  _saveFormulaBaseline(ss);

  const notes = grouped.empty.map(n => `${n}: no positions or cash in the feed — its rows were left unchanged.`)
    .concat(report.skipped.map(t => `Skipped ${t}`));
  const names = plans.map(p => p.accountName);
  _auditBrokerageLinks(ss).orphaned.filter(o => names.indexOf(o.account) > -1).forEach(o =>
    notes.push(`${o.account}: no Brokerage row on the Dashboard & Ledger tab, so it is NOT counted in ` +
               "your net worth. Add a row with this exact name, then run 🛠 Repair Formulas."));

  if (ui) {
    const lines = ["✅ IBKR sync complete.", ""];
    plans.forEach(p => {
      const verb = p.bootstrap ? "created" : (p.relocated ? "rebuilt and MOVED" : "rebuilt");
      lines.push(`${p.accountName}: ${verb}, ${p.writes.length} row(s) ` +
        `(rows ${p.startRow}–${p.startRow + p.writes.length - 1}), ${p.clears.length} stale row(s) cleared`);
      if (p.removed.length) lines.push(`  No longer held: ${p.removed.slice(0, 15).join(", ")}`);
    });
    if (plans.some(p => p.relocated)) {
      lines.push("", "A block moves when it outgrows its previous position.",
                     "Check that its Dashboard row still totals correctly.");
    }
    if (notes.length) lines.push("", ...notes.map(n => "⚠️ " + n));
    lines.push("", "Option marks are end-of-day from the Flex statement.",
                   "Equities keep live GOOGLEFINANCE prices.");
    ui.alert(lines.join("\n"));
  }

  const total = key => plans.reduce((n, p) => n + p[key].length, 0);
  return { written: total("writes"), cleared: total("clears"), notes: notes };
}

/**
 * Writes one planned account block to the Holdings tab.
 * @param {SpreadsheetApp.Sheet} sheet
 * @param {Object} plan - from _planAccountSyncs()
 */
function _applyBlockPlan(sheet, plan) {
  plan.writes.forEach(w => {
    const spec = w.spec;
    sheet.getRange(w.row, 1).setValue(plan.accountName);
    sheet.getRange(w.row, 3).setValue(spec.ticker);
    sheet.getRange(w.row, 4).setValue(spec.quantity);
    sheet.getRange(w.row, 7).setValue(spec.currency || "");

    if (spec.priceFormula) {
      sheet.getRange(w.row, 5).setFormula(spec.priceFormula);
    } else if (spec.isOption && spec.price !== null) {
      // GOOGLEFINANCE cannot price an OCC symbol, so the mark is a literal.
      // Refreshing it is the whole point of the sync.
      sheet.getRange(w.row, 5).setValue(spec.price);
    } else {
      // Equities keep a live formula so the sheet stays current between syncs
      // rather than freezing at the last statement's close.
      sheet.getRange(w.row, 5).setFormula(_holdingsRowFormulas(w.row).E);
    }
    sheet.getRange(w.row, 6).setFormula(_holdingsRowFormulas(w.row).F);
  });

  // Clear the DATA but restore the canonical formulas. Column F is a managed
  // range, so a bare clearContent() drops the formula count and makes the next
  // snapshot look like formula damage — the integrity check can't tell a
  // deliberate clear from a destructive one, and shouldn't have to.
  plan.clears.forEach(r => {
    sheet.getRange(r, 1, 1, 4).clearContent();   // A-D: account, category, ticker, quantity
    sheet.getRange(r, 7).clearContent();         // G: currency
    sheet.getRange(r, 5).setFormula(_holdingsRowFormulas(r).E);
    sheet.getRange(r, 6).setFormula(_holdingsRowFormulas(r).F);
  });
}
