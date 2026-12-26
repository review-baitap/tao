(function (window) {
  var LS_SETS = "eduprep_static_sets_v1";
  var LS_AI = "eduprep_static_ai_v1";
  var LS_ATTEMPTS = "eduprep_static_attempts_v1";
  var LS_TOKEN = "eduprep_static_token_v1";

  var memOutlines = {};
  var memExcels = {};
  var memJobs = {};

  function newId(prefix) {
    return prefix + "_" + Date.now().toString(36) + "_" + Math.random().toString(36).slice(2, 7);
  }

  function loadJson(key, fallback) {
    try {
      var raw = localStorage.getItem(key);
      return raw ? JSON.parse(raw) : fallback;
    } catch (e) {
      return fallback;
    }
  }

  function saveJson(key, val) {
    try {
      localStorage.setItem(key, JSON.stringify(val));
    } catch (e) {
      throw new Error("Bộ nhớ trình duyệt (localStorage) đã đầy. Vui lòng xóa bớt bộ đề cũ hoặc chạy bản máy chủ local.");
    }
  }

  function getAiCfg() {
    var def = { provider: "gemini", model: "gemini-2.5-flash", apiKey: "", baseUrl: "", chunkSize: 12000, teacherPin: "giaovien2026" };
    return Object.assign(def, loadJson(LS_AI, {}));
  }

  function maskKey(k) {
    if (!k) return "";
    if (k.length <= 8) return "****";
    return k.slice(0, 4) + "..." + k.slice(-4);
  }

  function normalizeText(input) {
    if (!input) return "";
    var s = String(input).trim().toLowerCase();
    try { s = s.normalize("NFD").replace(/[\u0300-\u036f]/g, ""); } catch (e) {}
    return s.replace(/đ/g, "d").replace(/Đ/g, "d");
  }

  function normalizeCode(code) {
    if (!code) return "";
    var s = normalizeText(code);
    s = s.replace(/^(cau hoi|cau|bai|question|q)\s*[:.\-#]*\s*/, "").replace(/\s+/g, "");
    var m = s.match(/^0*(\d+)([a-z]*)$/);
    return m ? (m[1] + m[2]) : s;
  }

  function detectOutlineMeta(doc) {
    var lines = (doc.rawText || "").split(/\r?\n/).map(function (l) { return l.trim(); }).filter(Boolean);
    for (var i = 0; i < Math.min(20, lines.length); i++) {
      var line = lines[i];
      var lower = line.toLowerCase();
      if (!doc.detectedTitle && (lower.indexOf("đề cương") >= 0 || lower.indexOf("ôn tập") >= 0 || lower.indexOf("bài tập") >= 0)) {
        doc.detectedTitle = line;
      }
      if (!doc.detectedSubject) {
        var subjects = ["Toán", "Vật lí", "Vật lý", "Hóa học", "Sinh học", "Ngữ văn", "Lịch sử", "Địa lí", "Địa lý", "Tiếng Anh", "Tin học", "Công nghệ", "GDCD", "Khoa học tự nhiên"];
        for (var j = 0; j < subjects.length; j++) {
          if (lower.indexOf(subjects[j].toLowerCase()) >= 0) {
            doc.detectedSubject = subjects[j];
            break;
          }
        }
      }
      if (!doc.detectedGrade) {
        for (var g = 12; g >= 1; g--) {
          if (lower.indexOf("lớp " + g) >= 0 || lower.indexOf("khối " + g) >= 0 || lower.endsWith(" " + g)) {
            doc.detectedGrade = "Lớp " + g;
            break;
          }
        }
      }
    }
    if (!doc.detectedTitle) doc.detectedTitle = (doc.fileName || "Đề cương").replace(/\.[^.]+$/, "");
  }

  // --- DOCX Browser Parser using JSZip ---
  async function parseDocxFile(file, uploadId) {
    if (!window.JSZip) throw new Error("Thư viện JSZip chưa tải xong. Vui lòng kiểm tra kết nối mạng.");
    var buf = await file.arrayBuffer();
    var zip = await window.JSZip.loadAsync(buf);

    var getEntry = function (target) {
      var norm = target.toLowerCase();
      var keys = Object.keys(zip.files);
      for (var i = 0; i < keys.length; i++) {
        if (keys[i].replace(/\\/g, "/").toLowerCase() === norm) return zip.files[keys[i]];
      }
      return null;
    };

    var rels = {};
    var relEntry = getEntry("word/_rels/document.xml.rels");
    if (relEntry) {
      var relXml = await relEntry.async("string");
      var relDoc = new DOMParser().parseFromString(relXml, "application/xml");
      var relNodes = relDoc.getElementsByTagName("*");
      for (var i = 0; i < relNodes.length; i++) {
        if (relNodes[i].localName === "Relationship") {
          rels[relNodes[i].getAttribute("Id")] = relNodes[i].getAttribute("Target") || "";
        }
      }
    }

    var mediaByTarget = {};
    var extractedMedia = [];
    var allKeys = Object.keys(zip.files);
    for (var k = 0; k < allKeys.length; k++) {
      var normKey = allKeys[k].replace(/\\/g, "/");
      if (normKey.toLowerCase().indexOf("word/media/") === 0 && !zip.files[allKeys[k]].dir) {
        var fname = normKey.split("/").pop();
        var ext = (fname.split(".").pop() || "png").toLowerCase();
        var mime = ext === "jpg" || ext === "jpeg" ? "image/jpeg" : (ext === "gif" ? "image/gif" : "image/png");
        var b64 = await zip.files[allKeys[k]].async("base64");
        var mi = { id: uploadId + "_" + fname, originalName: fname, url: "data:" + mime + ";base64," + b64, caption: fname };
        extractedMedia.push(mi);
        mediaByTarget[("media/" + fname).toLowerCase()] = mi;
        mediaByTarget[normKey.toLowerCase()] = mi;
      }
    }

    var docEntry = getEntry("word/document.xml");
    if (!docEntry) throw new Error("Không tìm thấy word/document.xml trong file .docx.");
    var docXml = await docEntry.async("string");
    var xdoc = new DOMParser().parseFromString(docXml, "application/xml");
    var body = null;
    var roots = xdoc.getElementsByTagName("*");
    for (var r = 0; r < roots.length; r++) {
      if (roots[r].localName === "body") { body = roots[r]; break; }
    }
    if (!body) throw new Error("Tệp .docx không có nội dung.");

    var extractParagraph = function (p) {
      var out = "";
      for (var i = 0; i < p.childNodes.length; i++) {
        var el = p.childNodes[i];
        if (el.nodeType !== 1) continue;
        if (el.localName === "r" || el.localName === "hyperlink") {
          var ts = el.getElementsByTagName("*");
          for (var j = 0; j < ts.length; j++) {
            var nd = ts[j];
            if (nd.localName === "t") out += nd.textContent || "";
            else if (nd.localName === "tab") out += " ";
            else if (nd.localName === "br") out += "\n";
            else if (nd.localName === "blip" || nd.localName === "imagedata") {
              var rId = nd.getAttribute("r:embed") || nd.getAttribute("r:id");
              if (rId && rels[rId]) {
                var mi = mediaByTarget[rels[rId].replace(/^\//, "").toLowerCase()];
                if (mi) out += " [[IMAGE:" + mi.url + "|" + mi.originalName + "]] ";
              }
            }
          }
        } else if (el.localName === "oMath" || el.localName === "oMathPara") {
          out += el.textContent || "";
        }
      }
      return out.trim();
    };

    var lines = [];
    for (var c = 0; c < body.childNodes.length; c++) {
      var child = body.childNodes[c];
      if (child.nodeType !== 1) continue;
      if (child.localName === "p") {
        var txt = extractParagraph(child);
        if (txt) lines.push(txt);
      } else if (child.localName === "tbl") {
        lines.push("[BẢNG]");
        var trs = child.childNodes;
        for (var r2 = 0; r2 < trs.length; r2++) {
          if (trs[r2].nodeType !== 1 || trs[r2].localName !== "tr") continue;
          var cells = [];
          for (var tc = 0; tc < trs[r2].childNodes.length; tc++) {
            var cellEl = trs[r2].childNodes[tc];
            if (cellEl.nodeType !== 1 || cellEl.localName !== "tc") continue;
            var ps = [];
            for (var p2 = 0; p2 < cellEl.childNodes.length; p2++) {
              if (cellEl.childNodes[p2].nodeType === 1 && cellEl.childNodes[p2].localName === "p") {
                var pt = extractParagraph(cellEl.childNodes[p2]);
                if (pt) ps.push(pt);
              }
            }
            cells.push(ps.join(" / "));
          }
          lines.push("| " + cells.join(" | ") + " |");
        }
        lines.push("[/BẢNG]");
      }
    }

    var rawText = lines.join("\n");
    var doc = {
      uploadId: uploadId,
      fileName: file.name,
      fileType: "docx",
      rawText: rawText,
      charCount: rawText.length,
      extractedMedia: extractedMedia,
      warnings: []
    };
    detectOutlineMeta(doc);
    return doc;
  }

  // --- Excel Sheet Analysis (SheetJS) ---
  function analyzeSheetStructure(sd) {
    if (!sd.rows || sd.rows.length === 0) { sd.detectedRole = "empty"; sd.headers = []; sd.columnMap = {}; return; }
    var normSheet = normalizeText(sd.name);
    if (normSheet.indexOf("huong dan") >= 0 || normSheet.indexOf("guide") >= 0) {
      sd.detectedRole = "instructions";
      sd.headerRowIndex = 0;
      sd.headers = sd.rows[0];
      sd.columnMap = {};
      return;
    }

    var bestRow = 0;
    var bestScore = 0;
    for (var r = 0; r < Math.min(8, sd.rows.length); r++) {
      var score = 0;
      var hasB = sd.rows[r].some(function (c) { var n0 = normalizeText(c); return n0 === "b" || n0 === "y b"; });
      sd.rows[r].forEach(function (cell) {
        var n = normalizeText(cell);
        if (!n) return;
        if (/^(cau|q|bai)\s*\d+$/.test(n)) score -= 5;
        if (n.indexOf("ma cau") >= 0 || n === "cau" || n === "stt" || n.indexOf("so thu tu") >= 0 || n.indexOf("question") >= 0 || n === "id") score += 3;
        if (n.indexOf("dap an") >= 0 || n.indexOf("answer") >= 0 || n === "y a" || (n === "a" && hasB) || n.indexOf("tra loi") >= 0) score += 3;
        if (n.indexOf("giai thich") >= 0 || n.indexOf("vi tri") >= 0 || n.indexOf("thu tu") >= 0 || n.indexOf("cot trai") >= 0 || n.indexOf("y chinh") >= 0 || n.indexOf("diem") >= 0) score += 2;
      });
      if (score > bestScore) { bestScore = score; bestRow = r; }
    }

    sd.headerRowIndex = bestRow;
    sd.headers = sd.rows[bestRow].slice();
    var cm = {};
    sd.headers.forEach(function (hdr, c) {
      var h = normalizeText(hdr);
      if (!h) return;
      if (cm.code === undefined && (h.indexOf("ma cau") >= 0 || h === "ma" || h === "cau" || h.indexOf("cau hoi") >= 0 || h === "stt" || h === "code" || h === "id")) cm.code = c;
      else if (cm.answer === undefined && (h === "dap an" || h === "dap an dung" || h.indexOf("dap an tham khao") >= 0 || h === "answer" || h === "key")) cm.answer = c;
      else if (cm.equivalents === undefined && h.indexOf("tuong duong") >= 0) cm.equivalents = c;
      else if (cm.explanation === undefined && (h.indexOf("giai thich") >= 0 || h.indexOf("loi giai") >= 0)) cm.explanation = c;
      else if (cm.statement_a === undefined && (h === "y a" || h === "a")) cm.statement_a = c;
      else if (cm.statement_b === undefined && (h === "y b" || h === "b")) cm.statement_b = c;
      else if (cm.statement_c === undefined && (h === "y c" || h === "c")) cm.statement_c = c;
      else if (cm.statement_d === undefined && (h === "y d" || h === "d")) cm.statement_d = c;
      else if (cm.slot === undefined && (h.indexOf("vi tri") >= 0 || h.indexOf("cho trong") >= 0)) cm.slot = c;
      else if (cm.left_item === undefined && h.indexOf("cot trai") >= 0) cm.left_item = c;
      else if (cm.right_match === undefined && (h.indexOf("dap an tuong ung") >= 0 || h.indexOf("cot phai") >= 0)) cm.right_match = c;
      else if (cm.order_pos === undefined && (h.indexOf("thu tu") >= 0 || h.indexOf("vi tri dung") >= 0)) cm.order_pos = c;
      else if (cm.content === undefined && h.indexOf("noi dung") >= 0) cm.content = c;
      else if (cm.key_points === undefined && (h.indexOf("y chinh") >= 0 || h.indexOf("tieu chi") >= 0)) cm.key_points = c;
      else if (cm.max_score === undefined && h.indexOf("diem") >= 0) cm.max_score = c;
      else if (cm.answer === undefined && h.indexOf("dap an") >= 0) cm.answer = c;
    });
    sd.columnMap = cm;

    if (normSheet.indexOf("trac nghiem") >= 0 || normSheet.indexOf("mcq") >= 0) sd.detectedRole = "mcq";
    else if (normSheet.indexOf("dung sai") >= 0 || cm.statement_a !== undefined) sd.detectedRole = "true_false";
    else if (normSheet.indexOf("tra loi ngan") >= 0 || cm.equivalents !== undefined) sd.detectedRole = "short_answer";
    else if (normSheet.indexOf("dien khuyet") >= 0 || cm.slot !== undefined) sd.detectedRole = "fill_blank";
    else if (normSheet.indexOf("ghep noi") >= 0 || (cm.left_item !== undefined && cm.right_match !== undefined)) sd.detectedRole = "matching";
    else if (normSheet.indexOf("sap xep") >= 0 || cm.order_pos !== undefined) sd.detectedRole = "ordering";
    else if (normSheet.indexOf("tu luan") >= 0 || cm.key_points !== undefined) sd.detectedRole = "essay";
    else sd.detectedRole = "generic";
  }

  async function parseExcelFile(file) {
    if (!window.XLSX) throw new Error("Thư viện SheetJS chưa tải xong. Vui lòng kiểm tra kết nối mạng.");
    var buf = await file.arrayBuffer();
    var wb = window.XLSX.read(buf, { type: "array" });
    var sheets = wb.SheetNames.map(function (name) {
      var rows = window.XLSX.utils.sheet_to_json(wb.Sheets[name], { header: 1, defval: "" })
        .map(function (r) { return r.map(function (c) { return String(c === null || c === undefined ? "" : c).trim(); }); })
        .filter(function (r) { return r.some(function (c) { return c.length > 0; }); });
      var sd = { name: name, rows: rows, headers: [], headerRowIndex: 0, columnMap: {}, detectedRole: "generic" };
      analyzeSheetStructure(sd);
      return sd;
    });
    return { fileName: file.name, sheets: sheets, warnings: [] };
  }

  function downloadTemplateXlsx() {
    if (!window.XLSX) { alert("Thư viện SheetJS chưa sẵn sàng."); return; }
    var wb = window.XLSX.utils.book_new();
    var add = function (name, aoa) {
      var ws = window.XLSX.utils.aoa_to_sheet(aoa);
      window.XLSX.utils.book_append_sheet(wb, ws, name);
    };
    add("HƯỚNG DẪN", [
      ["MỤC", "HƯỚNG DẪN SỬ DỤNG FILE EXCEL ĐÁP ÁN MẪU"],
      ["1. Quy tắc chung", "Mỗi câu hỏi trong đề cương có một Mã câu duy nhất (ví dụ: Q001, Q002, hoặc Câu 1, Câu 2). Mã câu trong Excel phải khớp với mã câu trong đề cương."],
      ["2. Giữ cấu trúc chuẩn", "Không tự ý xóa tên sheet và tên các cột tiêu đề. Dữ liệu mẫu bên dưới có thể xóa để nhập đáp án thật của bạn."],
      ["3. Sheet TRẮC NGHIỆM", "Nhập 1 đáp án (A, B, C, D) hoặc nhiều đáp án cách nhau bởi dấu phẩy (ví dụ: B,D). Cột Giải thích có thể để trống."],
      ["4. Sheet ĐÚNG SAI", "Điền Đúng hoặc Sai (hoặc Đ / S) vào các cột Ý a, Ý b, Ý c, Ý d tương ứng."],
      ["5. Sheet TRẢ LỜI NGẮN", "Điền Đáp án chính. Nếu có cách ghi tương đương (vd: 25,0; 25.0), ngăn cách bằng dấu chấm phẩy (;)."],
      ["6. Sheet ĐIỀN KHUYẾT", "Mỗi chỗ trống là 1 dòng với cùng Mã câu và số thứ tự Vị trí trống (1, 2, 3...)."],
      ["7. Sheet GHÉP NỐI", "Mỗi cặp ghép là 1 dòng với cùng Mã câu: Nội dung cột trái và Đáp án tương ứng."],
      ["8. Sheet SẮP XẾP", "Mỗi bước là 1 dòng với cùng Mã câu, ghi Thứ tự đúng (1, 2, 3...) và Nội dung bước."],
      ["9. Sheet TỰ LUẬN", "Cung cấp Đáp án tham khảo, Ý chính cần có và Điểm tối đa."]
    ]);
    add("TRẮC NGHIỆM", [
      ["Mã câu", "Đáp án đúng", "Giải thích"],
      ["Q001", "A", "Giải thích mẫu cho câu trắc nghiệm 1 đáp án đúng"],
      ["Q002", "C", "Giải thích mẫu cho câu trắc nghiệm 1 đáp án đúng"],
      ["Q003", "B,D", "Ví dụ câu trắc nghiệm nhiều đáp án đúng"]
    ]);
    add("ĐÚNG SAI", [
      ["Mã câu", "Ý a", "Ý b", "Ý c", "Ý d"],
      ["Q004", "Đúng", "Sai", "Đúng", "Sai"]
    ]);
    add("TRẢ LỜI NGẮN", [
      ["Mã câu", "Đáp án", "Đáp án tương đương", "Giải thích"],
      ["Q005", "25", "25,0; 25.0", "Ví dụ câu trả lời ngắn bằng số liệu"]
    ]);
    add("ĐIỀN KHUYẾT", [
      ["Mã câu", "Vị trí trống", "Đáp án"],
      ["Q006", "1", "Thông tin"],
      ["Q006", "2", "Dữ liệu"]
    ]);
    add("GHÉP NỐI", [
      ["Mã câu", "Nội dung cột trái", "Đáp án tương ứng"],
      ["Q007", "Khái niệm A", "Định nghĩa B"],
      ["Q007", "Khái niệm C", "Định nghĩa D"]
    ]);
    add("SẮP XẾP", [
      ["Mã câu", "Thứ tự đúng", "Nội dung"],
      ["Q008", "1", "Bước thứ nhất"],
      ["Q008", "2", "Bước thứ hai"],
      ["Q008", "3", "Bước thứ ba"]
    ]);
    add("TỰ LUẬN", [
      ["Mã câu", "Đáp án tham khảo", "Ý chính cần có", "Điểm tối đa"],
      ["Q009", "Nội dung tham khảo đầy đủ", "Ý 1: ...; Ý 2: ...", "2"]
    ]);
    window.XLSX.writeFile(wb, "Mau_Dap_An_Chinh_Thuc.xlsx");
  }

  // --- Structural Parser (mirror of AiAnalyzer.ParseStructurally) ---
  function extractImageMarkers(q) {
    var combined = (q.sharedContext || "") + "\n" + (q.prompt || "");
    var re = /\[\[IMAGE:([^|\]]+)(?:\|([^\]]*))?\]\]/g;
    var m;
    q.media = q.media || [];
    while ((m = re.exec(combined)) !== null) {
      var url = m[1].trim();
      var name = m[2] ? m[2].trim() : "Hình minh họa";
      if (!q.media.some(function (x) { return x.url === url; })) {
        q.media.push({ id: newId("img"), url: url, originalName: name, caption: name });
      }
    }
    q.prompt = (q.prompt || "").replace(/\[\[IMAGE:[^\]]+\]\]/g, "").trim();
    q.sharedContext = (q.sharedContext || "").replace(/\[\[IMAGE:[^\]]+\]\]/g, "").trim();
  }

  function parseStructurally(doc) {
    var res = {
      subject: doc.detectedSubject || "",
      grade: doc.detectedGrade || "",
      title: doc.detectedTitle || "",
      topics: [],
      questions: []
    };
    var lines = (doc.rawText || "").split(/\r?\n/);
    var currentTopic = "Nội dung chung";
    var sectionHint = "";
    var pendingShared = "";
    var curQ = null;
    var inTable = false;
    var tableBuf = [];

    var finalize = function () {
      if (!curQ) return;
      var p = curQ.prompt || "";
      var lower = p.toLowerCase();
      if (curQ.options.length >= 2) {
        curQ.type = (lower.indexOf("chọn nhiều") >= 0 || lower.indexOf("các đáp án đúng") >= 0) ? "mcq_multi" : "mcq_single";
      } else if (sectionHint === "true_false" || curQ.subItems.length >= 2 || lower.indexOf("đúng hay sai") >= 0 || lower.indexOf("đúng/sai") >= 0) {
        curQ.type = "true_false";
        if (curQ.subItems.length === 0) curQ.subItems.push({ key: "a", text: p, correctAnswer: "" });
      } else if (sectionHint === "fill_blank" || /_{3,}|\{\{\d+\}\}|\[ ?\d+ ?\]/.test(p)) {
        curQ.type = "fill_blank";
        var bMatches = p.match(/_{3,}|\{\{\d+\}\}|\[ ?\d+ ?\]/g) || [];
        var cnt = Math.max(1, bMatches.length);
        for (var b = 1; b <= cnt; b++) curQ.subItems.push({ key: String(b), text: "Vị trí trống " + b, correctAnswer: "" });
      } else if (sectionHint === "ordering" || lower.indexOf("sắp xếp") >= 0) curQ.type = "ordering";
      else if (sectionHint === "matching" || lower.indexOf("ghép nối") >= 0) curQ.type = "matching";
      else if (sectionHint === "short_answer" || lower.indexOf("trả lời ngắn") >= 0) curQ.type = "short_answer";
      else if (sectionHint === "essay" || lower.indexOf("trình bày") >= 0 || lower.indexOf("phân tích") >= 0 || lower.indexOf("giải thích") >= 0) curQ.type = "essay";
      else { curQ.type = "short_answer"; curQ.aiConfidence = 0.65; }

      extractImageMarkers(curQ);
      if (curQ.prompt || curQ.options.length > 0 || curQ.subItems.length > 0) res.questions.push(curQ);
      curQ = null;
    };

    for (var i = 0; i < lines.length; i++) {
      var line = lines[i].trim();
      if (!line) continue;
      if (line === "[BẢNG]") { inTable = true; tableBuf = ["[BẢNG]"]; continue; }
      if (line === "[/BẢNG]") {
        inTable = false; tableBuf.push("[/BẢNG]");
        if (curQ) curQ.prompt = (curQ.prompt + "\n" + tableBuf.join("\n")).trim();
        else pendingShared = (pendingShared + "\n" + tableBuf.join("\n")).trim();
        continue;
      }
      if (inTable) { tableBuf.push(line); continue; }

      if (/^(PHẦN|Phần|CHỦ ĐỀ|Chủ đề|CHƯƠNG|Chương)\s+/.test(line) || /^[IVX]+\.\s+.+/.test(line)) {
        finalize();
        currentTopic = line;
        var lw = line.toLowerCase();
        if (lw.indexOf("trắc nghiệm") >= 0) sectionHint = "mcq";
        else if (lw.indexOf("đúng") >= 0 && lw.indexOf("sai") >= 0) sectionHint = "true_false";
        else if (lw.indexOf("trả lời ngắn") >= 0) sectionHint = "short_answer";
        else if (lw.indexOf("điền khuyết") >= 0 || lw.indexOf("điền từ") >= 0) sectionHint = "fill_blank";
        else if (lw.indexOf("ghép nối") >= 0 || lw.indexOf("nối") >= 0) sectionHint = "matching";
        else if (lw.indexOf("sắp xếp") >= 0) sectionHint = "ordering";
        else if (lw.indexOf("tự luận") >= 0) sectionHint = "essay";
        else sectionHint = "";
        if (res.topics.indexOf(currentTopic) < 0) res.topics.push(currentTopic);
        pendingShared = "";
        continue;
      }

      if (/^(Dữ kiện chung|Đoạn văn|Đọc đoạn|Văn bản|Bài tập chung)\b/i.test(line)) {
        finalize();
        pendingShared = line;
        continue;
      }

      var qm = line.match(/^(?:(Q\d+)|(?:Câu|Bài)\s*(\d+[a-z]?))\s*[:.\-–]?\s*(.*)$/i);
      if (qm) {
        finalize();
        var code = qm[1] ? qm[1].toUpperCase() : ("Q" + String(qm[2]).padStart(3, "0"));
        curQ = {
          id: newId("q"),
          code: code,
          order: res.questions.length + 1,
          topic: currentTopic,
          type: "mcq_single",
          sharedContext: pendingShared,
          prompt: (qm[3] || "").trim(),
          media: [],
          options: [],
          subItems: [],
          correctAnswer: "",
          acceptableAnswers: [],
          explanation: "",
          keyPoints: "",
          maxScore: 1,
          aiDetected: false,
          aiConfidence: 0.78,
          matchStatus: "missing_answer",
          teacherConfirmed: false
        };
        continue;
      }

      if (curQ) {
        if (/^[A-H][\.\)]\s+/.test(line)) {
          var optRe = /(?:^|\s+)([A-H])[\.\)]\s+(.+?)(?=(?:\s+[A-H][\.\)]\s+)|$)/g;
          var om;
          while ((om = optRe.exec(line)) !== null) {
            curQ.options.push({ key: om[1].toUpperCase(), text: om[2].trim() });
          }
          continue;
        }
        var sm = line.match(/^([a-d])\)\s*(.+)$/);
        if (sm) {
          curQ.subItems.push({ key: sm[1].toLowerCase(), text: sm[2].trim(), correctAnswer: "" });
          continue;
        }
        curQ.prompt = curQ.prompt ? (curQ.prompt + "\n" + line) : line;
      } else if (line.length > 40) {
        pendingShared = pendingShared ? (pendingShared + "\n" + line) : line;
      }
    }
    finalize();
    if (res.topics.length === 0) res.topics.push("Nội dung chung");
    return res;
  }

  // --- Browser AI Callers ---
  async function callAi(cfg, sysPrompt, usrPrompt) {
    var provider = (cfg.provider || "gemini").toLowerCase();
    if (provider === "gemini") {
      var model = cfg.model || "gemini-2.5-flash";
      var base = (cfg.baseUrl || "https://generativelanguage.googleapis.com").replace(/\/$/, "");
      var url = base + "/v1beta/models/" + encodeURIComponent(model) + ":generateContent?key=" + encodeURIComponent(cfg.apiKey.trim());
      var r = await fetch(url, {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          systemInstruction: { parts: [{ text: sysPrompt }] },
          contents: [{ role: "user", parts: [{ text: usrPrompt }] }],
          generationConfig: { temperature: 0.1 }
        })
      });
      var d = await r.json();
      if (!r.ok) throw new Error((d.error && d.error.message) || "Lỗi Gemini API");
      return (d.candidates && d.candidates[0] && d.candidates[0].content && d.candidates[0].content.parts)
        ? d.candidates[0].content.parts.map(function (p) { return p.text || ""; }).join("")
        : "";
    }
    var baseOpen = (cfg.baseUrl || "https://api.openai.com/v1").replace(/\/$/, "");
    var openUrl = baseOpen.endsWith("/chat/completions") ? baseOpen : (baseOpen + "/chat/completions");
    var r2 = await fetch(openUrl, {
      method: "POST",
      headers: { "Content-Type": "application/json", "Authorization": "Bearer " + cfg.apiKey.trim() },
      body: JSON.stringify({
        model: cfg.model || "gpt-4o-mini",
        temperature: 0.1,
        messages: [{ role: "system", content: sysPrompt }, { role: "user", content: usrPrompt }]
      })
    });
    var d2 = await r2.json();
    if (!r2.ok) throw new Error((d2.error && d2.error.message) || "Lỗi OpenAI API");
    return (d2.choices && d2.choices[0] && d2.choices[0].message && d2.choices[0].message.content) || "";
  }

  function buildAiSystemPrompt() {
    return "Bạn là chuyên gia khảo thí giáo dục tiếng Việt. Đọc đề cương, trích xuất ĐẦY ĐỦ tất cả câu hỏi, giữ nguyên công thức, bảng biểu và thẻ [[IMAGE:...]]. KHÔNG tự bịa đáp án, KHÔNG bỏ sót câu. Trả về DUY NHẤT JSON hợp lệ theo schema: {\"subject\":\"\",\"grade\":\"\",\"title\":\"\",\"topics\":[],\"questions\":[{\"code\":\"Q001\",\"topic\":\"\",\"type\":\"mcq_single|mcq_multi|true_false|short_answer|fill_blank|matching|ordering|essay|special\",\"sharedContext\":\"\",\"prompt\":\"\",\"options\":[{\"key\":\"A\",\"text\":\"...\"}],\"subItems\":[{\"key\":\"a\",\"text\":\"...\"}],\"aiConfidence\":0.95,\"aiNote\":\"\"}]}.";
  }

  // --- Reconciler (mirror of Reconciler.cs) ---
  function reconcile(set) {
    var qs = set.questions || [];
    var wb = set.excelData;
    var outlineCounts = {};
    qs.forEach(function (q, i) {
      q.order = i + 1;
      if (!q.code) q.code = "Q" + String(i + 1).padStart(3, "0");
      var nc = normalizeCode(q.code);
      outlineCounts[nc] = (outlineCounts[nc] || 0) + 1;
    });

    var excelByCode = {};
    if (wb && wb.sheets) {
      wb.sheets.forEach(function (sh) {
        if (sh.detectedRole === "instructions" || sh.detectedRole === "empty") return;
        var cm = sh.columnMap || {};
        var codeCol = cm.code !== undefined ? cm.code : ((sh.headers && sh.headers.length >= 2) ? 0 : -1);
        if (codeCol < 0) return;
        for (var r = (sh.headerRowIndex || 0) + 1; r < (sh.rows || []).length; r++) {
          var row = sh.rows[r];
          var rawCode = (row[codeCol] || "").trim();
          if (!rawCode) continue;
          var nc = normalizeCode(rawCode);
          if (!nc) continue;
          var fields = {};
          Object.keys(cm).forEach(function (k) {
            var ci = cm[k];
            if (ci >= 0 && ci < row.length) fields[k] = (row[ci] || "").trim();
          });
          if (fields.answer === undefined && row.length > 1 && codeCol === 0 && sh.detectedRole === "generic") {
            fields.answer = (row[1] || "").trim();
            if (row.length > 2) fields.explanation = (row[2] || "").trim();
          }
          if (!excelByCode[nc]) excelByCode[nc] = [];
          excelByCode[nc].push({ sheetName: sh.name, sheetRole: sh.detectedRole, rowNumber: r + 1, fields: fields });
        }
      });
    }

    var normTf = function (v) {
      var n = normalizeText(v);
      if (n === "dung" || n === "d" || n === "true" || n === "1" || n === "x") return "Đúng";
      if (n === "sai" || n === "s" || n === "false" || n === "0") return "Sai";
      return "";
    };

    qs.forEach(function (q) {
      var nc = normalizeCode(q.code);
      var dupOutline = (outlineCounts[nc] || 0) > 1;
      var rows = excelByCode[nc];
      if (!rows || rows.length === 0) {
        q.excelMatched = false; q.excelFoundAnswer = "Chưa tìm thấy"; q.excelSheet = ""; q.excelRow = 0;
        q.matchStatus = dupOutline ? "duplicate_code" : "missing_answer";
        q.statusDetail = dupOutline ? ("Mã câu '" + q.code + "' bị trùng trong đề cương.") : ("Không tìm thấy mã '" + q.code + "' trong Excel.");
        return;
      }
      var f = rows[0];
      q.excelSheet = f.sheetName;
      q.excelRow = f.rowNumber;
      var role = f.sheetRole;

      if (dupOutline) { q.excelMatched = false; q.matchStatus = "duplicate_code"; q.excelFoundAnswer = f.fields.answer || ""; return; }

      if (q.type === "fill_blank" || role === "fill_blank") {
        q.type = "fill_blank";
        var slots = {};
        var parts = [];
        rows.forEach(function (r, idx) {
          var sl = r.fields.slot || String(idx + 1);
          var ans = r.fields.answer || "";
          if (ans) { slots[sl] = ans; parts.push("[" + sl + "] " + ans); }
        });
        if (parts.length === 0) { q.matchStatus = "missing_answer"; q.excelFoundAnswer = "Chưa tìm thấy"; return; }
        if (!q.subItems || q.subItems.length === 0) {
          q.subItems = Object.keys(slots).map(function (k) { return { key: k, text: "Vị trí trống " + k, correctAnswer: slots[k] }; });
        } else {
          q.subItems.forEach(function (s) { if (slots[s.key]) s.correctAnswer = slots[s.key]; });
        }
        q.excelFoundAnswer = parts.join("; "); q.excelMatched = true;
        q.matchStatus = (q.aiConfidence < 0.75) ? "needs_review" : "matched";
        q.statusDetail = "Đã khớp " + parts.length + " vị trí trống.";
        return;
      }

      if (q.type === "matching" || role === "matching") {
        q.type = "matching";
        var pairs = [];
        rows.forEach(function (r, idx) {
          var l = r.fields.left_item || "";
          var rt = r.fields.right_match || r.fields.answer || "";
          if (l && rt) pairs.push({ key: String(idx + 1), text: l, rightText: rt, correctAnswer: rt });
        });
        if (pairs.length === 0) { q.matchStatus = "format_error"; q.excelFoundAnswer = "Thiếu cặp ghép"; return; }
        q.subItems = pairs;
        q.excelFoundAnswer = pairs.map(function (p) { return p.text + " → " + p.rightText; }).join("; ");
        q.excelMatched = true; q.matchStatus = "matched"; q.statusDetail = "Đã khớp " + pairs.length + " cặp.";
        return;
      }

      if (q.type === "ordering" || role === "ordering") {
        q.type = "ordering";
        var steps = [];
        rows.forEach(function (r, idx) {
          var pos = parseInt(r.fields.order_pos, 10) || (idx + 1);
          var ct = r.fields.content || r.fields.answer || "";
          if (ct) steps.push({ key: "s" + pos, text: ct, orderIndex: pos, correctAnswer: String(pos) });
        });
        if (steps.length < 2) { q.matchStatus = "format_error"; return; }
        steps.sort(function (a, b) { return a.orderIndex - b.orderIndex; });
        q.subItems = steps;
        q.excelFoundAnswer = steps.map(function (s) { return s.orderIndex + ". " + s.text; }).join(" → ");
        q.excelMatched = true; q.matchStatus = "matched"; q.statusDetail = "Đã khớp " + steps.length + " bước.";
        return;
      }

      if (rows.length > 1) { q.matchStatus = "duplicate_code"; q.statusDetail = "Mã câu trùng lặp trong Excel."; return; }

      if (q.type === "true_false" || role === "true_false") {
        q.type = "true_false";
        var ks = ["a", "b", "c", "d"];
        var fns = ["statement_a", "statement_b", "statement_c", "statement_d"];
        var tfParts = [];
        ks.forEach(function (k, idx) {
          var val = normTf(f.fields[fns[idx]] || (idx === 0 ? f.fields.answer : ""));
          if (val) {
            tfParts.push(k + ": " + val);
            var sub = (q.subItems || []).find(function (x) { return x.key.toLowerCase() === k; });
            if (sub) sub.correctAnswer = val;
            else if (idx === 0 && (!q.subItems || q.subItems.length === 0)) q.subItems = [{ key: "a", text: q.prompt, correctAnswer: val }];
          }
        });
        if (tfParts.length === 0) { q.matchStatus = "format_error"; return; }
        q.excelFoundAnswer = tfParts.join(" | "); q.correctAnswer = q.excelFoundAnswer;
        q.explanation = f.fields.explanation || "";
        q.excelMatched = true; q.matchStatus = "matched"; q.statusDetail = "Đã khớp Đúng/Sai.";
        return;
      }

      if (q.type === "essay" || role === "essay") {
        q.type = "essay";
        var refA = f.fields.answer || "";
        var kPts = f.fields.key_points || "";
        var ms = parseFloat((f.fields.max_score || "").replace(",", "."));
        if (ms > 0) q.maxScore = ms;
        if (!refA && !kPts) { q.matchStatus = "missing_answer"; return; }
        q.correctAnswer = refA; q.keyPoints = kPts;
        q.excelFoundAnswer = refA || kPts; q.excelMatched = true; q.matchStatus = "matched";
        q.statusDetail = "Đã khớp hướng dẫn tự luận.";
        return;
      }

      if (q.type === "short_answer" || role === "short_answer") {
        var sa = f.fields.answer || "";
        if (!sa) { q.matchStatus = "missing_answer"; return; }
        q.type = "short_answer";
        q.correctAnswer = sa;
        q.acceptableAnswers = [sa];
        if (f.fields.equivalents) {
          f.fields.equivalents.split(/[;|]/).forEach(function (e) {
            var t = e.trim();
            if (t && q.acceptableAnswers.indexOf(t) < 0) q.acceptableAnswers.push(t);
          });
        }
        q.explanation = f.fields.explanation || "";
        q.excelFoundAnswer = sa; q.excelMatched = true; q.matchStatus = "matched"; q.statusDetail = "Đã khớp trả lời ngắn.";
        return;
      }

      var rawA = (f.fields.answer || "").trim();
      if (!rawA) { q.matchStatus = "missing_answer"; return; }
      q.explanation = f.fields.explanation || "";
      if (q.type === "mcq_single" || q.type === "mcq_multi" || role === "mcq") {
        var tokens = rawA.toUpperCase().replace(/\s+/g, "").split(/[,;]/).filter(Boolean);
        var valid = tokens.length > 0 && tokens.every(function (t) { return /^[A-H]$/.test(t); });
        if (!valid) { q.matchStatus = "format_error"; q.excelFoundAnswer = rawA; q.statusDetail = "Đáp án không đúng định dạng A-H."; return; }
        q.type = tokens.length > 1 ? "mcq_multi" : "mcq_single";
        q.correctAnswer = tokens.join(",");
        q.excelFoundAnswer = q.correctAnswer; q.excelMatched = true;
        q.matchStatus = (q.aiConfidence < 0.75) ? "needs_review" : "matched";
        q.statusDetail = "Đã đối chiếu thành công.";
        return;
      }

      q.correctAnswer = rawA; q.excelFoundAnswer = rawA; q.excelMatched = true;
      q.matchStatus = (q.type === "special" || q.aiConfidence < 0.75) ? "needs_review" : "matched";
    });
    computeQualitySummary(set);
  }

  function computeQualitySummary(set) {
    var qs = set.questions || [];
    var sum = {
      totalQuestions: qs.length, mcqCount: 0, trueFalseCount: 0, shortAnswerCount: 0,
      fillBlankCount: 0, matchingCount: 0, orderingCount: 0, essayCount: 0, otherCount: 0,
      matchedCount: 0, missingAnswerCount: 0, needsReviewCount: 0, duplicateCount: 0, conflictCount: 0,
      confirmedCount: 0, readyToPublish: qs.length > 0
    };
    qs.forEach(function (q) {
      if (q.type === "mcq_single" || q.type === "mcq_multi") sum.mcqCount++;
      else if (q.type === "true_false") sum.trueFalseCount++;
      else if (q.type === "short_answer") sum.shortAnswerCount++;
      else if (q.type === "fill_blank") sum.fillBlankCount++;
      else if (q.type === "matching") sum.matchingCount++;
      else if (q.type === "ordering") sum.orderingCount++;
      else if (q.type === "essay") sum.essayCount++;
      else sum.otherCount++;

      if (q.matchStatus === "matched") sum.matchedCount++;
      else if (q.matchStatus === "missing_answer") sum.missingAnswerCount++;
      else if (q.matchStatus === "duplicate_code") sum.duplicateCount++;
      else if (q.matchStatus === "conflict" || q.matchStatus === "format_error") sum.conflictCount++;
      else sum.needsReviewCount++;
      if (q.teacherConfirmed) sum.confirmedCount++;
      if (q.matchStatus !== "matched" && !q.teacherConfirmed) sum.readyToPublish = false;
    });
    set.qualitySummary = sum;
  }

  // --- Grader ---
  function normShort(v) {
    var s = String(v || "").trim().toLowerCase().replace(/\s+/g, " ");
    if (/^-?\d+[.,]\d+$/.test(s)) {
      var n = parseFloat(s.replace(",", "."));
      if (!isNaN(n)) return String(n);
    }
    return s;
  }

  function normTfAns(v) {
    var n = normalizeText(v);
    if (n === "dung" || n === "d" || n === "true" || n === "1") return "Đúng";
    if (n === "sai" || n === "s" || n === "false" || n === "0") return "Sai";
    return "";
  }

  function gradeSingle(q, inp) {
    inp = inp || {};
    var res = {
      questionId: q.id, code: q.code, type: q.type, topic: q.topic || "Chung",
      isAnswered: false, isCorrect: false, isPartial: false, isPendingManual: false,
      earnedScore: 0, maxScore: q.maxScore || 1, studentAnswerSummary: "",
      correctAnswerSummary: q.correctAnswer || "", explanation: q.explanation || "", keyPoints: q.keyPoints || ""
    };

    if (q.type === "mcq_single") {
      var stu = (inp.answer || "").trim().toUpperCase();
      var cor = (q.correctAnswer || "").trim().toUpperCase();
      res.isAnswered = stu.length > 0; res.studentAnswerSummary = stu; res.correctAnswerSummary = cor;
      res.isCorrect = res.isAnswered && stu === cor;
      res.earnedScore = res.isCorrect ? res.maxScore : 0;
      return res;
    }
    if (q.type === "mcq_multi") {
      var sArr = (inp.multiAnswers || []).map(function (x) { return x.trim().toUpperCase(); }).filter(Boolean).sort();
      var cArr = (q.correctAnswer || "").split(/[,;]/).map(function (x) { return x.trim().toUpperCase(); }).filter(Boolean).sort();
      res.isAnswered = sArr.length > 0;
      res.studentAnswerSummary = sArr.join(", "); res.correctAnswerSummary = cArr.join(", ");
      res.isCorrect = res.isAnswered && sArr.join(",") === cArr.join(",");
      res.earnedScore = res.isCorrect ? res.maxScore : 0;
      return res;
    }
    if (q.type === "true_false") {
      var subs = q.subItems || [];
      var corCnt = 0, ansCnt = 0, sP = [], cP = [];
      subs.forEach(function (sub) {
        var sv = normTfAns((inp.subAnswers && inp.subAnswers[sub.key]) || "");
        var cv = normTfAns(sub.correctAnswer);
        if (sv) ansCnt++;
        if (sv && sv === cv) corCnt++;
        sP.push(sub.key + ": " + (sv || "—"));
        cP.push(sub.key + ": " + cv);
      });
      res.isAnswered = ansCnt > 0;
      res.studentAnswerSummary = sP.join(" | "); res.correctAnswerSummary = cP.join(" | ");
      res.isCorrect = subs.length > 0 && corCnt === subs.length;
      res.isPartial = corCnt > 0 && corCnt < subs.length;
      res.earnedScore = subs.length > 0 ? Math.round(res.maxScore * (corCnt / subs.length) * 100) / 100 : 0;
      return res;
    }
    if (q.type === "short_answer") {
      var stuN = normShort(inp.answer);
      res.isAnswered = stuN.length > 0; res.studentAnswerSummary = (inp.answer || "").trim();
      var acc = [q.correctAnswer].concat(q.acceptableAnswers || []).filter(Boolean);
      res.correctAnswerSummary = acc.join(" | ");
      res.isCorrect = res.isAnswered && acc.some(function (a) { return normShort(a) === stuN; });
      res.earnedScore = res.isCorrect ? res.maxScore : 0;
      return res;
    }
    if (q.type === "fill_blank") {
      var fSubs = q.subItems || [];
      var fCor = 0, fAns = 0, fsP = [], fcP = [];
      fSubs.forEach(function (sub) {
        var raw = (inp.subAnswers && inp.subAnswers[sub.key]) || "";
        if (raw.trim()) fAns++;
        if (raw.trim() && normShort(raw) === normShort(sub.correctAnswer)) fCor++;
        fsP.push("[" + sub.key + "] " + (raw.trim() || "—"));
        fcP.push("[" + sub.key + "] " + (sub.correctAnswer || ""));
      });
      res.isAnswered = fAns > 0; res.studentAnswerSummary = fsP.join("; "); res.correctAnswerSummary = fcP.join("; ");
      res.isCorrect = fSubs.length > 0 && fCor === fSubs.length;
      res.isPartial = fCor > 0 && fCor < fSubs.length;
      res.earnedScore = fSubs.length > 0 ? Math.round(res.maxScore * (fCor / fSubs.length) * 100) / 100 : 0;
      return res;
    }
    if (q.type === "matching") {
      var mSubs = q.subItems || [];
      var mCor = 0, mAns = 0, msP = [], mcP = [];
      mSubs.forEach(function (sub) {
        var sv = ((inp.subAnswers && inp.subAnswers[sub.key]) || "").trim();
        var cv = (sub.rightText || sub.correctAnswer || "").trim();
        if (sv) mAns++;
        if (sv && sv.toLowerCase() === cv.toLowerCase()) mCor++;
        msP.push(sub.text + " → " + (sv || "—"));
        mcP.push(sub.text + " → " + cv);
      });
      res.isAnswered = mAns > 0; res.studentAnswerSummary = msP.join("; "); res.correctAnswerSummary = mcP.join("; ");
      res.isCorrect = mSubs.length > 0 && mCor === mSubs.length;
      res.isPartial = mCor > 0 && mCor < mSubs.length;
      res.earnedScore = mSubs.length > 0 ? Math.round(res.maxScore * (mCor / mSubs.length) * 100) / 100 : 0;
      return res;
    }
    if (q.type === "ordering") {
      var exp = (q.subItems || []).slice().sort(function (a, b) { return a.orderIndex - b.orderIndex; });
      var stuOrd = inp.orderedItems || [];
      res.isAnswered = stuOrd.length > 0;
      var ok = exp.length > 0 && stuOrd.length === exp.length && exp.every(function (s, i) { return s.key === stuOrd[i] || s.text === stuOrd[i]; });
      res.studentAnswerSummary = stuOrd.map(function (k, i) {
        var found = exp.find(function (x) { return x.key === k || x.text === k; });
        return (i + 1) + ". " + (found ? found.text : k);
      }).join(" → ");
      res.correctAnswerSummary = exp.map(function (s, i) { return (i + 1) + ". " + s.text; }).join(" → ");
      res.isCorrect = ok; res.earnedScore = ok ? res.maxScore : 0;
      return res;
    }
    if (q.type === "essay") {
      res.isAnswered = Boolean((inp.answer || "").trim());
      res.studentAnswerSummary = (inp.answer || "").trim();
      res.isPendingManual = true;
      return res;
    }
    res.isAnswered = Boolean((inp.answer || "").trim());
    res.studentAnswerSummary = (inp.answer || "").trim();
    res.isCorrect = res.isAnswered && normShort(inp.answer) === normShort(q.correctAnswer);
    res.earnedScore = res.isCorrect ? res.maxScore : 0;
    return res;
  }

  function buildStudentPayload(set, mode) {
    var inc = mode === "practice";
    var types = {};
    (set.questions || []).forEach(function (q) { if (q.type) types[q.type] = true; });
    return {
      id: set.id, title: set.title, subject: set.subject, grade: set.grade,
      topics: set.topics || [], questionCount: (set.questions || []).length,
      sectionCount: Math.max(1, Object.keys(types).length),
      settings: set.settings || {}, mode: mode,
      questions: (set.questions || []).map(function (q) {
        var qd = {
          id: q.id, code: q.code, order: q.order, topic: q.topic, type: q.type,
          sharedContext: q.sharedContext, prompt: q.prompt, media: q.media || [],
          options: q.options || [], maxScore: q.maxScore || 1,
          subItems: (q.subItems || []).map(function (s) {
            return inc ? s : { key: s.key, text: s.text };
          })
        };
        if (q.type === "matching" && q.subItems) {
          var rc = q.subItems.map(function (s) { return s.rightText; }).filter(Boolean);
          if (!inc) rc.sort();
          qd.matchingRightChoices = rc;
        }
        if (q.type === "ordering" && q.subItems && !inc) {
          qd.orderingPool = q.subItems.map(function (s) { return { key: s.key, text: s.text }; })
            .sort(function (a, b) { return a.text.localeCompare(b.text); });
        }
        if (inc) {
          qd.correctAnswer = q.correctAnswer;
          qd.acceptableAnswers = q.acceptableAnswers;
          qd.explanation = (set.settings && set.settings.showExplanationInPractice !== false) ? q.explanation : "";
          qd.keyPoints = q.keyPoints;
        }
        return qd;
      })
    };
  }

  // --- Static Request Router (mirrors all /api/* routes) ---
  async function handleRequest(url, opts) {
    opts = opts || {};
    var path = url.split("?")[0].replace(/^\./, "");
    var qs = url.indexOf("?") >= 0 ? new URLSearchParams(url.split("?")[1]) : new URLSearchParams();
    var method = (opts.method || "GET").toUpperCase();
    var bodyObj = opts.jsonBody || (typeof opts.body === "string" ? JSON.parse(opts.body) : null);

    var sets = loadJson(LS_SETS, []);
    var saveSets = function (arr) { saveJson(LS_SETS, arr); };
    var allAttempts = loadJson(LS_ATTEMPTS, {});

    if (path === "/api/student/sets" && method === "GET") {
      return {
        sets: sets.filter(function (s) { return s.status === "published"; }).map(function (s) {
          var t = {}; (s.questions || []).forEach(function (q) { if (q.type) t[q.type] = true; });
          return {
            id: s.id, title: s.title, subject: s.subject, grade: s.grade,
            topics: s.topics || [], questionCount: (s.questions || []).length,
            sectionCount: Math.max(1, Object.keys(t).length), settings: s.settings || {}
          };
        })
      };
    }

    if (path.indexOf("/api/student/sets/") === 0) {
      var parts = path.slice("/api/student/sets/".length).split("/").filter(Boolean);
      var sId = decodeURIComponent(parts[0]);
      var set = sets.find(function (x) { return x.id === sId && x.status === "published"; });
      if (!set) throw new Error("Bộ đề chưa xuất bản hoặc không có trên trình duyệt này. (Nếu làm bài trên thiết bị khác, hãy dùng nút Nhập gói đề .json).");
      if (parts.length === 1 && method === "GET") {
        return buildStudentPayload(set, qs.get("mode") || "practice");
      }
      if (parts[1] === "check-one" && method === "POST") {
        var targetQ = (set.questions || []).find(function (x) { return x.id === bodyObj.questionId; });
        if (!targetQ) throw new Error("Không tìm thấy câu hỏi.");
        return gradeSingle(targetQ, bodyObj);
      }
      if (parts[1] === "submit" && method === "POST") {
        var att = {
          attemptId: newId("att"), setId: set.id, setTitle: set.title,
          studentName: bodyObj.studentName || "Học sinh", studentClass: bodyObj.studentClass || "",
          mode: bodyObj.mode || "practice", submittedAt: new Date().toISOString(),
          durationSeconds: bodyObj.durationSeconds || 0, totalQuestions: (set.questions || []).length,
          answeredCount: 0, correctCount: 0, wrongCount: 0, unansweredCount: 0, essayCount: 0,
          totalScore: 0, maxTotalScore: 0, scoreOutOfTen: 0, results: []
        };
        (set.questions || []).forEach(function (q) {
          var gr = gradeSingle(q, (bodyObj.answers && bodyObj.answers[q.id]) || {});
          att.results.push(gr);
          if (gr.isAnswered) att.answeredCount++; else att.unansweredCount++;
          if (gr.isPendingManual) att.essayCount++;
          else {
            att.totalScore += gr.earnedScore; att.maxTotalScore += gr.maxScore;
            if (gr.isCorrect) att.correctCount++; else if (gr.isAnswered) att.wrongCount++;
          }
        });
        att.scoreOutOfTen = att.maxTotalScore > 0 ? Math.round((att.totalScore / att.maxTotalScore) * 1000 / 100) / 10 * 10 : 0;
        att.scoreOutOfTen = att.maxTotalScore > 0 ? Math.round((att.totalScore / att.maxTotalScore) * 1000) / 100 : 0;
        if (!allAttempts[set.id]) allAttempts[set.id] = [];
        allAttempts[set.id].unshift(att);
        saveJson(LS_ATTEMPTS, allAttempts);
        return att;
      }
      if (parts[1] === "stats" && method === "GET") {
        var atts = allAttempts[set.id] || [];
        var sum = atts.reduce(function (a, b) { return a + (b.scoreOutOfTen || 0); }, 0);
        return { attemptCount: atts.length, averageScore: atts.length ? Math.round((sum / atts.length) * 100) / 100 : 0, frequentWrongQuestions: [] };
      }
    }

    if (path === "/api/teacher/login" && method === "POST") {
      var cfg = getAiCfg();
      if ((bodyObj.pin || "").trim() === cfg.teacherPin) {
        var tok = newId("st_tok");
        sessionStorage.setItem(LS_TOKEN, tok);
        return { ok: true, token: tok };
      }
      throw new Error("Mã truy cập giáo viên không chính xác.");
    }

    if (path === "/api/teacher/verify") {
      if (!sessionStorage.getItem(LS_TOKEN)) throw new Error("Chưa đăng nhập.");
      return { ok: true };
    }

    if (path === "/api/teacher/ai-config" && method === "GET") {
      var c = getAiCfg();
      return { provider: c.provider, model: c.model, baseUrl: c.baseUrl, chunkSize: c.chunkSize, hasApiKey: !!c.apiKey, maskedApiKey: maskKey(c.apiKey) };
    }
    if (path === "/api/teacher/ai-config" && method === "POST") {
      var c2 = getAiCfg();
      c2.provider = bodyObj.provider || c2.provider;
      c2.model = bodyObj.model || c2.model;
      c2.baseUrl = bodyObj.baseUrl || "";
      if (bodyObj.chunkSize >= 3000) c2.chunkSize = bodyObj.chunkSize;
      if (bodyObj.apiKey && bodyObj.apiKey.trim()) c2.apiKey = bodyObj.apiKey.trim();
      if (bodyObj.newTeacherPin && bodyObj.newTeacherPin.trim().length >= 4) c2.teacherPin = bodyObj.newTeacherPin.trim();
      saveJson(LS_AI, c2);
      return { ok: true, hasApiKey: !!c2.apiKey, maskedApiKey: maskKey(c2.apiKey) };
    }
    if (path === "/api/teacher/ai-test" && method === "POST") {
      var c3 = Object.assign(getAiCfg(), bodyObj);
      if (!c3.apiKey) return { ok: false, message: "Chưa nhập API Key." };
      try {
        var rep = await callAi(c3, "Trả lời ngắn gọn OK.", "OK");
        return { ok: !!rep, message: "Kết nối thành công tới " + c3.provider + " (" + c3.model + ")." };
      } catch (e) { return { ok: false, message: "Lỗi kết nối AI: " + e.message }; }
    }

    if (path === "/api/teacher/upload-outline" && method === "POST") {
      var file = opts.body.get("file");
      var upId = newId("out");
      var name = file.name || "outline";
      var lower = name.toLowerCase();
      var doc;
      if (lower.endsWith(".docx")) doc = await parseDocxFile(file, upId);
      else if (lower.endsWith(".pdf")) {
        var txt = opts.body.get("clientExtractedText") || await window.Api.tryExtractPdfTextInBrowser(file);
        doc = { uploadId: upId, fileName: name, fileType: "pdf", rawText: txt || "", charCount: (txt || "").length, extractedMedia: [], warnings: txt ? [] : ["Không trích xuất được chữ từ PDF quét ảnh ở chế độ tĩnh."] };
        detectOutlineMeta(doc);
      } else if (lower.endsWith(".xlsx") || lower.endsWith(".xls") || lower.endsWith(".csv")) {
        var wbOut = await parseExcelFile(file);
        var flat = wbOut.sheets.map(function (sh) { return "=== " + sh.name + " ===\n" + sh.rows.map(function (r) { return r.join(" | "); }).join("\n"); }).join("\n");
        doc = { uploadId: upId, fileName: name, fileType: "xlsx", rawText: flat, charCount: flat.length, extractedMedia: [], warnings: [] };
        detectOutlineMeta(doc);
      } else {
        var t = await file.text();
        doc = { uploadId: upId, fileName: name, fileType: "txt", rawText: t, charCount: t.length, extractedMedia: [], warnings: [] };
        detectOutlineMeta(doc);
      }
      memOutlines[upId] = doc;
      return {
        uploadId: doc.uploadId, fileName: doc.fileName, fileType: doc.fileType, charCount: doc.charCount,
        detectedTitle: doc.detectedTitle, detectedSubject: doc.detectedSubject, detectedGrade: doc.detectedGrade,
        extractedMediaCount: doc.extractedMedia.length, warnings: doc.warnings,
        previewText: (doc.rawText || "").slice(0, 4000)
      };
    }

    if (path === "/api/teacher/upload-excel" && method === "POST") {
      var xId = newId("xls");
      var wb;
      if (bodyObj && bodyObj.sheets) {
        wb = { fileName: bodyObj.fileName || "answers.xls", sheets: bodyObj.sheets.map(function (s) { var sd = { name: s.name, rows: s.rows || [] }; analyzeSheetStructure(sd); return sd; }), warnings: [] };
      } else {
        wb = await parseExcelFile(opts.body.get("file"));
      }
      memExcels[xId] = wb;
      return { uploadId: xId, workbook: wb };
    }

    if (path === "/api/teacher/sets" && method === "GET") {
      return {
        sets: sets.map(function (s) {
          return {
            id: s.id, title: s.title, subject: s.subject, grade: s.grade, status: s.status,
            questionCount: (s.questions || []).length, qualitySummary: s.qualitySummary || {},
            analysisModel: s.analysisModel || "", attemptCount: (allAttempts[s.id] || []).length, updatedAt: s.updatedAt
          };
        })
      };
    }
    if (path === "/api/teacher/sets" && method === "POST") {
      var outDoc = memOutlines[bodyObj.outlineUploadId];
      var xlsWb = memExcels[bodyObj.excelUploadId];
      if (!outDoc || !xlsWb) throw new Error("Thiếu dữ liệu đề cương hoặc Excel.");
      var newSet = {
        id: newId("set"), title: bodyObj.title || outDoc.detectedTitle, subject: bodyObj.subject || outDoc.detectedSubject || "Chưa phân loại",
        grade: bodyObj.grade || outDoc.detectedGrade || "", status: "draft",
        outlineUploadId: bodyObj.outlineUploadId, excelData: xlsWb,
        settings: { allowPractice: true, allowExam: true, shuffleQuestions: false, shuffleOptions: false, showExplanationInPractice: true, showAnswerAfterSubmitInExam: true },
        topics: [], questions: [], qualitySummary: {}, updatedAt: new Date().toISOString()
      };
      sets.unshift(newSet);
      saveSets(sets);
      return newSet;
    }

    if (path.indexOf("/api/teacher/jobs/") === 0) {
      var jId = path.slice("/api/teacher/jobs/".length).split("/")[0];
      return memJobs[jId] || { jobId: jId, status: "failed", message: "Không tìm thấy tiến trình." };
    }

    if (path.indexOf("/api/teacher/sets/") === 0) {
      var sp = path.slice("/api/teacher/sets/".length).split("/").filter(Boolean);
      var tSetId = decodeURIComponent(sp[0]);
      var idx = sets.findIndex(function (x) { return x.id === tSetId; });
      if (idx < 0) throw new Error("Không tìm thấy bộ đề.");
      var cur = sets[idx];

      if (sp.length === 1 && method === "GET") return cur;
      if (sp.length === 1 && method === "PUT") {
        if (bodyObj.title !== undefined) cur.title = bodyObj.title;
        if (bodyObj.subject !== undefined) cur.subject = bodyObj.subject;
        if (bodyObj.grade !== undefined) cur.grade = bodyObj.grade;
        if (bodyObj.settings) cur.settings = Object.assign(cur.settings || {}, bodyObj.settings);
        if (bodyObj.questions) cur.questions = bodyObj.questions;
        computeQualitySummary(cur);
        cur.updatedAt = new Date().toISOString();
        saveSets(sets);
        return cur;
      }
      if (sp.length === 1 && method === "DELETE") {
        sets.splice(idx, 1); saveSets(sets);
        return { ok: true };
      }
      if (sp[1] === "analyze" && method === "POST") {
        var jId2 = newId("job");
        var aiCfg = getAiCfg();
        var useAi = bodyObj.mode !== "structural" && !!aiCfg.apiKey;
        var docSrc = memOutlines[cur.outlineUploadId];
        var job = { jobId: jId2, setId: cur.id, status: "running", message: "Đang phân tích đề cương...", totalChunks: 1, completedChunks: 0, questionsFound: 0, modelUsed: useAi ? (aiCfg.provider + " / " + aiCfg.model) : "Bộ phân tích cấu trúc trình duyệt", errors: [] };
        memJobs[jId2] = job;
        setTimeout(async function () {
          try {
            if (!useAi) {
              var parsed = parseStructurally(docSrc);
              cur.questions = parsed.questions; cur.topics = parsed.topics;
              cur.analysisModel = job.modelUsed;
            } else {
              var rawAi = await callAi(aiCfg, buildAiSystemPrompt(), docSrc.rawText);
              var clean = rawAi.slice(rawAi.indexOf("{"), rawAi.lastIndexOf("}") + 1);
              var obj = JSON.parse(clean);
              cur.topics = obj.topics || [];
              cur.questions = (obj.questions || []).map(function (q, qi) {
                var item = Object.assign({ id: newId("q"), order: qi + 1, media: [], options: [], subItems: [], acceptableAnswers: [], maxScore: 1, aiDetected: true, aiConfidence: 0.9, teacherConfirmed: false }, q);
                extractImageMarkers(item);
                return item;
              });
              cur.analysisModel = job.modelUsed;
            }
            reconcile(cur);
            saveSets(sets);
            job.completedChunks = 1; job.questionsFound = cur.questions.length;
            job.status = "completed"; job.message = "Hoàn tất phân tích & đối chiếu " + cur.questions.length + " câu hỏi.";
          } catch (err) {
            job.status = "failed"; job.errors.push(err.message); job.message = "Lỗi: " + err.message;
          }
        }, 50);
        return { jobId: jId2, status: "running" };
      }
      if (sp[1] === "remap-excel" && method === "POST") {
        (bodyObj.sheets || []).forEach(function (sm) {
          var target = (cur.excelData.sheets || []).find(function (s) { return s.name === sm.name; });
          if (target) { target.detectedRole = sm.detectedRole; target.columnMap = sm.columnMap || {}; }
        });
        reconcile(cur); saveSets(sets); return cur;
      }
      if (sp[1] === "reconcile" && method === "POST") { reconcile(cur); saveSets(sets); return cur; }
      if (sp[1] === "publish" && method === "POST") {
        computeQualitySummary(cur);
        if (!cur.qualitySummary.readyToPublish) throw new Error("Còn câu hỏi chưa khớp hoặc chưa được giáo viên xác nhận.");
        cur.status = "published"; cur.publishedAt = new Date().toISOString(); saveSets(sets); return cur;
      }
      if (sp[1] === "attempts" && method === "GET") {
        var at = allAttempts[cur.id] || [];
        var sm2 = at.reduce(function (a, b) { return a + (b.scoreOutOfTen || 0); }, 0);
        return { attempts: at, stats: { attemptCount: at.length, averageScore: at.length ? Math.round((sm2 / at.length) * 100) / 100 : 0, frequentWrongQuestions: [] } };
      }
    }
    throw new Error("Thao tác không hỗ trợ.");
  }

  function exportSetJsonPackage(setObj) {
    var payload = JSON.stringify({ format: "eduprep_package_v1", exportedAt: new Date().toISOString(), set: setObj }, null, 2);
    var blob = new Blob([payload], { type: "application/json;charset=utf-8" });
    var a = document.createElement("a");
    a.href = URL.createObjectURL(blob);
    a.download = (setObj.title || "bo-de-on-tap").replace(/[^\w\u00C0-\u024F-]+/g, "_") + ".eduprep.json";
    a.click();
  }

  function importSetJsonPackage(jsonStr) {
    var pkg = JSON.parse(jsonStr);
    var setObj = pkg.set || pkg;
    if (!setObj || !setObj.questions) throw new Error("Tệp gói đề không đúng định dạng EduPrep.");
    setObj.status = "published";
    var sets = loadJson(LS_SETS, []);
    var idx = sets.findIndex(function (s) { return s.id === setObj.id; });
    if (idx >= 0) sets[idx] = setObj;
    else sets.unshift(setObj);
    saveJson(LS_SETS, sets);
    return setObj;
  }

  function exportQuestionsXlsx(setObj) {
    if (!window.XLSX) return;
    var aoa = [["Mã câu", "Dạng câu hỏi", "Chủ đề", "Nội dung", "Đáp án đúng", "Giải thích", "Trạng thái"]];
    (setObj.questions || []).forEach(function (q) {
      aoa.push([q.code, q.type, q.topic, q.prompt, q.excelFoundAnswer || q.correctAnswer, q.explanation || q.keyPoints || "", q.matchStatus]);
    });
    var wb = window.XLSX.utils.book_new();
    window.XLSX.utils.book_append_sheet(wb, window.XLSX.utils.aoa_to_sheet(aoa), "CÂU HỎI");
    window.XLSX.writeFile(wb, "Cau_Hoi_" + (setObj.id || "export") + ".xlsx");
  }

  function exportResultsXlsx(setObj) {
    if (!window.XLSX) return;
    var all = loadJson(LS_ATTEMPTS, {});
    var atts = all[setObj.id] || [];
    var aoa = [["Học sinh", "Lớp", "Chế độ", "Đúng", "Sai", "Chưa làm", "Điểm (/10)", "Thời gian"]];
    atts.forEach(function (a) {
      aoa.push([a.studentName, a.studentClass, a.mode === "exam" ? "Kiểm tra" : "Luyện tập", a.correctCount, a.wrongCount, a.unansweredCount, a.scoreOutOfTen, a.submittedAt]);
    });
    var wb = window.XLSX.utils.book_new();
    window.XLSX.utils.book_append_sheet(wb, window.XLSX.utils.aoa_to_sheet(aoa), "KẾT QUẢ");
    window.XLSX.writeFile(wb, "Ket_Qua_" + (setObj.id || "export") + ".xlsx");
  }

  window.StaticEngine = {
    handleRequest: handleRequest,
    downloadTemplateXlsx: downloadTemplateXlsx,
    exportSetJsonPackage: exportSetJsonPackage,
    importSetJsonPackage: importSetJsonPackage,
    exportQuestionsXlsx: exportQuestionsXlsx,
    exportResultsXlsx: exportResultsXlsx
  };
})(window);
