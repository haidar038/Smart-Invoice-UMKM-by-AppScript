/**
 * Smart Order & Invoice Generator UMKM
 * Backend Controller
 */

const SPREADSHEET_ID = "1o9icoauQLCgvLHNY4ofY-bl0dIpdTD3RTAyjx7LTn00"; // Setup via PropertiesService di production

// 1. Web App Entry Point
function doGet(e) {
    const html = HtmlService.createTemplateFromFile("index");
    return html.evaluate().setTitle("Smart Invoice UMKM").addMetaTag("viewport", "width=device-width, initial-scale=1").setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// 2. Core API: Ambil Data Dashboard & Produk
function getInitialData() {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);

    // Fetch Products
    const productSheet = ss.getSheetByName("Products");
    const productData = productSheet.getDataRange().getValues();
    const products = productData
        .slice(1)
        .map((row) => ({
            id: row[0],
            name: row[1],
            price: row[2],
            stock: row[3],
            status: row[4],
        }))
        .filter((p) => p.status === "Active");

    // Hitung Dashboard Stats & Ambil 10 Transaksi Terakhir
    const orderSheet = ss.getSheetByName("Orders");
    const orderData = orderSheet.getDataRange().getValues();
    let omzetHariIni = 0;
    let omzetBulanIni = 0;
    const today = new Date();
    let recentOrders = [];

    if (orderData.length > 1) {
        const orders = orderData.slice(1);
        orders.forEach((row) => {
            const date = new Date(row[2]);
            const total = Number(row[8]) || 0;

            if (date.getMonth() === today.getMonth() && date.getFullYear() === today.getFullYear()) {
                omzetBulanIni += total;
                if (date.getDate() === today.getDate()) {
                    omzetHariIni += total;
                }
            }
        });

        // Ambil 10 transaksi terakhir untuk tabel dashboard
        recentOrders = orders
            .map((row) => ({
                invoiceNo: row[1],
                date: Utilities.formatDate(new Date(row[2]), Session.getScriptTimeZone(), "dd/MM/yyyy HH:mm"),
                customer: row[3],
                product: row[5],
                qty: row[6],
                total: row[8],
                status: row[9],
            }))
            .reverse()
            .slice(0, 10);
    }

    return {
        products: products,
        stats: {
            omzetHariIni: omzetHariIni,
            omzetBulanIni: omzetBulanIni,
            totalTransaksi: orderData.length > 1 ? orderData.length - 1 : 0,
        },
        recentOrders: recentOrders,
    };
}

// 3. Core API: Submit Order
function submitOrder(payload) {
    try {
        const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
        const orderSheet = ss.getSheetByName("Orders");
        const logSheet = ss.getSheetByName("Logs");

        // Generate ID & Invoice Number
        const orderId = Utilities.getUuid();
        const dateNow = new Date();
        const yearMonth = Utilities.formatDate(dateNow, Session.getScriptTimeZone(), "yyyyMM");

        const lock = LockService.getScriptLock();
        lock.waitLock(5000);

        const lastRow = orderSheet.getLastRow();
        const urutan = lastRow > 1 ? lastRow : 1;
        const invoiceNo = `INV-${yearMonth}-${String(urutan).padStart(3, "0")}`;

        const total = payload.qty * payload.price;
        const currentUser = Session.getActiveUser().getEmail() || "Anonim";

        // Simpan ke Sheet Orders
        orderSheet.appendRow([orderId, invoiceNo, dateNow, payload.customerName, payload.waNumber, payload.productName, payload.qty, payload.price, total, payload.paymentStatus, payload.paymentMethod, currentUser]);

        // Audit Log
        logSheet.appendRow([dateNow, currentUser, "CREATE_ORDER", "", invoiceNo]);
        lock.releaseLock();

        // Return Data untuk keperuan Generate PDF di Client
        payload.invoiceNo = invoiceNo;
        payload.dateStr = Utilities.formatDate(dateNow, Session.getScriptTimeZone(), "dd MMMM yyyy");

        return {
            status: "success",
            invoiceNo: invoiceNo,
            payloadData: payload,
            message: "Order berhasil disimpan.",
        };
    } catch (error) {
        return { status: "error", message: error.toString() };
    }
}

// 4. Core API: Generate PDF Invoice
function generateInvoicePDF(orderData) {
    try {
        const htmlTemplate = `
      <div style="font-family: Arial, sans-serif; padding: 40px; color: #1e293b;">
        <h1 style="color: #2563eb; margin-bottom: 5px; font-size: 32px;">INVOICE</h1>
        <p style="color: #64748b; margin-top: 0; font-size: 14px;">Nomor: <strong>${orderData.invoiceNo}</strong><br>Tanggal: ${orderData.dateStr}</p>
        
        <div style="margin-top: 40px; margin-bottom: 30px; background: #f8fafc; padding: 15px; border-radius: 8px;">
          <p style="margin: 0; font-size: 14px; color: #64748b;">Ditagihkan kepada:</p>
          <p style="margin: 5px 0 0 0; font-size: 18px;"><strong>${orderData.customerName}</strong></p>
          <p style="margin: 5px 0 0 0; font-size: 14px;">WhatsApp: ${orderData.waNumber}</p>
        </div>
        
        <table style="width: 100%; border-collapse: collapse; margin-top: 20px;">
          <thead>
            <tr style="background-color: #e2e8f0; text-align: left;">
              <th style="padding: 12px; border-bottom: 2px solid #cbd5e1;">Deskripsi Produk</th>
              <th style="padding: 12px; border-bottom: 2px solid #cbd5e1;">Harga Satuan</th>
              <th style="padding: 12px; border-bottom: 2px solid #cbd5e1; text-align: center;">Qty</th>
              <th style="padding: 12px; border-bottom: 2px solid #cbd5e1; text-align: right;">Total</th>
            </tr>
          </thead>
          <tbody>
            <tr>
              <td style="padding: 12px; border-bottom: 1px solid #e2e8f0;">${orderData.productName}</td>
              <td style="padding: 12px; border-bottom: 1px solid #e2e8f0;">Rp ${orderData.price}</td>
              <td style="padding: 12px; border-bottom: 1px solid #e2e8f0; text-align: center;">${orderData.qty}</td>
              <td style="padding: 12px; border-bottom: 1px solid #e2e8f0; text-align: right;">Rp ${orderData.qty * orderData.price}</td>
            </tr>
          </tbody>
        </table>
        
        <div style="margin-top: 30px; text-align: right;">
          <h2 style="color: #0f172a; margin-bottom: 5px;">Total Tagihan: Rp ${orderData.qty * orderData.price}</h2>
          <p style="margin-top: 5px; font-size: 14px;">Status: <span style="color: ${orderData.paymentStatus === "Lunas" ? "#10b981" : "#ef4444"}; font-weight: bold;">${orderData.paymentStatus}</span></p>
          <p style="margin-top: 5px; font-size: 14px; color: #64748b;">Metode: ${orderData.paymentMethod}</p>
        </div>
        
        <div style="margin-top: 60px; text-align: center; color: #94a3b8; font-size: 12px; border-top: 1px solid #e2e8f0; padding-top: 20px;">
          Terima kasih atas kepercayaan Anda kepada UMKM kami.
        </div>
      </div>
    `;

        // Konversi HTML ke Blob PDF lalu Encode Base64 (agar tidak memakan kuota Google Drive)
        const blob = Utilities.newBlob(htmlTemplate, MimeType.HTML)
            .setName(orderData.invoiceNo + ".pdf")
            .getAs(MimeType.PDF);
        const base64 = Utilities.base64Encode(blob.getBytes());

        return { status: "success", data: base64, filename: orderData.invoiceNo + ".pdf" };
    } catch (e) {
        return { status: "error", message: e.toString() };
    }
}

// 5. Core API: Export Laporan Penjualan (CSV / XLSX)
function exportReport(format) {
    try {
        const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
        const sheet = ss.getSheetByName("Orders");
        const gid = sheet.getSheetId();

        // Gunakan internal export endpoint dari Google Sheets API
        const url = `https://docs.google.com/spreadsheets/d/${SPREADSHEET_ID}/export?format=${format}&gid=${gid}`;
        const token = ScriptApp.getOAuthToken(); // Membutuhkan re-otorisasi di deployment

        const response = UrlFetchApp.fetch(url, {
            headers: { Authorization: "Bearer " + token },
        });

        const blob = response.getBlob();
        const dateLabel = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyyMMdd");

        return {
            status: "success",
            filename: `Laporan_Penjualan_${dateLabel}.${format}`,
            data: Utilities.base64Encode(blob.getBytes()),
            mimeType: response.getHeaders()["Content-Type"],
        };
    } catch (e) {
        return { status: "error", message: e.toString() };
    }
}

// 6. Core API: Ambil Semua Produk (Manajemen)
function getAllProducts() {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const productSheet = ss.getSheetByName("Products");
    const productData = productSheet.getDataRange().getValues();
    return productData.slice(1).map((row) => ({
        id: row[0],
        name: row[1],
        price: row[2],
        stock: row[3],
        status: row[4],
    }));
}

// 7. Core API: Simpan / Update Produk
function saveProduct(product) {
    try {
        const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
        const productSheet = ss.getSheetByName("Products");
        const data = productSheet.getDataRange().getValues();
        const logSheet = ss.getSheetByName("Logs");
        const currentUser = Session.getActiveUser().getEmail() || "Anonim";
        const dateNow = new Date();

        if (product.id) {
            for (let i = 1; i < data.length; i++) {
                if (data[i][0] === product.id) {
                    productSheet.getRange(i + 1, 2, 1, 4).setValues([[product.name, product.price, product.stock, product.status]]);
                    logSheet.appendRow([dateNow, currentUser, "UPDATE_PRODUCT", data[i][1], product.name]);
                    return { status: "success", message: "Produk berhasil diupdate" };
                }
            }
            return { status: "error", message: "Produk tidak ditemukan" };
        } else {
            const newId = "PRD-" + new Date().getTime().toString().slice(-6);
            productSheet.appendRow([newId, product.name, product.price, product.stock, product.status]);
            logSheet.appendRow([dateNow, currentUser, "ADD_PRODUCT", "", product.name]);
            return { status: "success", message: "Produk berhasil ditambahkan" };
        }
    } catch (e) {
        return { status: "error", message: e.toString() };
    }
}
