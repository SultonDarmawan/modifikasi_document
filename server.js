const express = require('express');
const multer = require('multer');
const fs = require('fs-extra');
const path = require('path');
const PizZip = require('pizzip');
const Docxtemplater = require('docxtemplater');
const { execSync } = require('child_process');
const archiver = require('archiver');
const session = require('express-session');

const app = express();
const upload = multer({ dest: 'uploads/' });

app.use(express.static('public'));
app.use(express.json());

// --- SESSION SETUP ---
app.use(session({
    secret: 'docprocessor-secret-key',
    resave: false,
    saveUninitialized: false,
    cookie: { maxAge: 24 * 60 * 60 * 1000 }
}));

// --- DATABASE USER ---
const USERS_FILE = path.join(__dirname, 'users.json');
const getUsers = async () => {
    if (!await fs.pathExists(USERS_FILE)) return [];
    return fs.readJson(USERS_FILE);
};
const saveUsers = async (users) => {
    await fs.writeJson(USERS_FILE, users, { spaces: 2 });
};

// --- MIDDLEWARE AUTH ---
const checkAuth = (req, res, next) => {
    if (req.session.user) return next();
    res.status(401).send('Silakan login terlebih dahulu.');
};

// ==========================================
// SSE LOGGING SYSTEM (KIRIM LOG KE FRONTEND)
// ==========================================
const clients = {}; // Menyimpan koneksi user

app.get('/stream-logs', checkAuth, (req, res) => {
    res.setHeader('Content-Type', 'text/event-stream');
    res.setHeader('Cache-Control', 'no-cache');
    res.setHeader('Connection', 'keep-alive');
    res.flushHeaders();

    const username = req.session.user;
    clients[username] = res; // Simpan koneksi user

    req.on('close', () => {
        delete clients[username]; // Hapus koneksi jika tab ditutup
    });
});

// Fungsi untuk console.log sekaligus kirim ke UI
const sendLog = (username, message) => {
    console.log(`[${username}] ${message}`); // Tetap tampil di terminal VSCode/CMD
    if (clients[username]) {
        clients[username].write(`data: ${message}\n\n`); // Kirim ke frontend
    }
};

// ==========================================
// ROUTE AUTENTIKASI
// ==========================================
app.get('/auth/me', (req, res) => {
    if (req.session.user) res.json({ username: req.session.user });
    else res.status(401).json({ error: 'Not logged in' });
});

app.post('/auth/register', async (req, res) => {
    const { username, password } = req.body;
    if (!username || !password) return res.status(400).send('Username dan Password wajib diisi.');
    const users = await getUsers();
    if (users.find(u => u.username === username)) return res.status(400).send('Username sudah terdaftar.');
    users.push({ username, password });
    await saveUsers(users);
    res.send('Registrasi berhasil! Silakan login.');
});

app.post('/auth/login', async (req, res) => {
    const { username, password } = req.body;
    const users = await getUsers();
    const user = users.find(u => u.username === username && u.password === password);
    if (user) {
        req.session.user = user.username;
        res.send('Login berhasil');
    } else {
        res.status(401).send('Username atau password salah.');
    }
});

app.post('/auth/logout', (req, res) => {
    req.session.destroy();
    res.send('Logout berhasil');
});

// --- HELPER MACRO VBSCRIPT (Update tambah argumen username) ---
const runVBScript = (username, vbsCode, stepName = 'Macro VBScript') => {
    const vbsFile = path.join(__dirname, `temp_macro_${Date.now()}_${Math.floor(Math.random()*1000)}.vbs`);
    fs.writeFileSync(vbsFile, vbsCode);
    try {
        sendLog(username, `  [+] Mulai eksekusi: ${stepName}...`);
        execSync(`cscript.exe //nologo "${vbsFile}"`, { timeout: 60000 });
        sendLog(username, `  [+] Selesai eksekusi: ${stepName}.`);
    } catch (err) {
        sendLog(username, `  [!] ERROR saat eksekusi ${stepName}: ${err.message}`);
        throw err; 
    } finally {
        if (fs.existsSync(vbsFile)) fs.unlinkSync(vbsFile);
    }
};

const convertToDocx = (username, inputPath, outputPath) => {
    const vbs = `
On Error Resume Next
Set objWord = CreateObject("Word.Application")
objWord.Visible = False
objWord.DisplayAlerts = 0 
Set objDoc = objWord.Documents.Open("${path.resolve(inputPath).replace(/\\/g, '\\\\')}", False, True) 
objDoc.SaveAs2 "${path.resolve(outputPath).replace(/\\/g, '\\\\')}", 16
objDoc.Close False
objWord.Quit
Set objDoc = Nothing
Set objWord = Nothing
    `;
    runVBScript(username, vbs, 'Konversi .doc ke .docx');
};

const convertToPdfNative = (username, inputPath, outputPath) => {
    const vbs = `
On Error Resume Next
Set objWord = CreateObject("Word.Application")
objWord.Visible = False
objWord.DisplayAlerts = 0
Set objDoc = objWord.Documents.Open("${path.resolve(inputPath).replace(/\\/g, '\\\\')}", False, True)
objDoc.ExportAsFixedFormat "${path.resolve(outputPath).replace(/\\/g, '\\\\')}", 17
objDoc.Close False
objWord.Quit
Set objDoc = Nothing
Set objWord = Nothing
    `;
    runVBScript(username, vbs, 'Konversi DOCX ke PDF');
};

const formatWordDocument = (username, docxPath, sigPath) => {
    let insertSigCode = '';
    if (sigPath) {
        const cleanSigPath = path.resolve(sigPath);
        insertSigCode = `
' PENYISIPAN TANDA TANGAN
Err.Clear
Set rngSig = objDoc.Content
rngSig.Find.ClearFormatting
With rngSig.Find
    .Text = "dr. Erliyati"
    .Forward = False
    .Wrap = 0
End With
If rngSig.Find.Execute() Then
    rngSig.Collapse 1 
    rngSig.InsertParagraphBefore
    rngSig.Collapse 1 
    Set pic = objDoc.InlineShapes.AddPicture("${cleanSigPath}", False, True, rngSig)
    pic.Range.Font.Underline = 0 
    Dim origW, origH, targetH, targetW
    origW = pic.Width
    origH = pic.Height
    targetH = 60
    If origH > 0 Then
        targetW = origW * (targetH / origH)
        pic.Height = targetH
        pic.Width = targetW
    End If
    pic.Range.ParagraphFormat.Alignment = 1
    rngSig.Next(1, 1).Font.Underline = 0
    rngSig.Next(1, 1).Font.Bold = False
Else
    Set rngDir = objDoc.Content
    rngDir.Find.ClearFormatting
    With rngDir.Find
        .Text = "Direktur"
        .Forward = False
        .Wrap = 0
    End With
    If rngDir.Find.Execute() Then
        rngDir.Collapse 0 
        rngDir.InsertParagraphAfter
        rngDir.Collapse 0
        Set pic = objDoc.InlineShapes.AddPicture("${cleanSigPath}", False, True, rngDir)
        pic.Range.Font.Underline = 0
        origW = pic.Width
        origH = pic.Height
        targetH = 60
        If origH > 0 Then
            targetW = origW * (targetH / origH)
            pic.Height = targetH
            pic.Width = targetW
        End If
        pic.Range.ParagraphFormat.Alignment = 1
        rngDir.Collapse 0
        rngDir.InsertParagraphAfter
        rngDir.InsertAfter "dr. Erliyati, M. Kes"
        rngDir.Font.Underline = 0
        rngDir.Font.Bold = False
        rngDir.ParagraphFormat.Alignment = 1
        rngDir.Collapse 0
        rngDir.InsertParagraphAfter
        rngDir.InsertAfter "NIP. 19700722 200012 2 003"
        rngDir.Font.Underline = 0
        rngDir.Font.Bold = False
        rngDir.ParagraphFormat.Alignment = 1
    End If
End If
Err.Clear
        `;
    }

    const vbs = `
On Error Resume Next
Set objWord = CreateObject("Word.Application")
objWord.Visible = False
objWord.DisplayAlerts = 0
Set objDoc = objWord.Documents.Open("${path.resolve(docxPath).replace(/\\/g, '\\\\')}")
${insertSigCode}

' 2. REPLACE TAHUN
Dim arrFind, arrReplace, j, s, h, f
arrFind = Array("04 Mei 2022", "4 Mei 2022", "2022", "2023")
arrReplace = Array("05 Mei 2025", "05 Mei 2025", "2025", "2025")
For j = 0 To UBound(arrFind)
    objDoc.Content.Find.Execute arrFind(j), False, False, False, False, False, True, 1, False, arrReplace(j), 2
    For Each s In objDoc.Sections
        For Each h In s.Headers
            h.Range.Find.Execute arrFind(j), False, False, False, False, False, True, 1, False, arrReplace(j), 2
        Next
        For Each f In s.Footers
            f.Range.Find.Execute arrFind(j), False, False, False, False, False, True, 1, False, arrReplace(j), 2
        Next
    Next
Next

' 3. TANGGAL TERBIT KOSONG
Dim tbl, cl, txt, k, hasNumber
For Each tbl In objDoc.Tables
    For Each cl In tbl.Range.Cells
        txt = Replace(Replace(cl.Range.Text, Chr(13), ""), Chr(7), "")
        If InStr(1, txt, "Tanggal terbit", 1) > 0 Then
            hasNumber = False
            For k = 1 To Len(txt)
                If IsNumeric(Mid(txt, k, 1)) Then
                    hasNumber = True
                    Exit For
                End If
            Next
            If Not hasNumber Then
                cl.Range.Text = "Tanggal terbit" & vbCr & "05 Mei 2025"
            End If
        End If
    Next
Next

' 4. KEBIJAKAN
Err.Clear
Dim tbK, clK, txtK, targetClK, rngTK, policyFound, rngK, rngSearch
policyFound = False
For Each tbK In objDoc.Tables
    For Each clK In tbK.Range.Cells
        txtK = Replace(Replace(clK.Range.Text, Chr(13), ""), Chr(7), "")
        If InStr(1, UCase(Trim(txtK)), "KEBIJAKAN") > 0 Then
            If Len(Trim(txtK)) <= 15 Then
                Set targetClK = clK.Next
            Else
                Set targetClK = clK
            End If
            If Not targetClK Is Nothing Then
                Set rngTK = targetClK.Range
                rngTK.SetRange targetClK.Range.End - 1, targetClK.Range.End - 1
                rngTK.InsertAfter vbCr & "Peraturan Direktur Nomor. 2 Tahun 2022 tentang Pola Tata Kelola (Hospital by laws) RSUD dr. H. Moh. Anwar Sumenep."
                policyFound = True
                Exit For
            End If
        End If
    Next
    If policyFound Then Exit For
Next
If Not policyFound Then
    Set rngK = objDoc.Content
    If rngK.Find.Execute("KEBIJAKAN", True, True, False, False, False, True, 1, False, "", 0) Then
        Set rngSearch = objDoc.Range(rngK.End, objDoc.Content.End)
        If rngSearch.Find.Execute("PROSEDUR", True, True, False, False, False, True, 1, False, "", 0) Then
            rngSearch.Paragraphs(1).Range.InsertBefore "Peraturan Direktur Nomor. 2 Tahun 2022 tentang Pola Tata Kelola (Hospital by laws) RSUD dr. H. Moh. Anwar Sumenep." & vbCr
        End If
    End If
End If
Err.Clear

' 5. FORMAT & AUTO-HEIGHT
objDoc.Content.Font.Name = "Bookman Old Style"
objDoc.Content.Font.Size = 12
objDoc.Content.ParagraphFormat.LineSpacingRule = 5
objDoc.Content.ParagraphFormat.LineSpacing = objWord.LinesToPoints(1.15)
objDoc.Content.ParagraphFormat.SpaceAfter = 0
objDoc.Content.ParagraphFormat.SpaceBefore = 0
For Each tbl In objDoc.Tables
    tbl.Rows.HeightRule = 0          
    tbl.Range.Cells.WordWrap = True  
    tbl.AutoFitBehavior 1            
    If InStr(1, tbl.Range.Text, "KABUPATEN SUMENEP", 1) > 0 Then
        tbl.Range.ParagraphFormat.LineSpacingRule = 5
        tbl.Range.ParagraphFormat.LineSpacing = objWord.LinesToPoints(1.15)
        tbl.Range.ParagraphFormat.SpaceAfter = 0
        tbl.Range.ParagraphFormat.SpaceBefore = 0
        tbl.Borders(-3).LineStyle = 1
        tbl.Borders(-3).LineWidth = 12 
    End If
Next
For Each s In objDoc.Sections
    For Each h In s.Headers
        h.Range.Font.Name = "Bookman Old Style"
        h.Range.Font.Size = 12
        h.Range.ParagraphFormat.LineSpacingRule = 5
        h.Range.ParagraphFormat.LineSpacing = objWord.LinesToPoints(1.15)
        h.Range.ParagraphFormat.SpaceAfter = 0
        h.Range.ParagraphFormat.SpaceBefore = 0
    Next
Next

' 6. BOLD SPO
Dim arrSPO, tSPO, rngSPO
arrSPO = Array("STANDAR PROSEDUR OPERASIONAL", "STANDAR PROSEDUR^pOPERASIONAL", "STANDAR PROSEDUR^lOPERASIONAL", "STANDAR PROSEDUR" & vbCr & "OPERASIONAL", "STANDAR PROSEDUR" & Chr(11) & "OPERASIONAL")
For Each tSPO In arrSPO
    Set rngSPO = objDoc.Content
    rngSPO.Find.ClearFormatting
    With rngSPO.Find
        .Text = tSPO
        .Forward = True
        .Wrap = 0 
    End With
    Do While rngSPO.Find.Execute()
        rngSPO.Font.Bold = True
        rngSPO.Collapse 0 
    Loop
Next

objDoc.Save
objDoc.Close False
objWord.Quit
Set objDoc = Nothing
Set objWord = Nothing
    `;
    runVBScript(username, vbs, 'Formatting Word & TTD');
};

// ==========================================
// ROUTE PROSES DOKUMEN (Dengan Logs)
// ==========================================
app.post('/process', checkAuth, upload.any(), async (req, res) => {
    const user = req.session.user;
    const { docNumber } = req.body;
    const files = req.files.filter(f => f.fieldname === 'files');
    const signatureFile = req.files.find(f => f.fieldname === 'signature');

    const userWordDir = path.join(__dirname, 'processed', user, 'word');
    await fs.ensureDir(userWordDir);
    
    let validSigPath = null;
    if (signatureFile) {
        sendLog(user, `[INIT] Menyiapkan file Tanda Tangan...`);
        const ext = path.extname(signatureFile.originalname) || '.png';
        validSigPath = signatureFile.path + ext;
        await fs.rename(signatureFile.path, validSigPath);
    }

    let successCount = 0; let failCount = 0;

    for (const file of files) {
        if (file.originalname.startsWith('~$')) continue;
        try {
            sendLog(user, `\n=========================================`);
            sendLog(user, `[WORD] MULAI: ${file.originalname}`);
            
            const ext = path.extname(file.originalname).toLowerCase();
            const cleanName = path.parse(file.originalname).name;
            const finalDocxPath = path.join(userWordDir, `${cleanName}.docx`);

            if (ext === '.doc') {
                sendLog(user, `-> Konversi .doc ke .docx...`);
                convertToDocx(user, file.path, finalDocxPath);
            } else if (ext === '.docx') {
                sendLog(user, `-> Menyalin file .docx...`);
                await fs.copy(file.path, finalDocxPath);
            } else {
                sendLog(user, `-> [SKIP] Bukan Word.`);
                continue;
            }

            if (docNumber) {
                sendLog(user, `-> Menyisipkan nomor dokumen (Docxtemplater)...`);
                let fileBuffer = await fs.readFile(finalDocxPath);
                const zip = new PizZip(fileBuffer);
                const doc = new Docxtemplater(zip, { paragraphLoop: true, linebreaks: true });
                doc.setData({ nomor: docNumber });
                doc.render();
                await fs.writeFile(finalDocxPath, doc.getZip().generate({ type: 'nodebuffer' }));
            }

            sendLog(user, `-> Menjalankan Formatting Global (Font, Spasi, TTD)...`);
            formatWordDocument(user, finalDocxPath, validSigPath);
            
            sendLog(user, `[SUKSES] ${file.originalname} Selesai.`);
            successCount++;
        } catch (err) {
            sendLog(user, `[GAGAL] ${file.originalname}: ${err.message}`);
            failCount++;
        } finally {
            if (await fs.pathExists(file.path)) await fs.unlink(file.path);
        }
    }
    
    if (validSigPath && await fs.pathExists(validSigPath)) await fs.unlink(validSigPath);
    
    const finalMsg = `\nProses Selesai! Berhasil: ${successCount}, Gagal: ${failCount}.`;
    sendLog(user, finalMsg);
    res.send(finalMsg);
});

app.post('/process-pdf', checkAuth, upload.any(), async (req, res) => {
    const user = req.session.user;
    const files = req.files.filter(f => f.fieldname === 'pdfFiles');
    const userPdfDir = path.join(__dirname, 'processed', user, 'pdf');
    await fs.ensureDir(userPdfDir);
    
    let successCount = 0; let failCount = 0;

    for (const file of files) {
        if (file.originalname.startsWith('~$')) continue;
        try {
            sendLog(user, `\n=========================================`);
            sendLog(user, `[PDF] MULAI: ${file.originalname}`);
            
            const ext = path.extname(file.originalname).toLowerCase();
            const cleanName = path.parse(file.originalname).name;
            let tempDocxPath = file.path;
            const finalPdfPath = path.join(userPdfDir, `${cleanName}.pdf`);

            if (ext === '.doc') {
                sendLog(user, `-> [PDF] Konversi awal .doc ke .docx...`);
                tempDocxPath = path.join(__dirname, 'uploads', `${cleanName}_temp.docx`);
                convertToDocx(user, file.path, tempDocxPath);
            } else if (ext !== '.docx') {
                sendLog(user, `-> [SKIP] Bukan Word.`);
                continue;
            }

            sendLog(user, `-> Menjalankan konversi PDF...`);
            convertToPdfNative(user, tempDocxPath, finalPdfPath);
            
            sendLog(user, `[SUKSES] ${file.originalname} diubah ke PDF.`);
            successCount++;

            if (tempDocxPath !== file.path && await fs.pathExists(tempDocxPath)) {
                await fs.unlink(tempDocxPath);
            }
        } catch (err) {
            sendLog(user, `[GAGAL] ${file.originalname}: ${err.message}`);
            failCount++;
        } finally {
            if (await fs.pathExists(file.path)) await fs.unlink(file.path);
        }
    }
    
    const finalMsg = `\nKonversi PDF Selesai! Berhasil: ${successCount}, Gagal: ${failCount}.`;
    sendLog(user, finalMsg);
    res.send(finalMsg);
});

// ==========================================
// ROUTE MANAJEMEN FILE PER USER
// ==========================================
app.get('/processed-files', checkAuth, async (req, res) => {
    try {
        const userWordDir = path.join(__dirname, 'processed', req.session.user, 'word');
        const userPdfDir = path.join(__dirname, 'processed', req.session.user, 'pdf');
        
        await fs.ensureDir(userWordDir);
        await fs.ensureDir(userPdfDir);
        
        let wordFiles = await fs.readdir(userWordDir);
        let pdfFiles = await fs.readdir(userPdfDir);
        
        res.json({
            word: wordFiles.filter(f => !f.startsWith('~$')),
            pdf: pdfFiles.filter(f => !f.startsWith('~$'))
        });
    } catch (err) { res.status(500).send(err.message); }
});

app.get('/download/:type/:filename', checkAuth, (req, res) => {
    const { type, filename } = req.params;
    const filepath = path.join(__dirname, 'processed', req.session.user, type, filename);
    if (fs.existsSync(filepath)) res.download(filepath);
    else res.status(404).send('File tidak ditemukan.');
});

app.get('/download-zip/:type', checkAuth, (req, res) => {
    const { type } = req.params;
    const folderPath = path.join(__dirname, 'processed', req.session.user, type);
    if (!fs.existsSync(folderPath)) return res.status(404).send('Folder tidak ditemukan.');

    res.attachment(`Hasil_Proses_${type.toUpperCase()}.zip`);
    const archive = archiver('zip', { zlib: { level: 9 } });
    archive.on('error', err => res.status(500).send({error: err.message}));
    archive.pipe(res);
    archive.directory(folderPath, false);
    archive.finalize();
});

app.delete('/delete-all/:type', checkAuth, async (req, res) => {
    const { type } = req.params;
    const folderPath = path.join(__dirname, 'processed', req.session.user, type);
    try {
        if (await fs.pathExists(folderPath)) await fs.emptyDir(folderPath);
        res.send(`Semua file ${type.toUpperCase()} berhasil dihapus.`);
    } catch (err) {
        res.status(500).send('Gagal menghapus file.');
    }
});

app.listen(3000, () => console.log('Server berjalan di http://localhost:3000'));