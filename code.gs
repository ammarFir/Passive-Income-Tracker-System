//helper function mengambil id dari db
function getSpreadsheetId () {
  return PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID');
}

//endpoint utama HTTP POST
function doPost (e) {

  try {
      //parseRequestData = mengambil data JSON dri fe
      const rawData = parseRequestData(e);

      //jika aksi yg dikirm itu 'delete'
      if (rawData.action === 'delete') {
        //panggil pungsi hapus untuk data by id
        const isDeleted = deleteIncome(rawData.id);

        if (isDeleted) {
          return createJsonResponse({status: "success", message: "Data telah dihapus"});
        } else {
          throw new Error("Data tidak ditemukan")
        }
      }

      if (rawData.action === 'update') {
        const validData = validateIncomeData(rawData);
        const isUpdated = updateIncome(rawData.id, validData.asalUang, validData.nominal);


        if (isUpdated) {
          return createJsonResponse({status: "success", message: "Data berhasil diupdate"});
        } else {
          throw new Error("Data tidak ditemukan")
        }
      }

      //mengecek validasi data
      const validData = validateIncomeData(rawData);

      //mensave data
      const savedData = saveIncomeToSheet(validData);

      //mengembalikan respons sukses ke fe dalam JSON
      return createJsonResponse({

        status: "success",
        message: "Data Berhasil Disimpan",
        data: savedData
      });
  } catch (error) {

    return createJsonResponse({
      status: "error",
      message: error.message
    });
  }
  }


//parse objek data jadi text
function createJsonResponse(data) {
  return ContentService //memanggil  klass contentservis bawaan google

  .createTextOutput(JSON.stringify(data)) //mengubah objek data  menjadi teks JSON , lalu dibungkus jadi text ouput
  .setMimeType(ContentService.MimeType.JSON);//tipe output jadi JSON agar dikenali browser
}


//dari teks JSON fe jadi object js be
function parseRequestData(e) { //e objek data dari doPost

  if(!e || !e.postData || !e.postData.contents) { 
    //!e request data kosong , !e.postData tidak punya postData , !e.postDataContent isinya kosong
    throw new Error("Data tidak ditemukan");
  }

  return JSON.parse(e.postData.contents);//mengubah teks JSON dari fe jadi object js be
}


//valdasi nominal dan asal uang
function validateIncomeData(data) {

  const asalUang = data.asal_uang ? data.asal_uang.trim() : "";
  //merapikan asal uang, hapus spasi ujung , string kosong jika tidak ada isi
const nominal = Number(data.nominal);


  if (asalUang === "") {
    throw new Error("Asal uang tidak boleh kosong");
  }

  if (isNaN(nominal) || nominal <= 0) {
    throw new Error("nominal harus berupa angka dan lebih dari 0");
  }

  return { asalUang, nominal}
}

//fungsi membuat id transaksi otomatis
function generateNewId(sheet) {
  //menerima param objek sheet

  //mengambil lalu mengucnci ekseksui script sermentra
  const lock = LockService.getScriptLock();

  //maksimal 10 detik
  lock.waitLock(10000);

  try {

//mendapatkan last sheet data
    const lastRow = sheet.getLastRow();

    //jika hanya 1 data , maka kembalikan id 1
    if(lastRow <= 1) return 1;

//mengambil nilai di kolom 1 
    const lastId  = sheet.getRange(lastRow, 1).getValue();

      return Number(lastId) + 1;
    } finally {
      lock.releaseLock();
    }
  }



 //simpan data
  function saveIncomeToSheet(data) {

    //akses data
    const ss = SpreadsheetApp.openById(getSpreadsheetId());

    //akses sheet nya
    const sheet = ss.getSheetByName('Sheet1');

    //generate ID unik
    const newId = generateNewId(sheet);

    //ambil waktu dari server google
    const now = new Date();
    const tanggal = Utilities.formatDate(now, "Asia/Makassar", "yyyy-MM-dd");

    //ambil waktu dan memformat
    const waktu = Utilities.formatDate(now, "Asia/Makassar", "yyyy-MM-dd HH:mm:ss");


    //menambah data baru
    sheet.appendRow([newId, data.asalUang, data.nominal, tanggal, waktu]);

    //return data lalu balikin ke be
    return { id: newId,
             asal_uang: data.asalUang,
             nominal: data.nominal,
             tanggal: tanggal,
             waktu: waktu
              };

  }
  //fungsi yg dieksekusi saat Url web dibuka/render
  function doGet(e) {

    //ambil data pake fungsi getTodayIncome
    if(e && e.parameter && e.parameter.action === 'getData') {
    return createJsonResponse(getTodayIncome());
    }
  //klo kosong tampilkan spt biasa
    return HtmlService.createTemplateFromFile('index')
    .evaluate()
    .setTitle('Personal Income Tracker')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
  }

//untuk nampilin list income
function getTodayIncome() {

  //akses spreadsheet
  const ss = SpreadsheetApp.openById(getSpreadsheetId());

  //ambil sheet1
  const sheet = ss.getSheetByName('Sheet1');

//akses dan cek baris terakhir
  const lastRow = sheet.getLastRow();

//jika data kosong maka balikin array kosong
  if (lastRow <= 1) return [];

//ambil data dari baris 2 sampai habis , kolom 1 - 5
  const dataRange = sheet.getRange(2,1,lastRow - 1, 5).getValues();

//waktu
  const today = Utilities.formatDate(new Date(), "Asia/Makassar", "yyyy-MM-dd");

//array penampung
  const result = [];
  //looping munudr dari bawah ke atas
  for (let i = dataRange.length - 1; i >= 0; i--) {

    //ambil data
    const row = dataRange[i];
    //
    //format tanggal 
    const tanggal = Utilities.formatDate(new Date(row[3]), "Asia/Makassar", "yyyy-MM-dd");

    //validasi data
    if (tanggal === today) {
      result.push({
        id:row[0],
        asal_uang: row[1],
        nominal: row[2],
        tanggal: tanggal,
        waktu: Utilities.formatDate(new Date(row[4]), "Asia/Makassar", "HH:mm")
      });
    }
  }

  return result;
}

//logik hapus data yg dipilih

function deleteIncome(id) {
  //objek yg di hapus dari id
  
  //akses spreadsheet
  const ss = SpreadsheetApp.openById(getSpreadsheetId());
  
  //ambil sheet 1
  const sheet = ss.getSheetByName('Sheet1');

  //cek baris terakhir
  const lastRow = sheet.getLastRow();

  //kembalikan false jika data kosong
  if (lastRow <= 1) return false;

  //ambil semua data di kolom A/id dari baris 2 sampe bawah/lastRow
  const idRange = sheet.getRange(2,1, lastRow - 1, 1).getValues();

  //jika id di sheet sama dngn id yg dicari
  for(let i = 0; i < idRange.length; i++) {
    if (Number(idRange[i][0]) === Number(id)) {
      sheet.deleteRow(i+2);
      return true;
    }
  }
  return false;
}

//fungsi untuk edit data
function updateIncome(id, newAsalUang, newNominal) {

  //fungsi untuk akses
  const ss = SpreadsheetApp.openById(getSpreadsheetId());

  //fungsi akses sheet
  const sheet = ss.getSheetByName('Sheet1');

  //untuk mendapatkan data
  const lastRow = sheet.getLastRow();

  //jika data kosong maka kembalikan false
  if (lastRow <= 1) return false;

  //akses id
  const idRange = sheet.getRange(2,1, lastRow - 1, 1).getValues();

  //
  for(let i = 0; i < idRange.length; i++) {
    if(Number(idRange[i][0]) === Number(id)){

      sheet.getRange(i + 2, 2).setValue(newAsalUang);
      sheet.getRange(i + 2, 3).setValue(newNominal);
      return true
    }
  }

  return false;
}






























