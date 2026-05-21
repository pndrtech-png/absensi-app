import { useState, useEffect } from "react";
import * as XLSX from "xlsx";

const initialStudents = [
  // ================= XI =================
  { id: 1, nama: "ADNAN MAULANA", nis: "2425.10034", kelas: "XI" },
  { id: 2, nama: "AHMAD FACHRI NASUTION", nis: "2425.10035", kelas: "XI" },
  { id: 3, nama: "ALIF SETIAWAN", nis: "2425.10037", kelas: "XI" },
  { id: 4, nama: "BAGUS YUSMAN TRI PRASETIO", nis: "2425.10038", kelas: "XI" },
  { id: 5, nama: "DAVID SINAGA", nis: "2425.10039", kelas: "XI" },
  { id: 6, nama: "DONI FIRMANSYAH NUR ALFARIZI", nis: "2425.10040", kelas: "XI" },
  { id: 7, nama: "GALANG ASHARI", nis: "2425.10041", kelas: "XI" },
  { id: 8, nama: "KEVIN ZULIAN", nis: "2425.10042", kelas: "XI" },
  { id: 9, nama: "M. RIZKI", nis: "2425.10043", kelas: "XI" },
  { id: 10, nama: "MARCELLO JULIAN", nis: "2425.10044", kelas: "XI" },
  { id: 11, nama: "MOHAMAD ALBANI HIDAYAT", nis: "2425.10045", kelas: "XI" },
  { id: 12, nama: "MUHAMAD ANDIKA PUTRA PRATAMA", nis: "2425.10046", kelas: "XI" },
  { id: 13, nama: "MUHAMAD ARIZ PURNAMA", nis: "2425.10047", kelas: "XI" },
  { id: 14, nama: "MUHAMAD AZWAR HANAFI", nis: "2425.10048", kelas: "XI" },
  { id: 15, nama: "MUHAMAD FAISHAL PUTRA BIMA", nis: "2425.10049", kelas: "XI" },
  { id: 16, nama: "MUHAMAD FAJAR", nis: "2425.10050", kelas: "XI" },
  { id: 17, nama: "MUHAMAD RAMDAN", nis: "2425.10051", kelas: "XI" },
  { id: 18, nama: "MUHAMMAD ALFAHRI AHMAD", nis: "2425.10052", kelas: "XI" },
  { id: 19, nama: "MUHAMMAD RAFFI HIDAYAT", nis: "2425.10053", kelas: "XI" },
  { id: 20, nama: "MUHAMMAD RAFFI KURNIAWAN", nis: "2425.10054", kelas: "XI" },
  { id: 21, nama: "NAJWAN AMIR MUCHSININ", nis: "2425.10055", kelas: "XI" },
  { id: 22, nama: "PUTRA ANDHIGA RIZKIYANSYAH", nis: "2425.10056", kelas: "XI" },
  { id: 23, nama: "RABBANII AUFA ALPIAN", nis: "2425.10057", kelas: "XI" },
  { id: 24, nama: "RADEN HARVANDI SATWIKA PRAJA", nis: "2425.10058", kelas: "XI" },
  { id: 25, nama: "RAGHIB", nis: "2425.10059", kelas: "XI" },
  { id: 26, nama: "RAPI AHMAD RIPAN", nis: "2425.10261", kelas: "XI" },
  { id: 27, nama: "RIFKY RAMA DIDAN", nis: "2425.10061", kelas: "XI" },
  { id: 28, nama: "SYAHRANANANDA IZMAN", nis: "2425.10062", kelas: "XI" },
  { id: 29, nama: "ZACHRAN MUZHAKY RAMADHAN", nis: "2425.10063", kelas: "XI" },
  { id: 30, nama: "ANDIKA ARYA DWI SAPUTRA", nis: "2425.10064", kelas: "XI" },
  { id: 31, nama: "ANGGA PRATAMA SUTIONO", nis: "2425.10066", kelas: "XI" },
  { id: 32, nama: "ASRAP DIMAS PURWANTO", nis: "2425.10067", kelas: "XI" },
  { id: 33, nama: "GOLDY FAHRY HIDAYAT", nis: "2425.10069", kelas: "XI" },
  { id: 34, nama: "M. RISKI", nis: "2425.10070", kelas: "XI" },
  { id: 35, nama: "MAHA AGUNG GEA", nis: "2425.10256", kelas: "XI" },
  { id: 36, nama: "MARCELLO CHRISTIAN ADISON", nis: "2425.10071", kelas: "XI" },
  { id: 37, nama: "MUHAMAD AKBAR LAHER", nis: "2425.10258", kelas: "XI" },
  { id: 38, nama: "MUHAMAD MALIK RAMADAN", nis: "2425.10075", kelas: "XI" },
  { id: 39, nama: "MUHAMAD RIDWAN", nis: "2425.10076", kelas: "XI" },
  { id: 40, nama: "MUHAMMAD AGUNG HANAFI", nis: "2425.10077", kelas: "XI" },
  { id: 41, nama: "MUHAMMAD ANDIKA PUTRA PRATAMA", nis: "2425.10078", kelas: "XI" },
  { id: 42, nama: "MUHAMMAD IRZI AL ZIBRAN", nis: "2425.10079", kelas: "XI" },
  { id: 43, nama: "MUHAMMAD ISMATULLAH", nis: "2425.10080", kelas: "XI" },
  { id: 44, nama: "MUHAMMAD SYARIF ABDILLAH", nis: "2425.10081", kelas: "XI" },
  { id: 45, nama: "NANA NURYANA", nis: "2425.10082", kelas: "XI" },
  { id: 46, nama: "PRAYOGA RAMDANI", nis: "2425.10083", kelas: "XI" },
  { id: 47, nama: "PUTRA NANDITO", nis: "2425.10084", kelas: "XI" },
  { id: 48, nama: "RAFLI PAMUNGKAS", nis: "2425.10085", kelas: "XI" },
  { id: 49, nama: "RIJAL UL FIKRI", nis: "2425.10086", kelas: "XI" },
  { id: 50, nama: "RISKI PEBRIAN", nis: "2425.10087", kelas: "XI" },
  { id: 51, nama: "TULUS HATI WARUWU", nis: "2425.10257", kelas: "XI" },
  { id: 52, nama: "ZAKI SANJAYA", nis: "2425.10088", kelas: "XI" },

  // ================= X =================
  { id: 53, nama: "ADRIAN FAUZI RIFALDI", nis: "2526.10031", kelas: "X" },
  { id: 54, nama: "CHRISTIAN PRAMONO SINAGA", nis: "2526.10032", kelas: "X" },
  { id: 55, nama: "DAFA AHNAF", nis: "2526.10033", kelas: "X" },
  { id: 56, nama: "GINAN MAULANA", nis: "2526.10034", kelas: "X" },
  { id: 57, nama: "HARVIZA IBNU FAJAR", nis: "2526.10035", kelas: "X" },
  { id: 58, nama: "IQBAL JULIAN", nis: "2526.10036", kelas: "X" },
  { id: 59, nama: "LEO PUTRA VERNANDO ZEBUA", nis: "2526.10037", kelas: "X" },
  { id: 60, nama: "M. FAQIH APRIAN HAITAMI", nis: "2526.10038", kelas: "X" },
  { id: 61, nama: "MARVEL BENYAMIN SETIAWAN", nis: "2526.10039", kelas: "X" },
  { id: 62, nama: "MOHAMMAD HAFIZ ANZHARI", nis: "2526.10040", kelas: "X" },
  { id: 63, nama: "MUCHAMMAD MAEZZA BANI", nis: "2526.10041", kelas: "X" },
  { id: 64, nama: "MUHAMAD AL FARIDZI PRATAMA", nis: "2526.10042", kelas: "X" },
  { id: 65, nama: "MUHAMAD ANGGA FEBRIANSYAH", nis: "2526.10043", kelas: "X" },
  { id: 66, nama: "MUHAMAD FAHRI IRAWAN", nis: "2526.10044", kelas: "X" },
  { id: 67, nama: "MUHAMAD FAISAL (B)", nis: "2526.10045", kelas: "X" },
  { id: 68, nama: "MUHAMAD JUNA SAEPUDIN", nis: "2526.10046", kelas: "X" },
  { id: 69, nama: "MUHAMAD NAZRIL", nis: "2526.10047", kelas: "X" },
  { id: 70, nama: "MUHAMAD RAFA PRATAMA", nis: "2526.10048", kelas: "X" },
  { id: 71, nama: "MUHAMAD REHAN", nis: "2526.10049", kelas: "X" },
  { id: 72, nama: "MUHAMAD RENDY APRIANSYAH", nis: "2526.10050", kelas: "X" },
  { id: 73, nama: "MUHAMMAD AWAL MAULUDIN", nis: "2526.10051", kelas: "X" },
  { id: 74, nama: "MUHAMMAD DIMAS NURIZKI", nis: "2526.10052", kelas: "X" },
  { id: 75, nama: "MUHAMMAD GIYA EPRIANSYA", nis: "2526.10053", kelas: "X" },
  { id: 76, nama: "MUHAMMAD HAIKAL MAJID", nis: "2526.10054", kelas: "X" },
  { id: 77, nama: "MUHAMMAD RAEZZEL IRAWAN", nis: "2526.10055", kelas: "X" },
  { id: 78, nama: "MUHAMMAD RAHMAN", nis: "2526.10056", kelas: "X" },
  { id: 79, nama: "MUHAMMAD RAKA RADITIYA WIJAYA", nis: "2526.10057", kelas: "X" },
  { id: 80, nama: "MUHAMMAD RAMDHAN AKBAR", nis: "2526.10058", kelas: "X" },
  { id: 81, nama: "MUHAMMAD RANDI", nis: "2526.10059", kelas: "X" },
  { id: 82, nama: "NANDANA SATRIA NUGRAHA CHANIAGO", nis: "2526.10060", kelas: "X" },
  { id: 83, nama: "RAIHAN", nis: "2526.10061", kelas: "X" },
  { id: 84, nama: "RAMLI", nis: "2526.10062", kelas: "X" },
  { id: 85, nama: "REFI WAHYUDI", nis: "2526.10063", kelas: "X" },
  { id: 86, nama: "SYAEFUL ULUM ARYA SANTANG", nis: "2526.10064", kelas: "X" },
  { id: 87, nama: "ZACKY ZATMICKA RIZQULAH", nis: "2526.10065", kelas: "X" },
];
const statusConfig = {
  Hadir: { color: "#00C896", bg: "#E6FBF5", label: "H" },
  Izin: { color: "#F5A623", bg: "#FEF6E7", label: "I" },
  Sakit: { color: "#4A90E2", bg: "#EBF4FF", label: "S" },
  Alfa: { color: "#E74C3C", bg: "#FDEDEC", label: "A" },
};

const todayStr = () => new Date().toISOString().split("T")[0];

const formatTanggal = (str) =>
  new Date(str + "T00:00:00").toLocaleDateString("id-ID", {
    weekday: "long",
    day: "numeric",
    month: "long",
    year: "numeric",
  });

export default function AbsensiApp() {
  const [tab, setTab] = useState("absensi");
  const [tanggal, setTanggal] = useState(todayStr());
  const [absensi, setAbsensi] = useState({});
  const [history, setHistory] = useState({});
  const [search, setSearch] = useState("");
  const [toast, setToast] = useState(null);

  useEffect(() => {
    const initial = {};

    initialStudents.forEach((siswa) => {
      initial[siswa.id] = "Hadir";
    });

    setAbsensi(initial);

    const saved = localStorage.getItem("historyAbsensi");

    if (saved) {
      setHistory(JSON.parse(saved));
    }
  }, []);

  const showToast = (msg) => {
    setToast(msg);

    setTimeout(() => {
      setToast(null);
    }, 2500);
  };

  const handleStatus = (id, status) => {
    setAbsensi((prev) => ({
      ...prev,
      [id]: status,
    }));
  };

  const handleSimpan = () => {
    const newHistory = {
      ...history,
      [tanggal]: { ...absensi },
    };

    setHistory(newHistory);

    localStorage.setItem(
      "historyAbsensi",
      JSON.stringify(newHistory)
    );

    showToast("✅ Absensi berhasil disimpan!");
  };

  // ================= EXPORT EXCEL =================
  const handleExportExcel = () => {
    const data = initialStudents.map((siswa, index) => ({
      NO: index + 1,
      NIS: siswa.nis,
      NAMA: siswa.nama,
      KELAS: siswa.kelas,
      KETERANGAN: absensi[siswa.id],
    }));

    const worksheet = XLSX.utils.json_to_sheet(data);

    const workbook = XLSX.utils.book_new();

    XLSX.utils.book_append_sheet(
      workbook,
      worksheet,
      "Absensi"
    );

    XLSX.writeFile(
      workbook,
      `Absensi_${tanggal}.xlsx`
    );

    showToast("✅ Export Spreadsheet berhasil!");
  };

  // ================= EXPORT WORD =================
  const handleExportWord = () => {
    let rows = "";

    initialStudents.forEach((siswa, index) => {
      rows += `
        <tr>
          <td>${index + 1}</td>
          <td>${siswa.nis}</td>
          <td>${siswa.nama}</td>
          <td>${siswa.kelas}</td>
          <td>${absensi[siswa.id]}</td>
        </tr>
      `;
    });

    const html = `
      <html>
      <head>
        <meta charset="UTF-8">
        <style>
          body{
            font-family: Arial;
          }

          table{
            border-collapse: collapse;
            width:100%;
          }

          td,th{
            border:1px solid #000;
            padding:8px;
          }

          h2{
            text-align:center;
          }
        </style>
      </head>

      <body>
        <h2>DAFTAR ABSENSI SISWA</h2>
        <p>Tanggal : ${formatTanggal(tanggal)}</p>

        <table>
          <thead>
            <tr>
              <th>No</th>
              <th>NIS</th>
              <th>Nama</th>
              <th>Kelas</th>
              <th>Keterangan</th>
            </tr>
          </thead>

          <tbody>
            ${rows}
          </tbody>
        </table>
      </body>
      </html>
    `;

    const blob = new Blob(
      ["\ufeff", html],
      {
        type: "application/msword",
      }
    );

    const url = URL.createObjectURL(blob);

    const link = document.createElement("a");

    link.href = url;
    link.download = `Absensi_${tanggal}.doc`;

    document.body.appendChild(link);

    link.click();

    document.body.removeChild(link);

    showToast("✅ Export Word berhasil!");
  };

  // ================= PRINT PDF =================
  const handlePrintPDF = () => {
    let rows = "";

    initialStudents.forEach((siswa, index) => {
      rows += `
        <tr>
          <td>${index + 1}</td>
          <td>${siswa.nis}</td>
          <td>${siswa.nama}</td>
          <td>${siswa.kelas}</td>
          <td>${absensi[siswa.id]}</td>
        </tr>
      `;
    });

    const html = `
      <html>
      <head>
        <title>Absensi</title>

        <style>
          body{
            font-family: Arial;
            padding:20px;
          }

          table{
            border-collapse: collapse;
            width:100%;
          }

          td,th{
            border:1px solid #000;
            padding:8px;
          }

          h2{
            text-align:center;
          }

          @media print {
            button{
              display:none;
            }
          }
        </style>
      </head>

      <body>
        <h2>DAFTAR ABSENSI SISWA</h2>

        <p>Tanggal : ${formatTanggal(tanggal)}</p>

        <table>
          <thead>
            <tr>
              <th>No</th>
              <th>NIS</th>
              <th>Nama</th>
              <th>Kelas</th>
              <th>Keterangan</th>
            </tr>
          </thead>

          <tbody>
            ${rows}
          </tbody>
        </table>

        <script>
          window.onload = function(){
            window.print();
          }
        </script>
      </body>
      </html>
    `;

    const win = window.open("", "_blank");

    win.document.write(html);

    win.document.close();

    showToast("✅ Print PDF berhasil!");
  };

  const filteredStudents = initialStudents.filter(
    (siswa) =>
      siswa.nama
        .toLowerCase()
        .includes(search.toLowerCase()) ||
      siswa.nis.includes(search)
  );

  const counts = Object.values(absensi).reduce(
    (acc, val) => {
      acc[val] = (acc[val] || 0) + 1;
      return acc;
    },
    {}
  );

  return (
    <div
      style={{
        minHeight: "100vh",
        background: "#F5F5F5",
        padding: 20,
        fontFamily: "Arial",
      }}
    >
      <div
        style={{
          maxWidth: 950,
          margin: "0 auto",
          background: "white",
          borderRadius: 20,
          padding: 25,
          boxShadow: "0 4px 15px rgba(0,0,0,0.08)",
        }}
      >
        {/* HEADER */}
        <div style={{ marginBottom: 25 }}>
          <h1
            style={{
              fontSize: 32,
              marginBottom: 5,
            }}
          >
            📋 Absensi Siswa
          </h1>

          <p
            style={{
              color: "#666",
              fontSize: 14,
            }}
          >
            SMK BHAKTI INSANI · Kelas X - XI TJKT
          </p>
        </div>

        {/* TAB */}
        <div
          style={{
            display: "flex",
            gap: 10,
            marginBottom: 20,
          }}
        >
          <button
            onClick={() => setTab("absensi")}
            style={{
              padding: "10px 18px",
              borderRadius: 10,
              border: "none",
              cursor: "pointer",
              background:
                tab === "absensi"
                  ? "#111"
                  : "#DDD",
              color:
                tab === "absensi"
                  ? "white"
                  : "#333",
              fontWeight: "bold",
            }}
          >
            ✏️ Input Absensi
          </button>

          <button
            onClick={() => setTab("rekap")}
            style={{
              padding: "10px 18px",
              borderRadius: 10,
              border: "none",
              cursor: "pointer",
              background:
                tab === "rekap"
                  ? "#111"
                  : "#DDD",
              color:
                tab === "rekap"
                  ? "white"
                  : "#333",
              fontWeight: "bold",
            }}
          >
            📊 Rekap
          </button>
        </div>

        {/* ================= TAB ABSENSI ================= */}
        {tab === "absensi" && (
          <>
            {/* FILTER */}
            <div
              style={{
                display: "flex",
                gap: 15,
                marginBottom: 25,
                flexWrap: "wrap",
              }}
            >
              <div>
                <label>Tanggal</label>

                <input
                  type="date"
                  value={tanggal}
                  onChange={(e) =>
                    setTanggal(e.target.value)
                  }
                  style={{
                    display: "block",
                    padding: 10,
                    borderRadius: 10,
                    border: "1px solid #DDD",
                    marginTop: 5,
                  }}
                />
              </div>

              <div style={{ flex: 1 }}>
                <label>Cari Siswa</label>

                <input
                  type="text"
                  placeholder="Nama atau NIS..."
                  value={search}
                  onChange={(e) =>
                    setSearch(e.target.value)
                  }
                  style={{
                    width: "100%",
                    padding: 10,
                    borderRadius: 10,
                    border: "1px solid #DDD",
                    marginTop: 5,
                  }}
                />
              </div>
            </div>

            {/* STATISTIK */}
            <div
              style={{
                display: "grid",
                gridTemplateColumns:
                  "repeat(auto-fit,minmax(120px,1fr))",
                gap: 15,
                marginBottom: 25,
              }}
            >
              {Object.entries(statusConfig).map(
                ([status, cfg]) => (
                  <div
                    key={status}
                    style={{
                      background: cfg.bg,
                      padding: 20,
                      borderRadius: 15,
                      textAlign: "center",
                    }}
                  >
                    <div
                      style={{
                        fontSize: 28,
                        fontWeight: "bold",
                        color: cfg.color,
                      }}
                    >
                      {counts[status] || 0}
                    </div>

                    <div
                      style={{
                        marginTop: 5,
                        color: "#666",
                      }}
                    >
                      {status}
                    </div>
                  </div>
                )
              )}
            </div>

            {/* LIST SISWA */}
            {filteredStudents.map((siswa) => {
              const status =
                absensi[siswa.id] || "Hadir";

              return (
                <div
                  key={siswa.id}
                  style={{
                    background: "white",
                    border: "1px solid #EEE",
                    borderRadius: 15,
                    padding: 15,
                    marginBottom: 12,
                    display: "flex",
                    alignItems: "center",
                    justifyContent: "space-between",
                    flexWrap: "wrap",
                    gap: 10,
                  }}
                >
                  <div>
                    <div
                      style={{
                        fontWeight: "bold",
                        fontSize: 15,
                      }}
                    >
                      {siswa.nama}
                    </div>

                    <div
                      style={{
                        fontSize: 13,
                        color: "#777",
                      }}
                    >
                      {siswa.nis} · Kelas {siswa.kelas}
                    </div>
                  </div>

                  <div
                    style={{
                      display: "flex",
                      gap: 8,
                    }}
                  >
                    {Object.entries(statusConfig).map(
                      ([st, c]) => (
                        <button
                          key={st}
                          onClick={() =>
                            handleStatus(
                              siswa.id,
                              st
                            )
                          }
                          style={{
                            padding:
                              "8px 14px",
                            borderRadius: 10,
                            border:
                              "1px solid #DDD",
                            cursor: "pointer",
                            background:
                              status === st
                                ? c.color
                                : "white",
                            color:
                              status === st
                                ? "white"
                                : "#444",
                            fontWeight: "bold",
                          }}
                        >
                          {c.label}
                        </button>
                      )
                    )}
                  </div>
                </div>
              );
            })}

            {/* BUTTON */}
            <div
              style={{
                display: "flex",
                gap: 10,
                marginTop: 25,
                flexWrap: "wrap",
              }}
            >
              <button
                onClick={handleSimpan}
                style={{
                  background: "#111",
                  color: "white",
                  border: "none",
                  padding: "12px 20px",
                  borderRadius: 12,
                  cursor: "pointer",
                  fontWeight: "bold",
                }}
              >
                💾 Simpan
              </button>

              <button
                onClick={handleExportExcel}
                style={{
                  background: "#0A7CFF",
                  color: "white",
                  border: "none",
                  padding: "12px 20px",
                  borderRadius: 12,
                  cursor: "pointer",
                  fontWeight: "bold",
                }}
              >
                📊 Spreadsheet
              </button>

              <button
                onClick={handleExportWord}
                style={{
                  background: "#16A34A",
                  color: "white",
                  border: "none",
                  padding: "12px 20px",
                  borderRadius: 12,
                  cursor: "pointer",
                  fontWeight: "bold",
                }}
              >
                📝 Word
              </button>

              <button
                onClick={handlePrintPDF}
                style={{
                  background: "#DC2626",
                  color: "white",
                  border: "none",
                  padding: "12px 20px",
                  borderRadius: 12,
                  cursor: "pointer",
                  fontWeight: "bold",
                }}
              >
                📄 Print PDF
              </button>
            </div>
          </>
        )}

        {/* ================= TAB REKAP ================= */}
        {tab === "rekap" && (
          <>
            {Object.keys(history).length === 0 ? (
              <div
                style={{
                  padding: 40,
                  textAlign: "center",
                  color: "#888",
                }}
              >
                Belum ada data rekap absensi
              </div>
            ) : (
              Object.entries(history)
                .reverse()
                .map(([tgl, data]) => {
                  const rekap =
                    Object.values(data).reduce(
                      (acc, val) => {
                        acc[val] =
                          (acc[val] || 0) + 1;

                        return acc;
                      },
                      {}
                    );

                  return (
                    <div
                      key={tgl}
                      style={{
                        border: "1px solid #EEE",
                        borderRadius: 15,
                        padding: 20,
                        marginBottom: 15,
                      }}
                    >
                      <h3
                        style={{
                          marginBottom: 15,
                        }}
                      >
                        📅 {formatTanggal(tgl)}
                      </h3>

                      <div
                        style={{
                          display: "flex",
                          gap: 10,
                          flexWrap: "wrap",
                        }}
                      >
                        {Object.entries(
                          statusConfig
                        ).map(
                          ([status, cfg]) => (
                            <div
                              key={status}
                              style={{
                                background:
                                  cfg.bg,
                                padding:
                                  "10px 16px",
                                borderRadius: 10,
                                color:
                                  cfg.color,
                                fontWeight:
                                  "bold",
                              }}
                            >
                              {status} :{" "}
                              {rekap[
                                status
                              ] || 0}
                            </div>
                          )
                        )}
                      </div>
                    </div>
                  );
                })
            )}
          </>
        )}
      </div>

      {/* TOAST */}
      {toast && (
        <div
          style={{
            position: "fixed",
            bottom: 30,
            left: "50%",
            transform: "translateX(-50%)",
            background: "#111",
            color: "white",
            padding: "12px 22px",
            borderRadius: 12,
          }}
        >
          {toast}
        </div>
      )}
    </div>
  );
}