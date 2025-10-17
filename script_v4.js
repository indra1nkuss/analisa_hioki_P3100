document.addEventListener("DOMContentLoaded", function () {
  const fileInput = document.getElementById("fileInput");
  const reportSection = document.getElementById("reportSection");
  const tableBody = document.querySelector("#reportTable tbody");

  // Output elemen ringkasan
  const waktuUkur = document.getElementById("waktu_ukur");
  const avgVoltage = document.getElementById("avg_voltage");
  const avgCurrent = document.getElementById("avg_current");
  const avgPower = document.getElementById("avg_power");
  const totalKwh = document.getElementById("total_kwh");
  const analKwhHour = document.getElementById("anal_kwh_hour");
  const analKwhDay = document.getElementById("anal_kwh_day");
  const analKwhMonth = document.getElementById("anal_kwh_month");

  // Tambahan: 3 elemen ringkasan baru
  const avgPF = document.getElementById("avg_pf");
  const avgUunb = document.getElementById("avg_uunb");
  const avgTHD = document.getElementById("avg_thd");

  let parsedData = [];

  fileInput.addEventListener("change", function (e) {
    const file = e.target.files[0];
    if (!file) return;

    const reader = new FileReader();
    const name = file.name.toLowerCase();

    if (name.endsWith(".csv")) {
      reader.onload = (evt) => parseCSV(evt.target.result);
      reader.readAsText(file);
    } else if (name.endsWith(".xlsx") || name.endsWith(".xls")) {
      reader.onload = (evt) => {
        const data = new Uint8Array(evt.target.result);
        const workbook = XLSX.read(data, { type: "array" });
        const sheet = workbook.Sheets[workbook.SheetNames[0]];
        const json = XLSX.utils.sheet_to_json(sheet, { defval: "" });
        parseExcel(json);
      };
      reader.readAsArrayBuffer(file);
    } else {
      alert("Gunakan file CSV/XLSX dari alat Hioki PQ3100.");
    }
  });

  // === PARSER CSV ===
  function parseCSV(text) {
    const rows = text.split(/\r?\n/).filter(r => r.trim() !== "");
    const headers = rows[0].split(",");
    const idx = {
      Date: headers.indexOf("Date"),
      Time: headers.indexOf("Time"),
      U: headers.indexOf("U12_rms_AVG"),
      I: headers.indexOf("I1_rms_AVG"),
      P: headers.indexOf("P_sum_AVG"),
      F: headers.indexOf("Freq_AVG"),
      WP: headers.indexOf("WP+"),
      PF: headers.indexOf("PF_sum_AVG"),
      UUNB: headers.indexOf("Uunb_AVG"),
      THD: headers.indexOf("U12_thd-f_AVG"),
    };

    parsedData = rows.slice(1).map(r => {
      const c = r.split(",");
      return {
        Date: c[idx.Date],
        Time: c[idx.Time],
        U12_rms_AVG: parseFloat(c[idx.U]) || 0,
        I1_rms_AVG: parseFloat(c[idx.I]) || 0,
        P_sum_AVG: parseFloat(c[idx.P]) || 0,
        Freq_AVG: parseFloat(c[idx.F]) || 0,
        PF_sum_AVG: parseFloat(c[idx.PF]) || 0,
        Uunb_AVG: parseFloat(c[idx.UUNB]) || 0,
        U12_thd_f_AVG: parseFloat(c[idx.THD]) || 0,
        WP: parseFloat(c[idx.WP]) || 0
      };
    });
    displayData();
  }

  // === PARSER EXCEL ===
  function parseExcel(json) {
    parsedData = json.map(row => ({
      Date: row["Date"] || "",
      Time: row["Time"] || "",
      U12_rms_AVG: parseFloat(row["U12_rms_AVG"]) || 0,
      I1_rms_AVG: parseFloat(row["I1_rms_AVG"]) || 0,
      P_sum_AVG: parseFloat(row["P_sum_AVG"]) || 0,
      Freq_AVG: parseFloat(row["Freq_AVG"]) || 0,
      PF_sum_AVG: parseFloat(row["PF_sum_AVG"]) || 0,
      Uunb_AVG: parseFloat(row["Uunb_AVG"]) || 0,
      U12_thd_f_AVG: parseFloat(row["U12_thd-f_AVG"]) || 0,
      WP: parseFloat(row["WP+"]) || 0
    }));
    displayData();
  }

  // === TAMPILKAN DATA DI TABEL ===
  function displayData() {
    tableBody.innerHTML = "";
    parsedData.forEach(d => {
      const tr = document.createElement("tr");
      tr.innerHTML = `
        <td>${d.Date}</td>
        <td>${d.Time}</td>
        <td>${d.Freq_AVG.toFixed(2)}</td>
        <td>${d.U12_rms_AVG.toFixed(2)}</td>
        <td>${d.I1_rms_AVG.toFixed(2)}</td>
        <td>${d.P_sum_AVG.toFixed(2)}</td>
        <td>${d.PF_sum_AVG.toFixed(3)}</td>
        <td>${d.Uunb_AVG.toFixed(3)}</td>
        <td>${d.U12_thd_f_AVG.toFixed(3)}</td>
        <td>${d.WP.toFixed(2)}</td>
        <td>${(d.WP / 1000).toFixed(3)}</td>
      `;
      tableBody.appendChild(tr);
    });
    reportSection.style.display = "block";
    calculateSummary();
    drawChart();
  }

  // === HITUNG RATA-RATA & ANALISIS ===
  function calculateSummary() {
    if (!parsedData || parsedData.length < 2) return;
    const toNum = (v) => parseFloat(String(v).replace(",", ".").trim()) || 0;

    const whAwal = toNum(parsedData[0].WP);
    const whAkhir = toNum(parsedData[parsedData.length - 1].WP);

    const start = new Date(`${parsedData[0].Date} ${parsedData[0].Time}`);
    const end = new Date(`${parsedData[parsedData.length - 1].Date} ${parsedData[parsedData.length - 1].Time}`);
    const durasiJam = (end - start) / (1000 * 60 * 60);
    if (durasiJam <= 0) return;

    const totalKwhVal = Math.abs(whAkhir - whAwal) / 1000;
    const kwhPerJam = totalKwhVal / durasiJam;
    const kwhPerHari = kwhPerJam * 8;
    const kwhPerBulan = kwhPerHari * 22;

    const avg = (key) => {
      const vals = parsedData.map(d => toNum(d[key])).filter(v => isFinite(v));
      return vals.length ? vals.reduce((s, v) => s + v, 0) / vals.length : 0;
    };

    avgVoltage.textContent = avg("U12_rms_AVG").toFixed(2);
    avgCurrent.textContent = avg("I1_rms_AVG").toFixed(2);
    avgPower.textContent = avg("P_sum_AVG").toFixed(2);
    waktuUkur.textContent = durasiJam.toFixed(2);
    totalKwh.textContent = totalKwhVal.toFixed(3);
    analKwhHour.textContent = kwhPerJam.toFixed(3);
    analKwhDay.textContent = kwhPerHari.toFixed(3);
    analKwhMonth.textContent = kwhPerBulan.toFixed(3);

    // Tambahan: PF, Uunb, THD
    avgPF.textContent = avg("PF_sum_AVG").toFixed(3);
    avgUunb.textContent = avg("Uunb_AVG").toFixed(3);
    avgTHD.textContent = avg("U12_thd_f_AVG").toFixed(3);
  }

  // === GRAFIK ENERGI & ARUS ===
  function drawChart() {
    const ctx = document.getElementById("energyChart").getContext("2d");
    const labels = parsedData.map(d => d.Time);
    const current = parsedData.map(d => d.I1_rms_AVG);
    const energy = parsedData.map(d => d.WP / 1000);

    new Chart(ctx, {
      type: "line",
      data: {
        labels,
        datasets: [
          {
            label: "Arus (A)",
            data: current,
            borderColor: "#388e3c",
            backgroundColor: "rgba(56,142,60,0.1)",
            yAxisID: "yA",
          },
          {
            label: "Energi (kWh)",
            data: energy,
            borderColor: "#0288d1",
            backgroundColor: "rgba(2,136,209,0.1)",
            yAxisID: "yB",
          },
        ],
      },
      options: {
        responsive: true,
        scales: {
          yA: { type: "linear", position: "left", title: { display: true, text: "Arus (A)" } },
          yB: { type: "linear", position: "right", title: { display: true, text: "Energi (kWh)" } },
        },
        plugins: {
          legend: { position: "bottom" },
          title: { display: false },
        },
      },
    });
  }
});
