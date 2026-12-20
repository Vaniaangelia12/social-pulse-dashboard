let allData = [];
let selectedPlatform = "ALL";
let selectedSentiment = "ALL";
let searchQuery = "";
let visibleCount = 12;

let pieChartInstance = null;
let barChartInstance = null;
let trendChartInstance = null;

function ambilNilai(row, kandidatKolom) {
  const keys = Object.keys(row);
  for (const kandidat of kandidatKolom) {
    const match = keys.find(k => k.trim().toLowerCase() === kandidat.toLowerCase());
    if (match !== undefined && row[match] !== "") {
      return row[match];
    }
  }
  return "";
}

async function bacaExcel() {
  try {
    const response = await fetch("./Dataset Adopsi_bersih_sentimen.xlsx");
    if (!response.ok) {
      throw new Error("File Excel tidak ditemukan");
    }

    const buffer = await response.arrayBuffer();
    const workbook = XLSX.read(buffer, { type: "array", cellDates: true });
    const sheet = workbook.Sheets["bersih"] || workbook.Sheets[workbook.SheetNames[0]];

    if (!sheet) {
      throw new Error("Sheet bersih tidak ditemukan");
    }

    const rawData = XLSX.utils.sheet_to_json(sheet, { defval: "" });

    allData = rawData.map(row => {
      const sentimenRaw = String(
        ambilNilai(row, ["Sentimen", "sentimen", "label", "sentiment", "hasil_sentimen", "kategori"])
      ).trim().toLowerCase();

      let sentimen = "netral";
      if (sentimenRaw.includes("pos")) sentimen = "positif";
      else if (sentimenRaw.includes("neg")) sentimen = "negatif";

      const platform = String(
        ambilNilai(row, ["Platform", "platform", "sumber", "source", "media"])
      ).trim() || "Lainnya";

      const komentar = String(
        ambilNilai(row, [
          "Komentar", "komentar", "Comment", "comment",
          "Text", "text", "Teks", "teks", "Isi", "isi",
          "Clean_Text", "clean_text", "komentar_bersih", "Ulasan", "ulasan"
        ])
      ).trim();

      const tglRaw = ambilNilai(row, [
        "comment_date", "Tanggal", "tanggal", "Tgl", "tgl", "Date", "date", "Waktu", "waktu",
        "created_at", "Created_At", "timestamp", "Timestamp", "time", "Time"
      ]);

      let tanggal = null;
      if (tglRaw instanceof Date && !isNaN(tglRaw)) {
        tanggal = tglRaw;
      } else if (tglRaw) {
        const parsed = new Date(String(tglRaw).trim());
        if (!isNaN(parsed)) tanggal = parsed;
      }

      return { sentimen, platform, komentar, tanggal };
    });

    isiDropdownPlatform();
    setupEventListeners();
    renderSemua();
  } catch (error) {
    console.error(error);
    alert(error.message);
  }
}

function isiDropdownPlatform() {
  const select = document.getElementById("platformFilter");
  const platforms = [...new Set(allData.map(d => d.platform))].sort();

  platforms.forEach(p => {
    const opt = document.createElement("option");
    opt.value = p;
    opt.textContent = p;
    select.appendChild(opt);
  });
}

function setupEventListeners() {
  document.getElementById("platformFilter").addEventListener("change", (e) => {
    selectedPlatform = e.target.value;
    visibleCount = 12;
    renderSemua();
  });

  document.querySelectorAll("#sentimentTabs .tab").forEach(btn => {
    btn.addEventListener("click", () => {
      document.querySelectorAll("#sentimentTabs .tab").forEach(b => b.classList.remove("active"));
      btn.classList.add("active");
      selectedSentiment = btn.dataset.sentiment;
      visibleCount = 12;
      renderKomentar();
    });
  });

  document.getElementById("searchInput").addEventListener("input", (e) => {
    searchQuery = e.target.value.trim().toLowerCase();
    visibleCount = 12;
    renderKomentar();
  });

  document.getElementById("loadMoreBtn").addEventListener("click", () => {
    visibleCount += 12;
    renderKomentar();
  });
}

function renderSemua() {
  const filteredByPlatform = selectedPlatform === "ALL"
    ? allData
    : allData.filter(d => d.platform === selectedPlatform);

  const total = filteredByPlatform.length;
  const positif = filteredByPlatform.filter(d => d.sentimen === "positif").length;
  const negatif = filteredByPlatform.filter(d => d.sentimen === "negatif").length;
  const netral  = filteredByPlatform.filter(d => d.sentimen === "netral").length;

  const posPct = total ? Math.round((positif / total) * 100) : 0;
  const negPct = total ? Math.round((negatif / total) * 100) : 0;
  const netPct = total ? Math.max(0, 100 - posPct - negPct) : 0;

  document.getElementById("total").textContent = total.toLocaleString("id-ID");
  document.getElementById("total-sub").textContent = selectedPlatform === "ALL"
    ? "Semua platform"
    : `Platform: ${selectedPlatform}`;

  document.getElementById("positif-pct").textContent = `${posPct}%`;
  document.getElementById("positif-count").textContent = `${positif.toLocaleString("id-ID")} komentar`;

  document.getElementById("negatif-pct").textContent = `${negPct}%`;
  document.getElementById("negatif-count").textContent = `${negatif.toLocaleString("id-ID")} komentar`;

  document.getElementById("netral-pct").textContent = `${netPct}%`;
  document.getElementById("netral-count").textContent = `${netral.toLocaleString("id-ID")} komentar`;

  document.getElementById("legend-positif").textContent = `${posPct}%`;
  document.getElementById("legend-negatif").textContent = `${negPct}%`;
  document.getElementById("legend-netral").textContent = `${netPct}%`;

  renderPieChart(positif, negatif, netral);
  renderBarChart(allData);
  renderTrendChart(filteredByPlatform);
  renderKomentar();
}

function renderPieChart(positif, negatif, netral) {
  const ctx = document.getElementById("pieChart").getContext("2d");
  if (pieChartInstance) pieChartInstance.destroy();

  pieChartInstance = new Chart(ctx, {
    type: "doughnut",
    data: {
      labels: ["Positif", "Negatif", "Netral"],
      datasets: [{
        data: [positif, negatif, netral],
        backgroundColor: ["#10b981", "#f43f5e", "#f59e0b"],
        borderColor: "#ffffff",
        borderWidth: 3,
        hoverOffset: 8
      }]
    },
    options: {
      responsive: true,
      maintainAspectRatio: false,
      cutout: "62%",
      plugins: {
        legend: { display: false },
        tooltip: {
          callbacks: {
            label: (ctx) => {
              const total = ctx.dataset.data.reduce((a, b) => a + b, 0);
              const pct = total ? ((ctx.raw / total) * 100).toFixed(1) : 0;
              return ` ${ctx.label}: ${ctx.raw.toLocaleString("id-ID")} (${pct}%)`;
            }
          }
        }
      }
    }
  });
}

function renderBarChart(data) {
  const stats = {};
  data.forEach(d => {
    if (!stats[d.platform]) {
      stats[d.platform] = { positif: 0, negatif: 0, netral: 0 };
    }
    stats[d.platform][d.sentimen]++;
  });

  const labels = Object.keys(stats).sort();
  const posData = labels.map(p => stats[p].positif);
  const negData = labels.map(p => stats[p].negatif);
  const netData = labels.map(p => stats[p].netral);

  const ctx = document.getElementById("barChart").getContext("2d");
  if (barChartInstance) barChartInstance.destroy();

  barChartInstance = new Chart(ctx, {
    type: "bar",
    data: {
      labels,
      datasets: [
        { label: "Positif", data: posData, backgroundColor: "#10b981", borderRadius: 6 },
        { label: "Negatif", data: negData, backgroundColor: "#f43f5e", borderRadius: 6 },
        { label: "Netral",  data: netData, backgroundColor: "#f59e0b", borderRadius: 6 }
      ]
    },
    options: {
      responsive: true,
      maintainAspectRatio: false,
      plugins: {
        legend: {
          position: "bottom",
          labels: { color: "#334155", usePointStyle: true, padding: 16 }
        }
      },
      scales: {
        x: {
          ticks: { color: "#475569" },
          grid: { display: false }
        },
        y: {
          beginAtZero: true,
          ticks: { color: "#64748b" },
          grid: { color: "rgba(15, 23, 42, 0.06)" }
        }
      }
    }
  });
}

function renderTrendChart(data) {
  const ctx = document.getElementById("trendChart").getContext("2d");
  if (trendChartInstance) trendChartInstance.destroy();

  const namaBulan = ["Jan", "Feb", "Mar", "Apr", "Mei", "Jun", "Jul", "Agu", "Sep", "Okt", "Nov", "Des"];
  const bulanan = {};

  data.forEach(d => {
    if (!d.tanggal) return;
    const thn = d.tanggal.getFullYear();
    const bln = String(d.tanggal.getMonth() + 1).padStart(2, "0");
    const key = `${thn}-${bln}`;
    if (!bulanan[key]) {
      bulanan[key] = { total: 0, positif: 0, negatif: 0, netral: 0 };
    }
    bulanan[key].total++;
    bulanan[key][d.sentimen]++;
  });

  const sortedKeys = Object.keys(bulanan).sort().slice(-12);
  const labels = sortedKeys.map(k => {
    const [thn, bln] = k.split("-");
    return `${namaBulan[parseInt(bln, 10) - 1]} ${thn}`;
  });

  const totalData = sortedKeys.map(k => bulanan[k].total);
  const posData   = sortedKeys.map(k => bulanan[k].positif);
  const negData   = sortedKeys.map(k => bulanan[k].negatif);
  const netData   = sortedKeys.map(k => bulanan[k].netral);

  const gradient = ctx.createLinearGradient(0, 0, 0, 260);
  gradient.addColorStop(0, "rgba(37, 99, 235, 0.22)");
  gradient.addColorStop(1, "rgba(37, 99, 235, 0.0)");

  trendChartInstance = new Chart(ctx, {
    type: "line",
    data: {
      labels,
      datasets: [
        {
          label: "Total Komentar",
          data: totalData,
          borderColor: "#2563eb",
          backgroundColor: gradient,
          borderWidth: 3,
          pointRadius: 4,
          pointHoverRadius: 6,
          pointBackgroundColor: "#2563eb",
          pointBorderColor: "#ffffff",
          pointBorderWidth: 2,
          tension: 0.35,
          fill: true
        },
        {
          label: "Positif",
          data: posData,
          borderColor: "#10b981",
          borderWidth: 2,
          pointRadius: 2.5,
          tension: 0.35,
          fill: false
        },
        {
          label: "Negatif",
          data: negData,
          borderColor: "#f43f5e",
          borderWidth: 2,
          pointRadius: 2.5,
          tension: 0.35,
          fill: false
        },
        {
          label: "Netral",
          data: netData,
          borderColor: "#f59e0b",
          borderWidth: 2,
          pointRadius: 2.5,
          tension: 0.35,
          fill: false
        }
      ]
    },
    options: {
      responsive: true,
      maintainAspectRatio: false,
      interaction: { mode: "index", intersect: false },
      plugins: {
        legend: {
          position: "bottom",
          labels: { color: "#334155", usePointStyle: true, padding: 16 }
        },
        tooltip: {
          backgroundColor: "#0f172a",
          titleColor: "#f8fafc",
          bodyColor: "#e2e8f0",
          padding: 10,
          cornerRadius: 8
        }
      },
      scales: {
        x: {
          ticks: { color: "#475569", font: { weight: "500" } },
          grid: { display: false }
        },
        y: {
          beginAtZero: true,
          ticks: { color: "#64748b" },
          grid: { color: "rgba(15, 23, 42, 0.06)" }
        }
      }
    }
  });
}

function renderKomentar() {
  const container = document.getElementById("comments-list");
  const loadMoreBtn = document.getElementById("loadMoreBtn");

  let filtered = allData.filter(d => d.komentar.length > 0);

  if (selectedPlatform !== "ALL") {
    filtered = filtered.filter(d => d.platform === selectedPlatform);
  }
  if (selectedSentiment !== "ALL") {
    filtered = filtered.filter(d => d.sentimen === selectedSentiment);
  }
  if (searchQuery) {
    filtered = filtered.filter(d => d.komentar.toLowerCase().includes(searchQuery));
  }

  container.innerHTML = "";

  if (filtered.length === 0) {
    container.innerHTML = `<div class="empty-state">Tidak ada komentar yang cocok dengan filter ini.</div>`;
    loadMoreBtn.style.display = "none";
    return;
  }

  const slice = filtered.slice(0, visibleCount);
  slice.forEach(item => {
    const card = document.createElement("div");
    card.className = "comment-item";
    card.innerHTML = `
      <div class="comment-top">
        <span class="badge ${item.sentimen}">${item.sentimen}</span>
        <span class="platform-tag">${item.platform}</span>
      </div>
      <p class="comment-text"></p>
    `;
    card.querySelector(".comment-text").textContent = item.komentar;
    container.appendChild(card);
  });

  if (filtered.length > visibleCount) {
    loadMoreBtn.style.display = "inline-block";
    loadMoreBtn.textContent = `Muat Lebih Banyak (${filtered.length - visibleCount} tersisa)`;
  } else {
    loadMoreBtn.style.display = "none";
  }
}

bacaExcel();