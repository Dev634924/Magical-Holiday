let excelData = [];

document.getElementById("upload").addEventListener("change", function (e) {
  const reader = new FileReader();

  reader.onload = function (evt) {
    const workbook = XLSX.read(evt.target.result, { type: "binary" });
    const sheet = workbook.Sheets[workbook.SheetNames[0]];
    excelData = XLSX.utils.sheet_to_json(sheet);

    // Display available columns in console for debugging
    if (excelData.length > 0) {
      console.log("Available columns:", Object.keys(excelData[0]));
    }

    displayTable(excelData);
  };

  reader.readAsBinaryString(e.target.files[0]);
});

function processExcel() {
  if (excelData.length === 0) {
    alert("Please upload a file first!");
    return;
  }

  // Use "Official Receipt No." for duplicate detection
  const receiptField = "Official Receipt No.";
  const columns = Object.keys(excelData[0]);
  
  if (!columns.includes(receiptField)) {
    alert(`Error: Column "${receiptField}" not found in the file.`);
    return;
  }

  const seen = new Set();
  const cleaned = [];
  const removedDuplicates = [];

  excelData.forEach((row, index) => {
    const receiptNo = row[receiptField];
    
    // Handle empty receipt numbers - keep them
    if (!receiptNo || receiptNo.toString().trim() === "") {
      cleaned.push(row);
      return;
    }

    // Normalize receipt number (trim whitespace)
    const normalizedReceipt = receiptNo.toString().trim();

    if (!seen.has(normalizedReceipt)) {
      // First occurrence - keep it
      seen.add(normalizedReceipt);
      cleaned.push(row);
    } else {
      // Duplicate found - add to removed list
      removedDuplicates.push({
        ...row,
        _originalIndex: index + 1 // 1-based index for display
      });
    }
  });

  // Update result display
  document.getElementById("result").innerHTML =
    `<strong>Results:</strong><br>
     Original: ${excelData.length} | Cleaned: ${cleaned.length} | Duplicates Removed: ${removedDuplicates.length}<br>
     <strong>Using: ${receiptField}</strong>`;

  // Display cleaned data
  displayTable(cleaned);
  
  // Display removed duplicates if any
  if (removedDuplicates.length > 0) {
    displayRemovedDuplicates(removedDuplicates, receiptField);
  } else {
    // Clear removed duplicates section if no duplicates
    const removedSection = document.getElementById("removed-section");
    if (removedSection) {
      removedSection.innerHTML = "";
    }
  }

  exportExcel(cleaned);
}

function displayTable(data) {
  const table = document.getElementById("table");
  table.innerHTML = "";

  if (data.length === 0) return;

  const header = table.insertRow();
  Object.keys(data[0]).forEach(key => {
    if (key !== "_originalIndex") { // Don't display internal index
      const th = document.createElement("th");
      th.innerText = key;
      header.appendChild(th);
    }
  });

  data.forEach(row => {
    const tr = table.insertRow();
    Object.keys(row).forEach(key => {
      if (key !== "_originalIndex") { // Don't display internal index
        const td = tr.insertCell();
        td.innerText = row[key] ?? "";
      }
    });
  });
}

function displayRemovedDuplicates(removed, receiptField) {
  // Get or create removed duplicates section
  let removedSection = document.getElementById("removed-section");
  if (!removedSection) {
    removedSection = document.createElement("div");
    removedSection.id = "removed-section";
    removedSection.className = "removed-section";
    document.querySelector(".container").appendChild(removedSection);
  }

  removedSection.innerHTML = `
    <h3 style="color: #d32f2f; margin-top: 30px;">Removed Duplicates (${removed.length} entries)</h3>
    <p style="color: #666; font-size: 14px;">These entries were removed because they have duplicate OR Receipt Numbers. The first occurrence was kept.</p>
    <table id="removed-table" style="margin-top: 10px;"></table>
  `;

  const removedTable = document.getElementById("removed-table");
  removedTable.innerHTML = "";

  if (removed.length === 0) return;

  // Create header
  const header = removedTable.insertRow();
  Object.keys(removed[0]).forEach(key => {
    if (key !== "_originalIndex") {
      const th = document.createElement("th");
      th.innerText = key;
      th.style.backgroundColor = "#ffebee";
      header.appendChild(th);
    }
  });

  // Add rows
  removed.forEach(row => {
    const tr = removedTable.insertRow();
    tr.style.backgroundColor = "#fff5f5";
    Object.keys(row).forEach(key => {
      if (key !== "_originalIndex") {
        const td = tr.insertCell();
        td.innerText = row[key] ?? "";
      }
    });
  });
}

function exportExcel(data) {
  const sheet = XLSX.utils.json_to_sheet(data);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, sheet, "Cleaned Data");

  XLSX.writeFile(wb, "Cleaned_Registrations.xlsx");
}

function clearAll() {
  excelData = [];

  document.getElementById("upload").value = "";
  document.getElementById("table").innerHTML = "";
  document.getElementById("result").innerText = "";
  
  // Clear removed duplicates section
  const removedSection = document.getElementById("removed-section");
  if (removedSection) {
    removedSection.innerHTML = "";
  }

  alert("Done! System cleared and ready for next file.");
}

