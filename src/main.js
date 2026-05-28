import { invoke } from "@tauri-apps/api/tauri";
import { open } from "@tauri-apps/api/dialog";

const consoleEl = document.getElementById("status-console");

function logMessage(msg) {
  const p = document.createElement("p");
  p.textContent = `> ${msg}`;
  consoleEl.appendChild(p);
  consoleEl.scrollTop = consoleEl.scrollHeight;
}

function logBusyMessage(msg) {
  const p = document.createElement("p");
  let count = 1;
  p.textContent = `> ${msg}.`;
  consoleEl.appendChild(p);
  consoleEl.scrollTop = consoleEl.scrollHeight;
  
  const interval = setInterval(() => {
    count = (count % 3) + 1;
    p.textContent = `> ${msg}${'.'.repeat(count)}`;
  }, 500);
  
  return () => {
    clearInterval(interval);
    p.textContent = `> ${msg}...`;
  };
}

let tsFilePath = "";
let csFilePath = "";

document.getElementById("btn-populate").addEventListener("click", async () => {
  try {
    const selectedPath = await open({
      multiple: false,
      filters: [{ name: "Excel Files", extensions: ["xlsx", "xls"] }]
    });
    
    if (selectedPath) {
      logMessage(`Selected file: ${selectedPath}`);
      const stopBusy = logBusyMessage("Processing Sidewinder data");
      try {
        const response = await invoke("populate_technical_summary", { filePath: selectedPath });
        stopBusy();
        logMessage(response);
        
        const match = response.match(/at (.*)$/);
        if (match) {
          tsFilePath = match[1];
          document.getElementById("btn-open-ts").removeAttribute("disabled");
          
          // Enable document generation buttons
          const docBtns = ["btn-conveyor-sheets", "btn-vendor-docs", "btn-drafting", "btn-create-pulley-models"];
          docBtns.forEach(id => {
            const btn = document.getElementById(id);
            btn.removeAttribute("disabled");
            btn.removeAttribute("title");
          });
        }
      } catch (error) {
        stopBusy();
        throw error;
      }
    } else {
      logMessage("Operation cancelled.");
    }
  } catch (error) {
    logMessage(`Error: ${error}`);
  }
});

document.getElementById("btn-open-ts").addEventListener("click", async () => {
  if (tsFilePath) {
    try {
      await invoke("open_file", { path: tsFilePath });
    } catch (error) {
      logMessage(`Error opening file: ${error}`);
    }
  }
});

document.getElementById("btn-conveyor-sheets").addEventListener("click", async () => {
  const stopBusy = logBusyMessage("Generating Conveyor Summary Sheets");
  try {
    const response = await invoke("create_conveyor_sheets");
    stopBusy();
    logMessage(response);
    
    const match = response.match(/at (.*)$/);
    if (match) {
      csFilePath = match[1];
      document.getElementById("btn-open-cs").removeAttribute("disabled");
    }
  } catch (error) {
    stopBusy();
    if (String(error).includes("cannot access the file")) {
      logMessage("Error creating summary sheets. Please close the summary sheets file and try again.");
    } else {
      logMessage(`Error: ${error}`);
    }
  }
});

document.getElementById("btn-open-cs").addEventListener("click", async () => {
  if (csFilePath) {
    try {
      await invoke("open_file", { path: csFilePath });
    } catch (error) {
      logMessage(`Error opening file: ${error}`);
    }
  }
});

document.getElementById("btn-vendor-docs").addEventListener("click", async () => {
  const stopBusy = logBusyMessage("Generating Vendor Documents");
  try {
    const response = await invoke("create_vendor_docs");
    stopBusy();
    logMessage(response);
  } catch (error) {
    stopBusy();
    logMessage(`Error: ${error}`);
  }
});

document.getElementById("btn-drafting").addEventListener("click", async () => {
  const stopBusy = logBusyMessage("Generating Drafting Tables");
  try {
    const response = await invoke("generate_drafting_tables");
    stopBusy();
    logMessage(response);
  } catch (error) {
    stopBusy();
    logMessage(`Error: ${error}`);
  }
});

// --- Model Generation ---
document.getElementById("btn-create-pulley-models").addEventListener("click", async () => {
  try {
    // Ask user to select the Inventor template file location
    const selectedPath = await open({
      multiple: false,
      filters: [
        { name: "Inventor Files", extensions: ["ipt", "iam"] },
        { name: "All Files", extensions: ["*"] }
      ],
      title: "Select Inventor Template File (.ipt or .iam)"
    });
    if (selectedPath) {
      logMessage(`Selected Inventor file: ${selectedPath}`);
      const stopBusy = logBusyMessage("Testing Inventor COM API connection");
      try {
        const response = await invoke("test_inventor_connection", { inventorFilePath: selectedPath });
        stopBusy();
        logMessage(response);
      } catch (error) {
        stopBusy();
        logMessage(`Error: ${error}`);
      }
    } else {
      logMessage("Operation cancelled.");
    }
  } catch (error) {
    logMessage(`Error: ${error}`);
  }
});

document.getElementById("btn-clear-all").addEventListener("click", async () => {
  if (confirm("Are you sure you want to clear all data? This cannot be undone.")) {
    const stopBusy = logBusyMessage("Clearing all data");
    try {
      const response = await invoke("clear_all_data");
      stopBusy();
      logMessage(response);
      
      // Reset UI state
      tsFilePath = "";
      csFilePath = "";
      document.getElementById("btn-open-ts").setAttribute("disabled", "true");
      document.getElementById("btn-open-cs").setAttribute("disabled", "true");
      document.getElementById("btn-open-vd").setAttribute("disabled", "true");
      document.getElementById("btn-open-dt").setAttribute("disabled", "true");
      
      const docBtns = ["btn-conveyor-sheets", "btn-vendor-docs", "btn-drafting", "btn-create-pulley-models"];
      docBtns.forEach(id => {
        const btn = document.getElementById(id);
        btn.setAttribute("disabled", "true");
        btn.setAttribute("title", "To enable, populate technical summary first");
      });
    } catch (error) {
      stopBusy();
      logMessage(`Error: ${error}`);
    }
  }
});

document.getElementById("btn-clear-console").addEventListener("click", () => {
  consoleEl.innerHTML = "<p>Ready...</p>";
});

document.getElementById("btn-copy-console").addEventListener("click", async () => {
  try {
    const textToCopy = consoleEl.innerText;
    await navigator.clipboard.writeText(textToCopy);
    
    const btn = document.getElementById("btn-copy-console");
    const originalHTML = btn.innerHTML;
    btn.innerHTML = '<svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><polyline points="20 6 9 17 4 12"></polyline></svg> Copied!';
    setTimeout(() => {
      btn.innerHTML = originalHTML;
    }, 2000);
  } catch (err) {
    logMessage(`Failed to copy: ${err}`);
  }
});

document.getElementById("btn-clear-diagrams").addEventListener("click", async () => {
  if (confirm("Are you sure you want to clear all diagrams?")) {
    const stopBusy = logBusyMessage("Clearing diagrams");
    try {
      const response = await invoke("clear_diagrams");
      stopBusy();
      logMessage(response);
    } catch (error) {
      stopBusy();
      logMessage(`Error: ${error}`);
    }
  }
});

document.getElementById("btn-import-template").addEventListener("click", async () => {
  try {
    const selectedPath = await open({
      multiple: false,
      filters: [{ name: "Excel Files", extensions: ["xlsx"] }]
    });
    
    if (selectedPath) {
      const stopBusy = logBusyMessage("Importing template");
      try {
        const response = await invoke("update_template", { newTemplatePath: selectedPath });
        stopBusy();
        logMessage(response);
      } catch (error) {
        stopBusy();
        logMessage(`Error: ${error}`);
      }
    }
  } catch (error) {
    logMessage(`Error: ${error}`);
  }
});

document.getElementById("btn-export-template").addEventListener("click", async () => {
  const stopBusy = logBusyMessage("Exporting template");
  try {
    const response = await invoke("export_template");
    stopBusy();
    logMessage(response);
  } catch (error) {
    stopBusy();
    logMessage(`Error: ${error}`);
  }
});

document.getElementById("btn-use-default").addEventListener("click", async () => {
  if (confirm("Are you sure you want to revert to the default template? This will overwrite your current template.")) {
    const stopBusy = logBusyMessage("Restoring default template");
    try {
      const response = await invoke("restore_default_template");
      stopBusy();
      logMessage(response);
    } catch (error) {
      stopBusy();
      logMessage(`Error: ${error}`);
    }
  }
});

// Template Viewer Modal Logic
const templateModal = document.getElementById("template-modal");
const spanClose = document.getElementsByClassName("close")[0];

if (spanClose) {
  spanClose.onclick = function() {
    templateModal.style.display = "none";
  }
}

window.onclick = function(event) {
  if (event.target == templateModal) {
    templateModal.style.display = "none";
  }
}

document.getElementById("btn-view-template").addEventListener("click", async () => {
  const stopBusy = logBusyMessage("Loading template data");
  try {
    const jsonStr = await invoke("get_template_data");
    const data = JSON.parse(jsonStr);
    stopBusy();
    logMessage("Template viewer opened.");
    
    const tabsDiv = document.getElementById("template-tabs");
    const containerDiv = document.getElementById("template-table-container");
    tabsDiv.innerHTML = "";
    containerDiv.innerHTML = "";

    data.forEach((sheet, index) => {
      const btn = document.createElement("button");
      btn.className = "tab-button" + (index === 0 ? " active" : "");
      btn.textContent = sheet.name;
      
      const table = document.createElement("table");
      table.className = "template-table";
      table.style.display = index === 0 ? "table" : "none";
      
      sheet.rows.forEach((row, rowIndex) => {
        const tr = document.createElement("tr");
        
        // Determine if this is a heading row by checking if Column B (index 1) is empty
        const colBText = row.length > 1 ? row[1].trim() : "";
        const isHeadingRow = colBText === "";

        row.forEach((cell, colIndex) => {
          const td = document.createElement("td");
          
          // Column D is index 3. Starting from Row 12 is rowIndex >= 11.
          if (colIndex === 3 && rowIndex >= 11 && !isHeadingRow) {
            td.classList.add("input-cell");
          }

          const div = document.createElement("div");
          div.className = "template-cell";
          div.textContent = cell;
          div.title = cell; // Show full text on hover
          td.appendChild(div);
          
          tr.appendChild(td);
        });
        table.appendChild(tr);
      });
      
      btn.onclick = () => {
        document.querySelectorAll(".tab-button").forEach(b => b.classList.remove("active"));
        document.querySelectorAll(".template-table").forEach(t => t.style.display = "none");
        btn.classList.add("active");
        table.style.display = "table";
      };
      
      tabsDiv.appendChild(btn);
      containerDiv.appendChild(table);
    });
    
    templateModal.style.display = "block";
  } catch (error) {
    stopBusy();
    logMessage(`Error loading template: ${error}`);
  }
});

// Initialize the ready state on load
if (typeof setReadyState === 'function') {
  setReadyState();
}
