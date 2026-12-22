
const fileExcel = "data.xlsx";
const namaSheet = "Allowance";

async function bacaExcel() {

    const container = document.getElementById("table-container");

    try {

        container.textContent = "Loading data...";

        // 1. Mengambil file Excel
        const response = await fetch(fileExcel);

        if (!response.ok) {
            throw new Error("File Excel tidak ditemukan!");
        }

        const data = await response.arrayBuffer();

        // 2. Membaca workbook
        const workbook = XLSX.read(data, {
            type: "array"
        });

        // 3. Mengambil worksheet
        const worksheet = workbook.Sheets[namaSheet];

        if (!worksheet) {
            throw new Error("Worksheet tidak ditemukan!");
        }

        // 4. Menentukan nama kolom
        const headers = [
            "Exposure",
            "ECL Rate",
            "ECL Amount"
        ];

        // 5. Membuat tabel
        const table = document.createElement("table");

        const thead = document.createElement("thead");
        const headerRow = document.createElement("tr");

        headers.forEach(header => {

            const th = document.createElement("th");
            th.textContent = header;

            headerRow.appendChild(th);

        });

        thead.appendChild(headerRow);
        table.appendChild(thead);

        // 6. Membaca sel Excel secara langsung
        const tbody = document.createElement("tbody");

        for (let row = 44; row <= 49; row++) {

            const tr = document.createElement("tr");

            for (let col = 17; col <= 19; col++) {

                const cellAddress = XLSX.utils.encode_cell({
                    r: row, c: col
                });

                const cell = worksheet[cellAddress];

                const td = document.createElement("td");

                td.textContent = cell
                    ? cell.w ?? cell.v ?? ""
                    : "";

                tr.appendChild(td);

            }

            tbody.appendChild(tr);

        }

        table.appendChild(tbody);

        // 7. Menampilkan tabel sekaligus
        container.replaceChildren(table);

    }

    catch (error) {

        container.textContent = "Error: " + error.message;

        console.error(error);

    }

}

bacaExcel();
