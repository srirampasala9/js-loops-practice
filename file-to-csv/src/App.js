import React, { useState } from 'react';

export default function App() {
  const [status, setStatus] = useState("idle");

  const flatten = (obj, prefix = '') => {
    let items = {};
    for (let i in obj) {
      if (i === '__metadata') continue; // Skip SAP metadata
      if (obj[i] !== null && typeof obj[i] === 'object' && !Array.isArray(obj[i])) {
        Object.assign(items, flatten(obj[i], prefix + i + '.'));
      } else {
        items[prefix + i] = obj[i];
      }
    }
    return items;
  };

  const handleFileUpload = (event) => {
    const file = event.target.files[0];
    if (!file) return;

    setStatus("processing");
    const reader = new FileReader();

    reader.onload = (e) => {
      try {
        const json = JSON.parse(e.target.result);
        // Navigate to the data array (handles 'd.results' or plain arrays)
        const rawData = json.d?.results || json.results || (Array.isArray(json) ? json : [json]);
        
        const flatData = rawData.map(item => flatten(item));
        
        // Extract headers
        const headers = Array.from(new Set(flatData.flatMap(Object.keys)));
        
        // Build CSV
        const csvRows = [
          headers.join(','),
          ...flatData.map(row => headers.map(h => {
            const val = row[h] === null || row[h] === undefined ? "" : String(row[h]);
            return `"${val.replace(/"/g, '""')}"`; // Escape quotes
          }).join(','))
        ].join('\n');

        // Create Blob and Trigger Download
        const blob = new Blob([csvRows], { type: 'text/csv' });
        const url = URL.createObjectURL(blob);
        const a = document.createElement('a');
        a.href = url;
        a.download = "data_converted.csv";
        a.click();
        
        setStatus("done");
      } catch (err) {
        console.error(err);
        alert("Failed to convert: " + err.message);
        setStatus("idle");
      }
    };
    reader.readAsText(file);
  };

  return (
    <div style={{ padding: "40px", fontFamily: "sans-serif" }}>
      <h1>SAP OData to CSV</h1>
      {status === "processing" ? <p>Processing...</p> : (
        <input type="file" onChange={handleFileUpload} />
      )}
      {status === "done" && <p style={{ color: "green" }}>Successfully downloaded!</p>}
    </div>
  );
}