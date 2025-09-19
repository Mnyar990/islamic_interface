// Script to handle form submission and update the Excel file
document.addEventListener('DOMContentLoaded', () => {
  const form = document.getElementById('dataForm');

  form.addEventListener('submit', async (event) => {
    event.preventDefault();
    const formData = new FormData(form);

    // Construct the row in the same order as the worksheet
    const row = [
      '', // placeholder for serial number column
      formData.get('name') || '',
      formData.get('national') || '',
      formData.get('directorate') || '',
      formData.get('division') || '',
      formData.get('office') || '',
      formData.get('jobStatus') || '',
      formData.get('mosque') || '',
      formData.get('city') || '',
      formData.get('location') || '',
      formData.get('sponsorship') || '',
      formData.get('jobTitle') || '',
      formData.get('certificate') || '',
      formData.get('category') || '',
      formData.get('quranMemorized') || '',
      formData.get('salaryDollar') || '',
      formData.get('salarySyrian') || '',
      formData.get('accountNumber') || ''
    ];

    try {
      // Load the existing workbook
      const response = await fetch('workers_unprotected.xlsx');
      const arrayBuffer = await response.arrayBuffer();
      const workbook = XLSX.read(arrayBuffer, { type: 'array' });

      // Find the sheet that contains the workers statistics
      const targetName = workbook.SheetNames.find((n) => /العاملين/.test(n)) || workbook.SheetNames[0];
      const sheet = workbook.Sheets[targetName];

      // Convert sheet to array of arrays and append the new row
      const data = XLSX.utils.sheet_to_json(sheet, { header: 1 });
      data.push(row);

      // Replace the sheet with the updated data
      const newSheet = XLSX.utils.aoa_to_sheet(data);
      workbook.Sheets[targetName] = newSheet;

      // Write the workbook back to a file and trigger download
      const wbout = XLSX.write(workbook, { bookType: 'xlsx', type: 'array' });
      const blob = new Blob([wbout], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
      const url = URL.createObjectURL(blob);
      const link = document.createElement('a');
      link.href = url;
      link.download = 'workers_updated.xlsx';
      document.body.appendChild(link);
      link.click();
      document.body.removeChild(link);
      URL.revokeObjectURL(url);

      alert('تم تحميل نسخة محدثة من الملف. يمكنك استبدال النسخة القديمة بهذه النسخة على GitHub.');
    } catch (error) {
      console.error('Error updating workbook:', error);
      alert('حدث خطأ أثناء تحديث الملف. الرجاء التحقق من توفر الملف workers_unprotected.xlsx إلى جانب هذه الواجهة.');
    }
  });
});