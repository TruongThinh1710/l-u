const XLSX = require('xlsx');
const fs = require('fs');
const path = require('path');
const readline = require('readline');

// Hàm xóa các tiền tố không mong muốn và loại bỏ các khoảng trống từ đầu chuỗi
function cleanupCellValue(str) {
    // Biểu thức chính quy để tìm và thay thế các tiền tố không mong muốn
    const prefixRegex = /^(A\.|A\. |B\.|B\. |C\.|C\. |D\.|D\. |Câu\s*\d+\s*[\.:])/i;
    // Loại bỏ các khoảng trống từ đầu chuỗi
    const trimmedStr = str.trimStart();
    // Xóa các tiền tố không mong muốn và trả về chuỗi đã được làm sạch
    return trimmedStr.replace(prefixRegex, '');
}

// Tạo interface để đọc dòng lệnh
const rl = readline.createInterface({
    input: process.stdin,
    output: process.stdout
});

// Hỏi người dùng nhập đường dẫn đến file Excel
rl.question('Nhập đường dẫn đến file Excel: ', (filePath) => {
    // Kiểm tra xem file tồn tại không
    if (!fs.existsSync(filePath)) {
        console.log('File không tồn tại.');
        rl.close();
        return;
    }

    // Đọc file Excel gốc
    const workbook = XLSX.readFile(filePath);

    // Lấy tên của sheet đầu tiên
    const sheetName = workbook.SheetNames[0];

    // Lấy sheet
    const sheet = workbook.Sheets[sheetName];

    // Lấy danh sách các ô trong sheet
    const range = XLSX.utils.decode_range(sheet['!ref']);

    // Xóa tiền tố không mong muốn và loại bỏ các khoảng trống từ đầu mỗi chuỗi trong từng ô trên toàn bộ bảng
    for (let row = range.s.r; row <= range.e.r; row++) {
        for (let col = range.s.c; col <= range.e.c; col++) {
            const cellRef = XLSX.utils.encode_cell({ r: row, c: col });
            const cell = sheet[cellRef];
            if (cell && cell.t === 's') {
                const oldValue = cell.v;
                const newValue = cleanupCellValue(oldValue);
                if (oldValue !== newValue) {
                    cell.v = newValue;
                    cell.t = 's'; // Đảm bảo kiểu của ô là string
                }
            }
        }
    }

    // Lưu file đã được chỉnh sửa
    const outputFilePath = path.join(process.cwd(), 'ten_file_moi.xlsx');
    XLSX.writeFile(workbook, outputFilePath);
    console.log(`File đã được chỉnh sửa và lưu tại: ${outputFilePath}`);

    rl.close();
});
