Chart.register(ChartDataLabels);
let bookings = JSON.parse(localStorage.getItem('homestayData')) || [];
let slideStartDate = new Date();
let reportMode = 'date';

// 1. QUẢN LÝ MODAL (DỊCH VỤ & HÓA ĐƠN)
function openServiceModal(index) {
    const b = bookings[index];
    const modal = document.getElementById('modal-overlay');
    const content = document.getElementById('modal-content');
    
    // Đảm bảo có object dịch vụ
    if(!b.extraServices) b.extraServices = { food: 0, drink: 0, bike: 0, other: 0 };

    content.innerHTML = `
        <h3>Cập nhật Dịch vụ - ${b.room}</h3>
        <p>Khách: <b>${b.name}</b></p>
        <div class="form-group-modal">
            <label>Tiền phòng (Cố định): ${b.roomPrice.toLocaleString()}đ</label>
            <input type="number" id="srv-food" placeholder="Tiền ăn uống" value="${b.extraServices.food}">
            <input type="number" id="srv-drink" placeholder="Tiền nước uống" value="${b.extraServices.drink}">
            <input type="number" id="srv-bike" placeholder="Thuê xe" value="${b.extraServices.bike}">
            <input type="number" id="srv-other" placeholder="Dịch vụ khác" value="${b.extraServices.other}">
            <button class="btn-save" onclick="saveServices(${index})">Cập Nhật & Tính Tiền</button>
        </div>
    `;
    modal.style.display = 'flex';
}

function saveServices(index) {
    const food = parseFloat(document.getElementById('srv-food').value) || 0;
    const drink = parseFloat(document.getElementById('srv-drink').value) || 0;
    const bike = parseFloat(document.getElementById('srv-bike').value) || 0;
    const other = parseFloat(document.getElementById('srv-other').value) || 0;

    bookings[index].extraServices = { food, drink, bike, other };
    bookings[index].total = bookings[index].roomPrice + food + drink + bike + other;
    
    localStorage.setItem('homestayData', JSON.stringify(bookings));
    closeModal();
    updateReport();
}

function openInvoice(index) {
    const b = bookings[index];
    const s = b.extraServices || { food: 0, drink: 0, bike: 0, other: 0 };
    const content = document.getElementById('modal-content');
    
    content.innerHTML = `
        <div class="invoice-box">
            <h2 style="color:#1a73e8">HÓA ĐƠN THANH TOÁN</h2>
            <hr>
            <p>Khách hàng: <b>${b.name}</b> | Phòng: <b>${b.room}</b></p>
            <p>Thời gian: ${b.in} ➜ ${b.out} (${b.n} đêm)</p>
            <table class="invoice-table">
                <tr><td>Tiền phòng</td><td align="right">${b.roomPrice.toLocaleString()}đ</td></tr>
                <tr><td>Ăn uống</td><td align="right">${s.food.toLocaleString()}đ</td></tr>
                <tr><td>Nước uống</td><td align="right">${s.drink.toLocaleString()}đ</td></tr>
                <tr><td>Thuê xe</td><td align="right">${s.bike.toLocaleString()}đ</td></tr>
                <tr><td>Khác</td><td align="right">${s.other.toLocaleString()}đ</td></tr>
                <tr class="total-row"><td><b>TỔNG CỘNG</b></td><td align="right"><b>${b.total.toLocaleString()}đ</b></td></tr>
            </table>
            <button class="btn-save" style="margin-top:20px" onclick="window.print()">In Hóa Đơn</button>
        </div>
    `;
    document.getElementById('modal-overlay').style.display = 'flex';
}

function closeModal() { document.getElementById('modal-overlay').style.display = 'none'; }

// 2. SỬA LỖI XUẤT EXCEL
function exportExcel() {
    try {
        if (bookings.length === 0) return alert("Không có dữ liệu để xuất!");
        
        // Chuẩn bị dữ liệu sạch cho Excel
        const data = bookings.map(b => ({
            "Phòng": b.room,
            "Tên Khách": b.name,
            "Nguồn": b.source,
            "Check-in": b.in,
            "Check-out": b.out,
            "Số đêm": b.n,
            "Tiền Phòng": b.roomPrice,
            "Dịch Vụ": (b.total - b.roomPrice),
            "Tổng Cộng": b.total
        }));

        const ws = XLSX.utils.json_to_sheet(data);
        const wb = XLSX.utils.book_new();
        XLSX.utils.book_append_sheet(wb, ws, "Dữ Liệu Booking");
        
        // Tên file theo ngày tháng
        const fileName = `Homestay_Report_${new Date().toISOString().slice(0,10)}.xlsx`;
        XLSX.writeFile(wb, fileName);
    } catch (e) {
        console.error(e);
        alert("Lỗi khi tải file Excel. Vui lòng thử lại!");
    }
}

// 3. LOGIC LƯU BOOKING MỚI (Cập nhật cấu trúc object)
document.getElementById('bookingForm').onsubmit = function(e) {
    e.preventDefault();
    const room = document.getElementById('roomNumber').value, cin = document.getElementById('checkIn').value, cout = document.getElementById('checkOut').value;
    if(bookings.some(b => b.room === room && cin < b.out && cout > b.in)) return alert("Phòng đã trùng lịch!");

    const manual = parseFloat(document.getElementById('manualPrice').value) || 0;
    let tRoom = 0, n = 0, d = new Date(cin), end = new Date(cout);
    while(d < end) {
        tRoom += manual > 0 ? manual : (d.getDay() === 6 ? 1500000 : 1200000);
        d.setDate(d.getDate() + 1); n++;
    }

    bookings.push({
        name: document.getElementById('guestName').value,
        source: document.getElementById('guestSource').value,
        room, in: cin, out: cout, n,
        roomPrice: tRoom,
        extraServices: { food: 0, drink: 0, bike: 0, other: 0 },
        total: tRoom // Lúc mới đặt tổng = tiền phòng
    });
    
    localStorage.setItem('homestayData', JSON.stringify(bookings));
    this.reset();
    renderSlideGrid();
    alert("Đã lưu booking!");
};

// 4. HIỂN THỊ BẢNG BÁO CÁO (Thêm nút Dịch vụ & Hóa đơn)
function updateReport() {
    const tbody = document.getElementById('reportTableBody'); tbody.innerHTML = '';
    const dateVal = document.getElementById('reportDate').value;
    const monthVal = document.getElementById('reportMonth').value;
    let totalRev = 0, totalNights = 0;

    bookings.forEach((b, i) => {
        let match = (reportMode === 'month') ? b.in.startsWith(monthVal) : (b.in === dateVal);
        if(match) {
            totalRev += b.total;
            totalNights += b.n;
            tbody.innerHTML += `
                <tr>
                    <td><b>${b.room}</b></td>
                    <td><a href="#" class="guest-link" onclick="openInvoice(${i})">${b.name}</a></td>
                    <td>${b.in} ➜ ${b.out}</td>
                    <td><button class="btn-srv" onclick="openServiceModal(${i})">⚙️ Dịch vụ</button></td>
                    <td><b>${b.total.toLocaleString()}đ</b></td>
                    <td><button onclick="delB(${i})" class="btn-exit">✕</button></td>
                </tr>`;
        }
    });
    document.getElementById('totalR').innerText = totalRev.toLocaleString() + 'đ';
}

// (Các hàm showTab, logout, auth... giữ nguyên từ bản trước)
function showTab(t) {
    document.querySelectorAll('.tab-pane, .nav-btn').forEach(el => el.classList.remove('active'));
    document.getElementById(`tab-${t}`).classList.add('active');
    document.getElementById(`btn-${t}`).classList.add('active');
    if(t === 'input') renderSlideGrid(); else updateReport();
}
function closeModal() { document.getElementById('modal-overlay').style.display = 'none'; }