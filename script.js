// Khởi tạo mảng chứa sản phẩm trong giỏ hàng
let cart = [];

// 1. Đóng/Mở Giỏ Hàng Sidebar
function toggleCart() {
    document.getElementById('cart-sidebar').classList.toggle('open');
    document.getElementById('cart-overlay').classList.toggle('show');
}

// 2. Thêm Sản Phẩm Vào Giỏ Hàng
function addToCart(id, name, price) {
    const existingItem = cart.find(item => item.id === id);
    if (existingItem) {
        existingItem.quantity += 1;
    } else {
        cart.push({ id: id, name: name, price: price, quantity: 1 });
    }
    updateCartUI();
}

// 3. Thay đổi số lượng sản phẩm
function changeQuantity(id, delta) {
    const item = cart.find(item => item.id === id);
    if (item) {
        item.quantity += delta;
        if (item.quantity <= 0) {
            removeFromCart(id);
            return;
        }
    }
    updateCartUI();
}

// 4. Xóa sản phẩm khỏi giỏ hàng
function removeFromCart(id) {
    cart = cart.filter(item => item.id !== id);
    updateCartUI();
}

// 5. Cập nhật giao diện giỏ hàng
function updateCartUI() {
    const cartItemsContent = document.getElementById('cart-items-content');
    const cartCount = document.getElementById('cart-count');
    const totalPriceDisplay = document.getElementById('total-price-display');
    
    let totalItems = 0;
    let totalPrice = 0;
    
    cartItemsContent.innerHTML = '';
    
    if (cart.length === 0) {
        cartItemsContent.innerHTML = '<p style="text-align:center; color:#999; margin-top:20px;">Giỏ hàng trống.</p>';
    } else {
        cart.forEach(item => {
            totalItems += item.quantity;
            totalPrice += (item.price * item.quantity);
            
            cartItemsContent.innerHTML += `
                <div class="cart-item">
                    <div class="cart-item-info">
                        <h4>${item.name}</h4>
                        <p>${(item.price * item.quantity).toLocaleString('vi-VN')}đ</p>
                        <div class="item-unit-price">${item.price.toLocaleString('vi-VN')}đ x ${item.quantity}</div>
                    </div>
                    <div class="cart-item-qty">
                        <button onclick="changeQuantity('${item.id}', -1)">-</button>
                        <span>${item.quantity}</span>
                        <button onclick="changeQuantity('${item.id}', 1)">+</button>
                        <button class="remove-item" onclick="removeFromCart('${item.id}')">Xóa</button>
                    </div>
                </div>
            `;
        });
    }
    
    cartCount.innerText = totalItems;
    totalPriceDisplay.innerText = totalPrice.toLocaleString('vi-VN') + 'đ';
}

// 6. Xuất hóa đơn ra file Excel
function exportCartToExcel() {
    if (cart.length === 0) {
        alert("Giỏ hàng của bạn đang trống, không thể xuất hóa đơn!");
        return;
    }
    
    const ExcelRows = [];
    
    ExcelRows.push(["LUXURY FASHION BOUTIQUE"]);
    ExcelRows.push(["Đại lộ Bình Dương, TP. Thủ Dầu Một, Bình Dương"]);
    ExcelRows.push(["HÓA ĐƠN CHI TIẾT GIỎ HÀNG"]);
    ExcelRows.push(["Ngày xuất tệp:", new Date().toLocaleString('vi-VN')]);
    ExcelRows.push([]); 
    
    ExcelRows.push(["STT", "Mã SP", "Tên Sản Phẩm", "Đơn Giá (VND)", "Số Lượng", "Thành Tiền (VND)"]);
    
    const startRow = 7; 
    const endRow = startRow + cart.length - 1;
    
    cart.forEach((item, index) => {
        const currentRow = startRow + index;
        const subTotalFormula = { f: `D${currentRow}*E${currentRow}` };
        
        ExcelRows.push([
            index + 1, 
            item.id, 
            item.name, 
            item.price, 
            item.quantity, 
            subTotalFormula
        ]);
    });
    
    ExcelRows.push([]); 
    
    const totalFormula = { f: `SUM(F${startRow}:F${endRow})` };
    ExcelRows.push(["", "", "", "", "TỔNG TIỀN HÓA ĐƠN:", totalFormula]);
    
    const wb = XLSX.utils.book_new();
    const ws = XLSX.utils.aoa_to_sheet(ExcelRows);
    
    ws['!cols'] = [
        { wch: 6 },  
        { wch: 12 }, 
        { wch: 30 }, 
        { wch: 15 }, 
        { wch: 10 }, 
        { wch: 18 }  
    ];
    
    XLSX.utils.book_append_sheet(wb, ws, "Hoa_Don_Luxury");
    XLSX.writeFile(wb, "Hoa_Don_Luxury_Fashion_2026.xlsx");
}