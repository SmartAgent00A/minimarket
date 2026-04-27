// code.gs - Google Apps Script 백엔드 코드

//━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
// 📌배송 시트만 있는 스프레드시트 파일 ID를 입력해주세요
const DELIVERY_FILE_ID = "";
//━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

// 구글 시트 이름 설정
const SHEET_NAME = '상품';
const DELIVERY_SHEET_NAME = '배송';
const ADMIN_SHEET_NAME = 'admin';

/**
 * 웹앱의 메인 HTML 페이지를 반환
 */
function doGet() {
  return HtmlService.createTemplateFromFile('index')
    .evaluate()
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/**
 * HTML 파일을 include하는 함수
 */
function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

/**
 * 구글 시트에서 제품 데이터를 가져오는 함수
 */
function getProductData() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(SHEET_NAME);
    const data = sheet.getDataRange().getValues();
    
    // 헤더 행 제외하고 데이터 처리
    const products = [];
    
    for (let i = 1; i < data.length; i++) {
      const row = data[i];
      
      // 빈 행 건너뛰기
      if (!row[0]) continue;
      
      // 이미지 URL 처리
      let imageUrl = getImageUrl(sheet, i + 1, row[3]);
      
      // 재고 정보 처리
      const stock = parseInt(row[4]) || 0;  // E열: 총 재고
      const sales = parseInt(row[5]) || 0;  // F열: 판매량
      const remain = parseInt(row[6]) || (stock - sales);  // G열: 남은 재고
      
      products.push({
        id: i,
        name: row[0] || '',
        desc: row[1] || '',
        price: parseFloat(row[2]) || 0,
        thumbnail: imageUrl,
        stock: stock,
        sales: sales,
        remain: Math.max(0, remain), // 음수 방지
        quantity: 0
      });
    }
    
    return {
      success: true,
      data: products
    };
    
  } catch (error) {
    console.error('데이터 가져오기 오류:', error);
    return {
      success: false,
      error: error.toString(),
      data: []
    };
  }
}

/**
 * 이미지 URL을 가져오는 함수
 */
function getImageUrl(sheet, rowIndex, cellValue) {
  try {
    // 1. 셀에 URL이 직접 입력된 경우
    if (cellValue && typeof cellValue === 'string' && cellValue.toLowerCase().startsWith('http')) {
      return cellValue;
    }
    
    // 2. 셀의 값을 가져와서 CellImage 객체인지 확인
    const cell = sheet.getRange(rowIndex, 4); // D열
    const cellImageValue = cell.getValue();
    
    // CellImage 객체인지 확인하고 URL을 가져옵니다
    if (cellImageValue && typeof cellImageValue === 'object' && cellImageValue.getContentUrl) {
      const imageURL = cellImageValue.getContentUrl();
      if (imageURL) {
        return imageURL;
      }
    }
    
    // 3. 기존 방식: 셀에 삽입된 이미지가 있는 경우 (fallback)
    const images = cell.getImages();
    if (images.length > 0) {
      // 이미지 blob을 base64로 변환
      const blob = images[0].getBlob();
      const base64 = Utilities.base64Encode(blob.getBytes());
      const mimeType = blob.getContentType();
      return `data:${mimeType};base64,${base64}`;
    }
    
    // 4. 기본 제품 이미지 반환
    return getDefaultProductImage();
    
  } catch (error) {
    console.log(`이미지 처리 실패 (행 ${rowIndex}):`, error);
    return getDefaultProductImage();
  }
}

/**
 * 기본 제품 이미지 반환 (SVG 형태)
 */
function getDefaultProductImage() {
  const svgImage = `data:image/svg+xml;base64,${Utilities.base64Encode(`
<svg width="200" height="200" xmlns="http://www.w3.org/2000/svg">
  <rect width="200" height="200" fill="#f8f9fa"/>
  <rect x="70" y="70" width="60" height="60" fill="#dee2e6" rx="5"/>
  <circle cx="85" cy="85" r="3" fill="#6c757d"/>
  <path d="M95 85 L115 105 L125 95" stroke="#6c757d" stroke-width="2" fill="none"/>
  <text x="100" y="140" text-anchor="middle" fill="#6c757d" font-family="Arial" font-size="12">제품 이미지</text>
</svg>
  `.trim())}`;
  
  return svgImage;
}

/**
 * admin 시트에서 설정 데이터를 가져오는 함수
 */
function getAdminSettings() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(ADMIN_SHEET_NAME);
    
    if (!sheet) {
      // admin 시트가 없으면 기본값 반환
      return {
        success: true,
        data: {
          welcomeMessage: '신선한 제품을 집에서 편리하게 주문하세요',
          shippingFee: 4000,
          bankAccount: '한국은행 123-456-7890 (예금주: 미니마켓)'
        }
      };
    }
    
    const data = sheet.getDataRange().getValues();
    const settings = {
      welcomeMessage: '신선한 제품을 집에서 편리하게 주문하세요',
      shippingFee: 4000,
      bankAccount: '한국은행 123-456-7890 (예금주: 미니마켓)'
    };
    
    // A열에서 키를 찾아서 B열의 값을 매핑
    for (let i = 0; i < data.length; i++) {
      const key = data[i][0];
      const value = data[i][1];
      
      if (key === '안내 문구' && value) {
        settings.welcomeMessage = convertMarkdownToHtml(value);
      } else if (key === '배송비' && value) {
        settings.shippingFee = parseInt(value) || 4000;
      } else if (key === '입금 계좌' && value) {
        settings.bankAccount = value;
      }
    }
    
    return {
      success: true,
      data: settings
    };
    
  } catch (error) {
    console.error('Admin 설정 가져오기 오류:', error);
    return {
      success: false,
      error: error.toString(),
      data: {
        welcomeMessage: '신선한 제품을 집에서 편리하게 주문하세요',
        shippingFee: 4000,
        bankAccount: '신한은행 110-123-456789 (예금주: 미니마켓)'
      }
    };
  }
}

/**
 * 간단한 마크다운을 HTML로 변환하는 함수
 */
function convertMarkdownToHtml(markdown) {
  if (!markdown) return '';
  
  let html = markdown;
  
  // 굵은 글씨: **텍스트** → <strong>텍스트</strong>
  html = html.replace(/\*\*(.*?)\*\*/g, '<strong>$1</strong>');
  
  // 기울임: *텍스트* → <em>텍스트</em>
  html = html.replace(/\*(.*?)\*/g, '<em>$1</em>');
  
  // 줄바꿈: \n → <br>
  html = html.replace(/\n/g, '<br>');
  
  // 링크: [텍스트](URL) → <a href="URL">텍스트</a>
  html = html.replace(/\[([^\]]+)\]\(([^)]+)\)/g, '<a href="$2" target="_blank">$1</a>');
  
  // 코드: `텍스트` → <code>텍스트</code>
  html = html.replace(/`([^`]+)`/g, '<code>$1</code>');
  
  return html;
}
function getSampleData() {
  return {
    success: true,
    data: [
      {
        id: 1,
        name: '초당옥수수',
        desc: '초당옥수수 특품 10개',
        price: 20000,
        thumbnail: 'data:image/svg+xml;base64,' + Utilities.base64Encode(`
<svg width="200" height="200" xmlns="http://www.w3.org/2000/svg">
  <rect width="200" height="200" fill="#fff8dc"/>
  <ellipse cx="100" cy="100" rx="30" ry="60" fill="#ffd700"/>
  <g stroke="#daa520" stroke-width="2" fill="#ffd700">
    <rect x="85" y="50" width="6" height="8" rx="2"/>
    <rect x="95" y="55" width="6" height="8" rx="2"/>
    <rect x="105" y="52" width="6" height="8" rx="2"/>
    <rect x="115" y="57" width="6" height="8" rx="2"/>
    <rect x="85" y="65" width="6" height="8" rx="2"/>
    <rect x="95" y="70" width="6" height="8" rx="2"/>
    <rect x="105" y="67" width="6" height="8" rx="2"/>
    <rect x="115" y="72" width="6" height="8" rx="2"/>
  </g>
  <text x="100" y="180" text-anchor="middle" fill="#8b4513" font-family="Arial" font-size="12" font-weight="bold">옥수수</text>
</svg>
        `),
        stock: 50,
        sales: 5,
        remain: 45,
        quantity: 0
      },
      {
        id: 2,
        name: '남작복숭아',
        desc: '남작복숭아 1kg',
        price: 25000,
        thumbnail: 'data:image/svg+xml;base64,' + Utilities.base64Encode(`
<svg width="200" height="200" xmlns="http://www.w3.org/2000/svg">
  <rect width="200" height="200" fill="#ffeee6"/>
  <circle cx="100" cy="100" r="40" fill="#ffb347"/>
  <ellipse cx="100" cy="85" rx="15" ry="8" fill="#ff8c69"/>
  <path d="M100 60 Q105 55 110 60" stroke="#228b22" stroke-width="3" fill="none"/>
  <ellipse cx="108" cy="58" rx="3" ry="6" fill="#32cd32"/>
  <text x="100" y="180" text-anchor="middle" fill="#cd853f" font-family="Arial" font-size="12" font-weight="bold">복숭아</text>
</svg>
        `),
        stock: 30,
        sales: 28,
        remain: 2,
        quantity: 0
      },
      {
        id: 3,
        name: '대저짭짤이토마토',
        desc: '대저 짭짤이 토마토 2.5kg',
        price: 35000,
        thumbnail: 'data:image/svg+xml;base64=' + Utilities.base64Encode(`
<svg width="200" height="200" xmlns="http://www.w3.org/2000/svg">
  <rect width="200" height="200" fill="#fff5f5"/>
  <circle cx="100" cy="110" r="35" fill="#ff6347"/>
  <path d="M85 80 Q90 75 95 80 Q100 75 105 80 Q110 75 115 80" stroke="#228b22" stroke-width="3" fill="none"/>
  <circle cx="95" cy="95" r="2" fill="#ff4500"/>
  <circle cx="105" cy="100" r="2" fill="#ff4500"/>
  <circle cx="90" cy="110" r="2" fill="#ff4500"/>
  <circle cx="110" cy="105" r="2" fill="#ff4500"/>
  <text x="100" y="180" text-anchor="middle" fill="#8b0000" font-family="Arial" font-size="12" font-weight="bold">토마토</text>
</svg>
        `),
        stock: 20,
        sales: 20,
        remain: 0,
        quantity: 0
      }
    ]
  };
}

/**
 * 배송 데이터를 구글 시트에 저장하고 재고를 업데이트하는 함수
 */
function saveOrderAndDeliveryToSheet(orderItems, deliveryInfo, shippingFee) {
  try {
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    
    // 고유한 주문 ID 생성 (타임스탬프 + 랜덤 숫자)
    const orderId = `ORDER_${Date.now()}_${Math.floor(Math.random() * 1000)}`;
    const orderTime = new Date();
    
    console.log('주문 처리 시작:', orderId);
    console.log('배송 정보:', deliveryInfo);
    
    // 1. 배송 시트에 배송 데이터 저장
    saveDeliveryData(orderId, orderTime, orderItems, deliveryInfo, shippingFee);
    
    // 2. 재고 업데이트
    updateProductStock(orderItems);
    
    // 3. 이메일이 입력된 경우 주문 내역서 발송
    if (deliveryInfo.email && deliveryInfo.email.trim() !== '') {
      console.log('이메일 발송 시도:', deliveryInfo.email);
      try {
        sendOrderEmail(orderId, orderTime, orderItems, deliveryInfo, shippingFee);
        console.log('이메일 발송 성공');
      } catch (emailError) {
        console.error('이메일 발송 실패:', emailError);
        // 이메일 발송 실패해도 주문은 성공으로 처리
      }
    } else {
      console.log('이메일 주소가 입력되지 않음');
    }
    
    return {
      success: true,
      orderId: orderId,
      message: `주문이 성공적으로 저장되었습니다. (${orderItems.length}개 상품)`
    };
    
  } catch (error) {
    console.error('주문 저장 오류:', error);
    return {
      success: false,
      error: error.toString(),
      message: '주문 저장 중 오류가 발생했습니다.'
    };
  }
}

/**
 * 주문 내역서를 이메일로 발송하는 함수
 */
function sendOrderEmail(orderId, orderTime, orderItems, deliveryInfo, shippingFee) {
  try {
    console.log('이메일 발송 함수 시작');
    
    // admin 시트에서 계좌 정보 가져오기
    let bankAccount = '신한은행 110-123-456789 (예금주: 미니마켓)';
    try {
      const adminSettings = getAdminSettings();
      if (adminSettings.success && adminSettings.data.bankAccount) {
        bankAccount = adminSettings.data.bankAccount;
      }
    } catch (e) {
      console.log('계좌 정보 가져오기 실패, 기본값 사용');
    }
    
    // 이메일 제목
    const subject = `[미니마켓] 주문 확인서 - ${orderId}`;
    
    // 상품 목록 텍스트 생성 (간단한 텍스트 형식)
    const itemsList = orderItems.map(item => {
      const itemTotal = item.quantity * item.price;
      return `• ${item.name} ${item.quantity}개 × ₩${item.price.toLocaleString()} = ₩${itemTotal.toLocaleString()}`;
    }).join('\n');
    
    // 총액 계산
    const subtotal = orderItems.reduce((sum, item) => sum + (item.quantity * item.price), 0);
    const totalAmount = subtotal + shippingFee;
    
    // 이메일 본문 (텍스트 형식)
    const emailBody = `
🛒 미니마켓 주문 확인서

━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

📋 주문 정보
• 주문번호: ${orderId}
• 주문일시: ${orderTime.toLocaleString('ko-KR')}

━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

🛍️ 주문 상품
${itemsList}

━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

💰 결제 정보
• 상품 총액: ₩${subtotal.toLocaleString()}
• 배송비: ₩${shippingFee.toLocaleString()}
• 총 결제금액: ₩${totalAmount.toLocaleString()}

━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

🚚 배송 정보
• 받는사람: ${deliveryInfo.recipientName}
• 전화번호: ${deliveryInfo.phoneNumber}
• 배송주소: ${deliveryInfo.address}

━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

💳 입금 계좌 안내
${bankAccount}

━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

문의사항이 있으시면 답변 부탁드립니다. 
빠른 시일 내에 배송해드리겠습니다.

미니마켓을 이용해주셔서 감사합니다.
    `;
    
    console.log('이메일 내용 준비 완료');
    
    // 이메일 발송 (간단한 텍스트 형식)
    MailApp.sendEmail(
      deliveryInfo.email,
      subject,
      emailBody
    );
    
    console.log(`주문 내역서 이메일 발송 완료: ${deliveryInfo.email}`);
    
  } catch (error) {
    console.error('이메일 발송 오류:', error);
    throw error; // 에러를 다시 던져서 상위에서 처리할 수 있도록 함
  }
}

/**
 * 배송 데이터를 배송 시트에 저장
 */
function saveDeliveryData(orderId, orderTime, orderItems, deliveryInfo, shippingFee = 4000) {
  const spreadsheet = SpreadsheetApp.openById(DELIVERY_FILE_ID);
  
  let deliverySheet = spreadsheet.getSheetByName(DELIVERY_SHEET_NAME);
  
  // 배송 시트가 없으면 생성
  if (!deliverySheet) {
    deliverySheet = spreadsheet.insertSheet(DELIVERY_SHEET_NAME);
    // 헤더 추가 (H열에 email 추가)
    deliverySheet.getRange(1, 1, 1, 8).setValues([
      ['id', '주문 시간', '내역', '입금 금액', '받는사람 이름', '전화번호', '주소', 'email']
    ]);
    // 헤더 스타일링
    const headerRange = deliverySheet.getRange(1, 1, 1, 8);
    headerRange.setFontWeight('bold');
    headerRange.setBackground('#ff9500');
    headerRange.setFontColor('white');
  }
  
  // 상품별 상세 내역 생성
  const itemDetails = orderItems.map(item => {
    const itemTotal = item.quantity * item.price;
    return `${item.name} × ${item.quantity}개 ${itemTotal.toLocaleString()}원`;
  }).join('\n');
  
  // 총 상품 금액 계산
  const subtotal = orderItems.reduce((sum, item) => sum + (item.quantity * item.price), 0);
  const totalAmount = subtotal + shippingFee;
  
  // 주문 내역 텍스트 생성 (상세 버전)
  const detailedOrderSummary = [
    itemDetails,
    `배송비 ${shippingFee.toLocaleString()}원`,
    `총 ${totalAmount.toLocaleString()}원`
  ].join('\n');
  
  // 배송 데이터 준비 (H열에 email 추가)
  const deliveryData = [
    orderId,
    orderTime,
    detailedOrderSummary,
    totalAmount,
    deliveryInfo.recipientName,
    deliveryInfo.phoneNumber,
    deliveryInfo.address,
    deliveryInfo.email || ''
  ];
  
  // 기존 데이터 확인하여 다음 행 번호 구하기
  const lastRow = deliverySheet.getLastRow();
  const nextRow = lastRow + 1;
  
  // 데이터 추가
  deliverySheet.getRange(nextRow, 1, 1, 8).setValues([deliveryData]);
}

/**
 * 주문 후 제품 재고를 업데이트하는 함수
 */
function updateProductStock(orderItems) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(SHEET_NAME);
    const data = sheet.getDataRange().getValues();
    
    // 주문한 상품들의 재고 업데이트
    orderItems.forEach(orderItem => {
      // 제품명으로 해당 행 찾기
      for (let i = 1; i < data.length; i++) {
        if (data[i][0] === orderItem.name) { // A열의 제품명과 비교
          const currentSales = parseInt(data[i][5]) || 0; // F열: 기존 판매량
          const newSales = currentSales + orderItem.quantity; // 새 판매량
          
          const stock = parseInt(data[i][4]) || 0; // E열: 총 재고
          const newRemain = Math.max(0, stock - newSales); // G열: 새 남은 재고
          
          // F열(판매량)과 G열(남은 재고) 업데이트
          sheet.getRange(i + 1, 6).setValue(newSales); // F열
          sheet.getRange(i + 1, 7).setValue(newRemain); // G열
          
          break; // 해당 제품 찾았으므로 반복 중단
        }
      }
    });
    
    console.log('재고 업데이트 완료');
    
  } catch (error) {
    console.error('재고 업데이트 오류:', error);
  }
}
