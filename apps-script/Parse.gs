/**
 * 알림 해석: 알림 글에서 종류 · 금액 · 가게 · 카드/통장 이름 · 상품 이름을 뽑음
 *
 * 종류(kind)
 *   card   카드 승인(결제)
 *   cancel 카드 승인 취소
 *   out    통장에서 나감(출금 · 이체 · 자동이체)
 *   in     통장에 들어옴(입금)
 *   shop   쇼핑 · 간편결제 앱 알림(상품 이름을 얻는 데 씀)
 *   ''     모름(가계부 앱에서 직접 넣기)
 *
 * 일반적인 모양을 기준으로 만들었어요.
 * ★ 표시가 있는 곳은 선생님 휴대폰 알림 견본(가린 것)을 받아 맞출 자리입니다.
 */

// ★ 앱 종류 알아보기: 앱 패키지 이름에 이 말이 있으면 그 종류로 봄
// (MacroDroid가 패키지 이름 대신 앱 이름을 보내도 알아보게 한글 이름도 넣음)
var APP_HINT = [
  [/card|kbpay|appcard|smartpay|mpocket|카드|KB Pay|SOL페이|페이북/i, 'card'],
  [/bank|banking|kbstar|sbanking|wooribank|hanapush|ionebank|kakaobank|kbank|newsmhrt|toss|은행|뱅크|뱅킹|WON|원큐|토스|새마을|신협|우체국/i, 'bank'],
  [/coupang|naverfin|nhn\.android\.search|naver|11st|gmarket|auction|ssg|kurly|musinsa|baemin|yogiyo|kakaopay|payco|쿠팡|네이버|11번가|G마켓|옥션|SSG|컬리|무신사|배달의민족|요기요|카카오페이|페이코/i, 'shop']
];

function parseNoti(app, title, text) {
  var all = (String(title || '') + '\n' + String(text || '')).replace(/ /g, ' ');
  var one = all.replace(/\s+/g, ' ');
  var hint = '';
  for (var i = 0; i < APP_HINT.length; i++) if (APP_HINT[i][0].test(app || '')) { hint = APP_HINT[i][1]; break; }

  var amount = pickAmount_(one);
  var kind = '';
  if (/취소/.test(one) && /(승인|결제|카드|사용)/.test(one)) kind = 'cancel';
  else if (/입금/.test(one) && !/출금/.test(one)) kind = 'in';
  else if (/(출금|이체|송금|자동이체|납부|인출)/.test(one) && hint !== 'card') kind = 'out';
  else if (/(승인|일시불|할부|사용)/.test(one) && (hint === 'card' || /카드/.test(one))) kind = 'card';
  else if (hint === 'shop' && /(결제|주문|구매)/.test(one)) kind = 'shop';
  else if (/(결제|승인)/.test(one) && /카드/.test(one)) kind = 'card';
  if (!amount && kind !== 'shop') kind = kind || '';

  return {
    kind: kind,
    amount: amount,
    merchant: kind === 'card' || kind === 'cancel' ? pickMerchant_(all) : kind === 'out' || kind === 'in' ? pickCounter_(one) : pickShopName_(app, one),
    label: pickLabel_(one),
    product: kind === 'shop' ? pickProduct_(all) : ''
  };
}

// 금액: '원' 앞 숫자 중 잔액 · 누적 · 한도 · 포인트가 아닌 첫 번째
function pickAmount_(s) {
  var re = /(\d{1,3}(?:,\d{3})+|\d+)\s*원/g, m;
  while ((m = re.exec(s))) {
    var before = s.slice(Math.max(0, m.index - 8), m.index);
    if (/(잔액|누적|한도|가능|포인트|적립|잔고|합계)/.test(before)) continue;
    var n = +m[1].replace(/,/g, '');
    if (n > 0 && n < 1e9) return n;
  }
  return 0;
}

// ★ 카드 이름 · 끝 번호: 예) 신한카드(1*2*) · KB국민카드1234 · 현대카드 M 승인
function pickLabel_(s) {
  var m = s.match(/([가-힣A-Za-z]{1,8}\s?카드)\s*[\(\[]?\s*([0-9*]{4})?/) ||
          s.match(/([가-힣A-Za-z]{2,8}(?:은행|뱅크))\s*[\(\[]?\s*([0-9*\-]{3,})?/);
  return m ? (m[1] + (m[2] ? ' ' + m[2] : '')).trim() : '';
}

// ★ 카드 알림의 가게 이름: 보통 '날짜 시간' 다음 줄(또는 뒤)에 오고, '누적' 앞에서 끝남
function pickMerchant_(all) {
  var lines = all.split(/\n/).map(function (x) { return x.trim(); }).filter(String);
  for (var i = 0; i < lines.length; i++) {
    var L = lines[i];
    var t = L.match(/\d{1,2}[\/.-]\d{1,2}\s+\d{1,2}:\d{2}\s*(.*)$/);
    if (t) {
      var rest = clean_(t[1]);
      if (rest) return rest;
      if (lines[i + 1]) return clean_(lines[i + 1]);
    }
  }
  // 시간 표시가 없으면: 금액 · 카드 이름이 없는 마지막 줄
  for (var j = lines.length - 1; j >= 0; j--) {
    var c = clean_(lines[j]);
    if (c && !/원|카드|승인|누적|잔액|\d{2}:\d{2}/.test(c)) return c;
  }
  return '';
}

// ★ 은행 알림의 상대방(보낸·받은 사람, 자동이체 이름): 금액 바로 뒤 또는 '입금/출금' 바로 뒤 말
function pickCounter_(one) {
  var m = one.match(/(?:\d[\d,]*\s*원)\s+([가-힣A-Za-z0-9()*.\- ]{2,20}?)(?:\s+잔액|\s+\d|$)/) ||
          one.match(/(?:입금|출금|이체|자동이체)\s+([가-힣A-Za-z0-9()*.\- ]{2,20}?)(?:\s+\d|\s+잔액|$)/);
  return m ? clean_(m[1]) : '';
}

// 쇼핑 앱: 가게 이름 대신 앱 이름
function pickShopName_(app, one) {
  var a = String(app || '');
  if (/coupang/i.test(a)) return '쿠팡';
  if (/naver/i.test(a) || /네이버페이/.test(one)) return '네이버페이';
  if (/kakaopay/i.test(a) || /카카오페이/.test(one)) return '카카오페이';
  if (/toss/i.test(a) || /토스페이/.test(one)) return '토스페이';
  return '';
}

// ★ 쇼핑 알림의 상품 이름: '상품명: …', 따옴표 안, '… 외 2건', '… 결제 완료' 앞
function pickProduct_(all) {
  var one = all.replace(/\s+/g, ' ');
  var m = one.match(/상품(?:명)?\s*[:：]\s*(.+?)(?:\s+(?:결제|주문|금액|수량|\d[\d,]*\s*원)|$)/) ||
          one.match(/[\'\"‘“\[]([^\'\"’”\]]{2,60})[\'\"’”\]]/) ||
          one.match(/([^\n]{2,60}?\s외\s\d+건)/) ||
          one.match(/([가-힣A-Za-z0-9 ,()+\-]{2,60}?)\s*(?:결제|주문)\s*(?:가\s*)?(?:완료|되었|됐)/);
  return m ? clean_(m[1]) : '';
}

function clean_(s) {
  return String(s || '').replace(/누적.*$|잔액.*$/, '').replace(/\d[\d,]*\s*원/g, '').replace(/\s+/g, ' ').trim().slice(0, 60);
}

// 노드(시험용)에서 불러 쓸 수 있게
if (typeof module !== 'undefined') module.exports = { parseNoti: parseNoti };
