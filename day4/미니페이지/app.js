// 필터 버튼: 누른 분류의 카드만 보이고, 아래 건수도 바뀐다.

const buttons = document.querySelectorAll(".filters button");
const cards = document.querySelectorAll("#notice-list .card");
const count = document.querySelector("#count");

function showCategory(cat) {
  let shown = 0;
  cards.forEach((card) => {
    const match = cat === "전체" || card.dataset.cat === cat;
    card.hidden = !match; // 맞지 않는 카드는 숨긴다
    if (match) shown += 1;
  });

  buttons.forEach((button) => {
    button.classList.toggle("active", button.dataset.cat === cat);
  });

  count.textContent = cat === "전체" ? `공지 ${shown}건` : `${cat} 공지 ${shown}건`;
}

buttons.forEach((button) => {
  button.addEventListener("click", () => showCategory(button.dataset.cat));
});

// 처음 열었을 때는 전체를 보여 주고, 건수도 실제 카드 수로 맞춘다.
showCategory("전체");
