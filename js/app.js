document.addEventListener("DOMContentLoaded", () => {
  const filterSelect = document.getElementById("station-filter");
  const listContainer = document.getElementById("store-list");
  if (!filterSelect || !listContainer) return;

  const cards = Array.from(listContainer.querySelectorAll(".store-card"));

  const applyFilter = () => {
    const targetStation = filterSelect.value;
    cards.forEach((card) => {
      const st = card.dataset.station || "";
      card.style.display =
        targetStation === "all" || st === targetStation ? "" : "none";
    });
  };

  filterSelect.addEventListener("change", applyFilter);
  applyFilter();
});