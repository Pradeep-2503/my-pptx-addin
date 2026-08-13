// This runs once Office confirms the add-in is loaded inside PowerPoint.
Office.onReady((info) => {
  if (info.host === Office.HostType.PowerPoint) {
    document.getElementById("insertBtn").onclick = insertTextBox;
  }
});

function insertTextBox() {
  const statusEl = document.getElementById("status");
  const text = document.getElementById("boxText").value || "Your headline here";
  const color = document.getElementById("boxColor").value || "#6b4eff";

  // PowerPoint.run gives us access to the current presentation.
  PowerPoint.run(async (context) => {
    const slide = context.presentation.getSelectedSlides().getItemAt(0);

    // Add a text box shape to the slide.
    const shape = slide.shapes.addTextBox(text, {
      left: 80,
      top: 80,
      width: 400,
      height: 80,
    });

    shape.textFrame.textRange.font.size = 28;
    shape.textFrame.textRange.font.bold = true;
    shape.textFrame.textRange.font.color = color;

    await context.sync();

    statusEl.textContent = "Text box inserted!";
    statusEl.className = "";
  }).catch((error) => {
    console.error(error);
    statusEl.textContent = "Something went wrong: " + error.message;
    statusEl.className = "error";
  });
}
