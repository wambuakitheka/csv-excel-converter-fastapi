document.querySelectorAll("form[data-download]").forEach(form => {
  form.addEventListener("submit", async event => {
    event.preventDefault();

    const button = form.querySelector("button");
    const status = form.querySelector("[data-status]");
    const original = button.textContent;

    button.disabled = true;
    button.textContent = "Converting...";
    status.textContent = "Processing spreadsheet...";
    status.className = "status";

    try {
      const response = await fetch(form.action, {
        method: "POST",
        body: new FormData(form),
      });

      if (!response.ok) {
        const data = await response.json().catch(() => ({}));

        throw new Error(
          typeof data.detail === "string"
            ? data.detail
            : "Conversion failed. Check your file and settings."
        );
      }

      const blob = await response.blob();
      const url = URL.createObjectURL(blob);
      const link = document.createElement("a");

      link.href = url;
      link.download = form.dataset.download;

      document.body.append(link);
      link.click();
      link.remove();

      setTimeout(() => URL.revokeObjectURL(url), 1000);

      status.textContent = "Conversion completed.";

    } catch (error) {
      status.textContent = error.message;
      status.className = "status error";

    } finally {
      button.disabled = false;
      button.textContent = original;
    }
  });
});
