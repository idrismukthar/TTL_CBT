document.addEventListener("DOMContentLoaded", () => {
  document.querySelectorAll("[data-subject-class]").forEach((subjectSelect) => {
    const classSelect = document.getElementById(subjectSelect.dataset.subjectClass);
    if (!classSelect) return;

    let requestNumber = 0;
    const placeholder = subjectSelect.dataset.placeholder || "Select a subject";

    async function loadSubjects() {
      const currentRequest = ++requestNumber;
      const studentClass = classSelect.value;
      subjectSelect.replaceChildren(new Option(placeholder, ""));

      if (!studentClass) {
        subjectSelect.disabled = true;
        return;
      }

      subjectSelect.disabled = true;
      subjectSelect.replaceChildren(new Option("Loading subjects…", ""));
      try {
        const response = await fetch(
          `/admin/api/subjects?class=${encodeURIComponent(studentClass)}`
        );
        const result = await response.json();
        if (!response.ok || !result.success) {
          throw new Error(result.message || "Subjects could not be loaded.");
        }
        if (currentRequest !== requestNumber) return;

        subjectSelect.replaceChildren(new Option(placeholder, ""));
        if (!result.subjects.length) {
          subjectSelect.add(new Option("No subjects registered for this level", ""));
          return;
        }

        const selectedValue = subjectSelect.dataset.selectedValue || subjectSelect.value;
        result.subjects.forEach((subject) => {
          subjectSelect.add(new Option(subject.name, subject.name));
        });
        if (result.subjects.some((subject) => subject.name === selectedValue)) {
          subjectSelect.value = selectedValue;
        }
        subjectSelect.disabled = false;
        subjectSelect.dataset.selectedValue = "";
        subjectSelect.dispatchEvent(new Event("subjectoptionsloaded"));
      } catch (error) {
        if (currentRequest !== requestNumber) return;
        subjectSelect.replaceChildren(new Option(error.message, ""));
        subjectSelect.disabled = true;
      }
    }

    classSelect.addEventListener("change", () => {
      subjectSelect.dataset.selectedValue = "";
      subjectSelect.value = "";
      loadSubjects();
    });
    subjectSelect.addEventListener("change", () => {
      subjectSelect.dataset.selectedValue = subjectSelect.value;
    });
    loadSubjects();
  });
});
