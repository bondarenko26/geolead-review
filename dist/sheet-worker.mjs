import { demoExcel, exportExcel, importExcel } from "./sheet.mjs";
import { DEFAULT_FILTERS } from "./model.mjs";

self.onmessage = ({ data }) => {
  try {
    if (data.type === "import") {
      self.postMessage({ result: importExcel(data.bytes, data.filename, data.filters) });
    } else if (data.type === "demo") {
      self.postMessage({ result: importExcel(demoExcel(), "Демонстрационная выгрузка.xlsx", DEFAULT_FILTERS) });
    } else if (data.type === "export") {
      const output = exportExcel(data.session, data.progress, data.filter);
      self.postMessage({ result: output }, [output]);
    } else {
      throw new Error("Запрос к обработчику XLSX не поддерживается.");
    }
  } catch (error) {
    self.postMessage({ error: error.message || "Не удалось обработать XLSX." });
  }
};
