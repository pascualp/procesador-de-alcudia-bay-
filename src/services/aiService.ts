import { GoogleGenAI } from "@google/genai";

let aiInstance: GoogleGenAI | null = null;

const getAiInstance = () => {
  if (aiInstance) return aiInstance;
  
  const key = (typeof process !== 'undefined' && process.env && process.env.GEMINI_API_KEY) || 
              (import.meta.env && import.meta.env.VITE_GEMINI_API_KEY) || 
              "";
              
  if (!key) {
    console.warn("GEMINI_API_KEY is missing. AI features will not work.");
  }
  
  aiInstance = new GoogleGenAI({ apiKey: key });
  return aiInstance;
};

export async function analyzeExcelData(data: any[], fileInfo?: { name: string, type: string, size: number }) {
  const ai = getAiInstance();
  const dataSummary = JSON.stringify(data.slice(0, 50)); // Send first 50 rows for context
  
  const prompt = `
    Analiza los siguientes datos extraídos de un archivo ${fileInfo?.type || 'Excel'} llamado "${fileInfo?.name || 'documento'}".
    
    Información del archivo:
    - Nombre: ${fileInfo?.name || 'N/A'}
    - Tipo: ${fileInfo?.type || 'N/A'}
    - Tamaño: ${fileInfo?.size ? (fileInfo.size / 1024).toFixed(2) + ' KB' : 'N/A'}

    Proporciona un resumen ejecutivo, identifica tendencias clave y sugiere posibles acciones. 
    Responde en español de forma clara y profesional.
    
    Datos (muestra de las primeras 50 filas):
    ${dataSummary}
  `;

  try {
    const response = await ai.models.generateContent({
      model: "gemini-3.1-pro-preview",
      contents: prompt,
    });
    return response.text;
  } catch (error) {
    console.error("Error analyzing data:", error);
    return "Hubo un error al analizar los datos. Por favor, inténtalo de nuevo.";
  }
}
