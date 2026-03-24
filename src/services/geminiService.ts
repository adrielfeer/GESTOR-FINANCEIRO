import { GoogleGenAI, Modality, Type } from "@google/genai";

const ai = new GoogleGenAI({ apiKey: process.env.GEMINI_API_KEY || '' });

export interface ParsedCommand {
  intent: 'ADD_TRANSACTION' | 'ADD_GOAL' | 'ADD_INVESTMENT' | 'ADD_CLIENT' | 'UNKNOWN';
  amount?: number;
  description?: string;
  transactionType?: 'INCOME' | 'EXPENSE';
  category?: string;
}

export async function parseCommandWithAI(command: string): Promise<ParsedCommand | null> {
  try {
    const response = await ai.models.generateContent({
      model: "gemini-3-flash-preview",
      contents: `Parse the following voice command for a personal finance app: "${command}"`,
      config: {
        systemInstruction: `You are an AI assistant for a personal finance app. Your job is to extract structured data from user voice commands in Portuguese.
        The user might want to add a transaction (income/expense), a financial goal, an investment, or a client.
        Extract the intent and the relevant fields accurately. Do not include filler words in the description.
        Return a JSON object.`,
        responseMimeType: "application/json",
        responseSchema: {
          type: Type.OBJECT,
          properties: {
            intent: {
              type: Type.STRING,
              description: "The intent of the command. One of: ADD_TRANSACTION, ADD_GOAL, ADD_INVESTMENT, ADD_CLIENT, UNKNOWN",
            },
            amount: {
              type: Type.NUMBER,
              description: "The monetary amount mentioned in the command, if any.",
            },
            description: {
              type: Type.STRING,
              description: "A short, clean description of the item (e.g., 'Almoço', 'Salário', 'Viagem', 'Ações da Apple', 'João Silva'). Remove filler words like 'para', 'com', 'de'.",
            },
            transactionType: {
              type: Type.STRING,
              description: "If intent is ADD_TRANSACTION, specify 'INCOME' or 'EXPENSE'.",
            },
            category: {
              type: Type.STRING,
              description: "If intent is ADD_INVESTMENT, specify the category (e.g., 'Renda Fixa', 'Ações', 'FIIs', 'Cripto', 'Exterior', 'Outros').",
            }
          },
          required: ["intent"]
        }
      }
    });

    return JSON.parse(response.text || "{}") as ParsedCommand;
  } catch (error) {
    console.error("AI Parsing Error:", error);
    return null;
  }
}

export async function textToSpeech(text: string): Promise<string | null> {
  try {
    const response = await ai.models.generateContent({
      model: "gemini-2.5-flash-preview-tts",
      contents: [{ parts: [{ text: `Diga com voz feminina e amigável: ${text}` }] }],
      config: {
        responseModalities: [Modality.AUDIO],
        speechConfig: {
          voiceConfig: {
            prebuiltVoiceConfig: { voiceName: 'Kore' }, // Kore is a good female voice
          },
        },
      },
    });

    const base64Audio = response.candidates?.[0]?.content?.parts?.[0]?.inlineData?.data;
    if (base64Audio) {
      return `data:audio/mp3;base64,${base64Audio}`;
    }
    return null;
  } catch (error) {
    console.error("TTS Error:", error);
    return null;
  }
}
