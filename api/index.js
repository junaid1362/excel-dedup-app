import express from "express";
import fetch from "node-fetch";
import cors from "cors";
import dotenv from "dotenv";

dotenv.config();
const app = express();
app.use(cors());
app.use(express.json());

app.post("/api/ai_verify", async (req, res) => {
    try {
        const { record, model } = req.body;

        // Validation: Expect single record
        if (!record) return res.status(400).json({ error: "Missing 'record' in request body" });

        const modelType = model || 'openai';
        const apiKey = modelType === 'openai' ? process.env.OPENAI_API_KEY : process.env.GEMINI_API_KEY;

        if (!apiKey) return res.status(400).json({ error: `API Key for ${modelType} not found in .env` });

        // Standard Prompt Construction
        const prompt = `
            Act as a data deduplication expert. Compare these two records and tell me if they represent the same entity.
            
            Record A (Source):
            Name: "${record.SOURCE_FULLNAME}"
            Address: "${record.SOURCE_FULLADDRESSLINE}"
            Cleaner Address: "${record.SOURCE_CLEANERADDRESS || ''}"
            City: "${record.SOURCE_CITY}"
            Postal Code: "${record.SOURCE_POSTALCODE || ''}"
            S4 ID: "${record.SOURCE_S4_ID}"
            Open Orders: "${record.SOURCE_Open_Orders_on_S4}"
            Other Activity: "${record.SOURCE_Other_Activity_on_S4}"
            BPF: "${record.SOURCE_S4_BPF}"
            Sales: "${record.SOURCE_Sales_on_LOTS}"
            
            Record B (Matched):
            Name: "${record.MATCHED_FULLNAME}"
            Address: "${record.MATCHED_FULLADDRESSLINE}"
            Cleaner Address: "${record.MATCHED_CLEANERADDRESS || ''}"
            City: "${record.MATCHED_CITY}"
            Postal Code: "${record.MATCHED_POSTALCODE || ''}"
            S4 ID: "${record.MATCHED_S4_ID}"
            Open Orders: "${record.MATCHED_Open_Orders_on_S4}"
            Other Activity: "${record.MATCHED_Other_Activity_on_S4}"
            BPF: "${record.MATCHED_S4_BPF}"
            Sales: "${record.MATCHED_Sales_on_LOTS}"
            
            Standard Rule Decision: ${record.MERGE}

            Respond ONLY with a JSON object:
            {
                "is_match": true/false,
                "confidence_score": (number 0-100),
                "reasoning": "short explanation"
            }
        `;

        let aiResponse = { is_match: false, confidence_score: 0, reasoning: "Processing error" };

        try {
            let response;
            if (modelType === 'openai') {
                response = await fetch("https://api.openai.com/v1/chat/completions", {
                    method: "POST",
                    headers: {
                        "Content-Type": "application/json",
                        "Authorization": `Bearer ${apiKey}`
                    },
                    body: JSON.stringify({
                        model: "gpt-4o-mini",
                        messages: [
                            { role: "system", content: "You are a data deduplication expert. Respond only with valid JSON." },
                            { role: "user", content: prompt }
                        ],
                        temperature: 0.1
                    })
                });

                if (!response.ok) {
                    const errorData = await response.json();
                    throw new Error(`OpenAI API Error: ${errorData.error?.message || response.statusText}`);
                }
                const data = await response.json();
                const text = data.choices[0].message.content;
                aiResponse = JSON.parse(text.replace(/```json/g, '').replace(/```/g, '').trim());

            } else {
                // Gemini Models (gemini-2.0-flash per latest config)
                const apiModel = 'gemini-2.0-flash';
                response = await fetch(`https://generativelanguage.googleapis.com/v1beta/models/${apiModel}:generateContent?key=${apiKey}`, {
                    method: 'POST',
                    headers: { 'Content-Type': 'application/json' },
                    body: JSON.stringify({
                        contents: [{ parts: [{ text: prompt }] }],
                        generationConfig: {
                            temperature: 0.3,
                            maxOutputTokens: 1024,
                            responseMimeType: "application/json"
                        }
                    })
                });

                if (!response.ok) {
                    const errorText = await response.text();
                    throw new Error(`Gemini API Error: ${response.status} - ${errorText}`);
                }
                const data = await response.json();
                const text = data.candidates[0].content.parts[0].text;
                aiResponse = JSON.parse(text.replace(/```json/g, '').replace(/```/g, '').trim());
            }

            // Validate fields
            if (typeof aiResponse.confidence_score === 'undefined') aiResponse.confidence_score = 0;
            if (!aiResponse.reasoning) aiResponse.reasoning = "No reasoning provided";

        } catch (err) {
            console.error("AI API Call Failed:", err);
            aiResponse.reasoning = `API Error: ${err.message}`;
        }

        // Merge AI results
        const aiRow = { ...record };
        const confidenceVal = aiResponse.confidence_score;

        aiRow["AI_VERIFIED"] = aiResponse.is_match ? "Yes" : "No";
        aiRow["AI_CONFIDENCE"] = (confidenceVal) + "%";
        aiRow["DECISION_SOURCE"] = "Standard Rule";

        // Logic for override
        if (aiRow["MERGE"] === "No" && confidenceVal > 90) {
            aiRow["MERGE"] = "Yes";
            aiRow["DECISION_SOURCE"] = "AI_Override";
            if (!aiRow["WINNING_S4_ID"]) aiRow["WINNING_S4_ID"] = aiRow["SOURCE_S4_ID"];
        }

        aiRow["AI_REASONING"] = aiResponse.reasoning;
        res.json({ record: aiRow });

    } catch (globalErr) {
        console.error("Global Backend Error:", globalErr);
        res.status(500).json({ error: globalErr.message });
    }
});

app.get("/api/status", (req, res) => {
    res.json({
        status: "online",
        openai: !!process.env.OPENAI_API_KEY,
        gemini: !!process.env.GEMINI_API_KEY
    });
});

// Vercel export
export default app;
