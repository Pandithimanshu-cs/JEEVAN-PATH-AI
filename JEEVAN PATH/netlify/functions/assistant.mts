import type { Config, Context } from "@netlify/functions";
import { GoogleGenAI } from "@google/genai";

interface SpecialtyDef {
  id: string;
  name: string;
  hi: string;
  keywords: string[];
}

const SPECIALTIES: SpecialtyDef[] = [
  { id: "cardiology", name: "Cardiology", hi: "हृदय रोग (Cardiology)", keywords: ["heart", "cardio", "cardiologist", "chest", "bp", "blood pressure", "hypertension", "ecg", "palpitation", "हृदय", "दिल", "सीने", "बीपी"] },
  { id: "dermatology", name: "Dermatology", hi: "त्वचा रोग (Dermatology)", keywords: ["skin", "rash", "acne", "eczema", "psoriasis", "hair fall", "dermatologist", "त्वचा", "चर्म", "खुजली", "दाने"] },
  { id: "orthopedics", name: "Orthopedics", hi: "हड्डी एवं जोड़ (Orthopedics)", keywords: ["bone", "joint", "knee", "fracture", "spine", "back pain", "orthopedic", "orthopaedic", "arthritis", "हड्डी", "जोड़", "घुटने", "कमर दर्द"] },
  { id: "neurology", name: "Neurology", hi: "न्यूरोलॉजी (Neurology)", keywords: ["brain", "nerve", "migraine", "seizure", "headache", "neurologist", "stroke", "numbness", "सिरदर्द", "माइग्रेन", "नस", "मिर्गी"] },
  { id: "pediatrics", name: "Pediatrics", hi: "बाल रोग (Pediatrics)", keywords: ["child", "baby", "infant", "pediatric", "pediatrician", "vaccination", "बच्चा", "बच्चे", "शिशु"] },
  { id: "gynecology", name: "Gynecology", hi: "स्त्री रोग (Gynecology)", keywords: ["pregnancy", "gynecologist", "gynaecology", "pcos", "period", "menstrual", "women", "गर्भावस्था", "महिला", "पीरियड"] },
  { id: "dentistry", name: "Dentistry", hi: "दंत चिकित्सा (Dentistry)", keywords: ["tooth", "teeth", "dental", "dentist", "gum", "cavity", "दांत", "मसूड़े"] },
  { id: "ophthalmology", name: "Ophthalmology", hi: "नेत्र रोग (Ophthalmology)", keywords: ["eye", "vision", "cataract", "glaucoma", "ophthalmologist", "आंख", "आँख", "दृष्टि", "मोतियाबिंद"] },
  { id: "gastroenterology", name: "Gastroenterology", hi: "पाचन एवं लिवर (Gastroenterology)", keywords: ["stomach", "acidity", "liver", "gastric", "digestion", "abdominal", "पेट", "एसिडिटी", "लिवर", "पाचन"] },
  { id: "general-medicine", name: "General Medicine", hi: "सामान्य चिकित्सा (General Medicine)", keywords: ["internal medicine", "general medicine", "chronic", "checkup", "सामान्य चिकित्सा"] },
  { id: "general-physician", name: "General Physician", hi: "सामान्य चिकित्सक (General Physician)", keywords: ["fever", "cold", "cough", "weakness", "fatigue", "viral", "flu", "body ache", "general physician", "बुखार", "सर्दी", "जुकाम", "खांसी", "कमजोरी", "थकान"] },
  { id: "diabetology", name: "Diabetology", hi: "मधुमेह (Diabetology)", keywords: ["diabetes", "sugar", "hba1c", "insulin", "diabetologist", "शुगर", "मधुमेह", "डायबिटीज"] },
  { id: "ent", name: "ENT", hi: "कान, नाक एवं गला (ENT)", keywords: ["ear", "nose", "throat", "sinus", "hearing", "tonsil", "ent", "कान", "नाक", "गला", "साइनस"] },
  { id: "pulmonology", name: "Pulmonology", hi: "फेफड़े एवं श्वसन (Pulmonology)", keywords: ["lung", "asthma", "breathing", "respiratory", "copd", "pulmonologist", "फेफड़े", "अस्थमा", "दमा", "सांस"] },
  { id: "urology", name: "Urology", hi: "मूत्र रोग (Urology)", keywords: ["urine", "uti", "kidney stone", "prostate", "urologist", "पेशाब", "पथरी"] },
  { id: "nephrology", name: "Nephrology", hi: "किडनी रोग (Nephrology)", keywords: ["kidney", "renal", "dialysis", "creatinine", "nephrologist", "किडनी", "गुर्दा"] },
  { id: "psychiatry", name: "Psychiatry", hi: "मानसिक स्वास्थ्य (Psychiatry)", keywords: ["anxiety", "depression", "stress", "sleep", "mental health", "psychiatrist", "तनाव", "अवसाद", "चिंता", "नींद"] },
  { id: "oncology", name: "Oncology", hi: "कैंसर रोग (Oncology)", keywords: ["cancer", "tumor", "oncology", "oncologist", "chemotherapy", "कैंसर", "ट्यूमर"] },
  { id: "endocrinology", name: "Endocrinology", hi: "हार्मोन एवं थायराइड (Endocrinology)", keywords: ["thyroid", "hormone", "endocrinologist", "थायराइड", "हार्मोन"] },
  { id: "physiotherapy", name: "Physiotherapy", hi: "फिजियोथेरेपी (Physiotherapy)", keywords: ["physio", "physiotherapy", "rehab", "posture", "mobility", "फिजियोथेरेपी"] },
  { id: "nutrition-dietetics", name: "Nutrition & Dietetics", hi: "पोषण एवं आहार (Nutrition & Dietetics)", keywords: ["diet", "nutrition", "dietitian", "weight", "आहार", "पोषण", "वजन"] },
  { id: "general-surgery", name: "General Surgery", hi: "सामान्य सर्जरी (General Surgery)", keywords: ["surgery", "hernia", "appendix", "gallbladder", "surgeon", "सर्जरी", "ऑपरेशन", "हर्निया"] },
];

const URGENT_PATTERNS: RegExp[] = [
  /\b(chest pain|crushing chest|heart attack|severe chest)\b/i,
  /\b(cannot breathe|can't breathe|difficulty breathing|shortness of breath|severe breathlessness)\b/i,
  /\b(unconscious|fainted|fainting|seizure|stroke|slurred speech|face drooping|sudden numbness)\b/i,
  /\b(severe bleeding|heavy bleeding|vomiting blood|coughing blood)\b/i,
  /\b(suicid|self[- ]harm|overdose)\b/i,
  /(सीने में (तेज )?दर्द|सांस लेने में (कठिनाई|दिक्कत)|बेहोश|तेज खून बहना|खून की उल्टी|दिल का दौरा)/,
];

function jsonResponse(body: unknown, status = 200): Response {
  return new Response(JSON.stringify(body), {
    status,
    headers: {
      "content-type": "application/json; charset=utf-8",
      "x-content-type-options": "nosniff",
      "cache-control": "no-store",
    },
  });
}

function detectLanguage(message: string, requestedLang: string): "en" | "hi" {
  if (requestedLang === "hi" || requestedLang === "en") return requestedLang;
  return /[\u0900-\u097F]/.test(message) ? "hi" : "en";
}

function detectUrgentSymptoms(message: string): boolean {
  return URGENT_PATTERNS.some((pattern) => pattern.test(message));
}

function matchSpecialty(message: string): SpecialtyDef | null {
  const lowered = message.toLowerCase();
  for (const spec of SPECIALTIES) {
    if (lowered.includes(spec.id) || lowered.includes(spec.name.toLowerCase())) {
      return spec;
    }
    if (spec.keywords.some((kw) => lowered.includes(kw))) {
      return spec;
    }
  }
  return null;
}

function buildFallbackResponse(
  message: string,
  lang: "en" | "hi",
  urgent: boolean,
  spec: SpecialtyDef | null
) {
  const lowered = message.toLowerCase();
  const isBookingQ = ["book", "appointment", "slot", "schedule", "अपॉइंटमेंट", "बुक"].some((w) =>
    lowered.includes(w)
  );
  const isOnlineQ = ["online", "video", "audio", "telemedicine", "ऑनलाइन", "वीडियो"].some((w) =>
    lowered.includes(w)
  );

  const links: { label: string; to: string }[] = [];
  if (spec) {
    links.push({
      label: lang === "en" ? `Find ${spec.name} Hospitals` : `${spec.hi} अस्पताल खोजें`,
      to: `/hospitals?specialty=${spec.id}`,
    });
    links.push({
      label: lang === "en" ? `Find ${spec.name} Doctors` : `${spec.hi} डॉक्टर खोजें`,
      to: `/doctors?specialty=${spec.id}`,
    });
  } else if (isBookingQ) {
    links.push({
      label: lang === "en" ? "Book Appointment" : "अपॉइंटमेंट बुक करें",
      to: "/appointments",
    });
  } else if (isOnlineQ) {
    links.push({
      label: lang === "en" ? "Online Consultation" : "ऑनलाइन परामर्श",
      to: "/online-consultation",
    });
  } else {
    links.push({
      label: lang === "en" ? "Explore All 22 Specialties" : "सभी 22 विशेषज्ञताएँ देखें",
      to: "/specialties",
    });
    links.push({
      label: lang === "en" ? "Find Hospitals" : "अस्पताल खोजें",
      to: "/hospitals",
    });
  }

  if (urgent) {
    links.unshift({
      label: lang === "en" ? "Find Nearby Hospitals" : "नजदीकी अस्पताल खोजें",
      to: "/hospitals",
    });
    const reply =
      lang === "hi"
        ? "आपने जिन लक्षणों का उल्लेख किया है वे गंभीर हो सकते हैं। कृपया तुरंत नजदीकी अस्पताल के आपातकालीन (Emergency) विभाग में जाएँ या आपातकालीन सेवा (112 / 108) पर कॉल करें। यह सहायता मंच आपातकालीन चिकित्सा सेवा का विकल्प नहीं है।"
        : "The symptoms you described may require urgent medical evaluation. Please visit the nearest hospital emergency department immediately or call local emergency services (112 / 108). Do not wait for an online consultation for potentially urgent symptoms.";
    return { reply, links };
  }

  if (isBookingQ) {
    const reply =
      lang === "hi"
        ? "JEEVAN PATH AI पर अपॉइंटमेंट बुक करने के लिए 'Appointments' पेज पर जाएँ: 1) अस्पताल चुनें, 2) उपलब्ध डॉक्टर चुनें, 3) परामर्श प्रकार (In-Clinic या Online) चुनें, 4) तारीख और उपलब्ध समय स्लॉट चुनें, और 5) मरीज का विवरण भरकर सबमिट करें। बुक करने पर एक यूनिक अपॉइंटमेंट ID मिलती है और स्टेटस बैकएंड कन्फर्मेशन तक PENDING रहता है।"
        : "To book an appointment on JEEVAN PATH AI, open the Appointments page and follow the guided steps: 1) Select a hospital, 2) Choose an available doctor, 3) Pick In-Clinic or Online consultation, 4) Choose a date and configured open time slot, and 5) Confirm patient details. You will receive a unique appointment ID with status PENDING until confirmed by the backend.";
    return { reply, links };
  }

  if (isOnlineQ) {
    const reply =
      lang === "hi"
        ? "ऑनलाइन परामर्श के लिए पहले एक योग्य Online Audio/Video अपॉइंटमेंट बुक करें। फिर अपने Patient Dashboard से निजी WebRTC परामर्श कक्ष (Consultation Room) में शामिल हों। कॉल डिफ़ॉल्ट रूप से रिकॉर्ड नहीं होती और केवल अपॉइंटमेंट के मरीज व डॉक्टर के लिए सुरक्षित रहती है।"
        : "To use Online Consultation, book an eligible Online Audio/Video appointment and join your private WebRTC consultation room from the Patient Dashboard. Calls require explicit consent, are not recorded by default, and are restricted strictly to appointment participants.";
    return { reply, links };
  }

  if (spec) {
    const reply =
      lang === "hi"
        ? `आपके प्रश्न के आधार पर ${spec.hi} विशेषज्ञ से परामर्श करना उपयुक्त हो सकता है। इस लाइव स्टैटलेस डिप्लॉयमेंट में अभी कोई सत्यापित लाइव प्रदाता डेटाबेस जुड़ा नहीं है — आप बिना किसी नकली सूची के हमारी अस्पताल और विशेषज्ञता डायरेक्टरी देख सकते हैं। यह केवल मार्गदर्शन है, चिकित्सा निदान नहीं।`
        : `Based on your query, consulting a ${spec.name} specialist may be appropriate. No verified live provider database is connected to this stateless deployment yet — you can still explore our Hospital Discovery and Specialties directory without fabricated listings. Please note that this is healthcare navigation guidance only, not a medical diagnosis.`;
    return { reply, links };
  }

  const reply =
    lang === "hi"
      ? "मैं आपको सही चिकित्सा विशेषज्ञता खोजने, अस्पताल डायरेक्टरी देखने, अपॉइंटमेंट प्रक्रिया और ऑनलाइन परामर्श समझने में मदद कर सकता हूँ। कृपया अपने लक्षण, शहर या आवश्यक विभाग बताएं।"
      : "I can help you identify which medical specialty may fit your concern, explore hospitals and specialties, understand appointment booking, or learn how online consultations work. Tell me your concern, preferred specialty, or city.";
  return { reply, links };
}

async function callGeminiApi(
  message: string,
  lang: "en" | "hi",
  urgent: boolean,
  spec: SpecialtyDef | null
): Promise<string | null> {
  const apiKey = (Netlify.env.get("GEMINI_API_KEY") || "").trim();
  if (!apiKey) return null;

  const model =
    (Netlify.env.get("GEMINI_MODEL") || "gemini-flash-lite-latest").trim() ||
    "gemini-flash-lite-latest";

  const systemRules = [
    "You are the JEEVAN PATH AI Healthcare Navigation Assistant.",
    "STRICT RULES:",
    "1. NEVER diagnose diseases, NEVER prescribe medication, NEVER replace professional medical advice.",
    "2. NEVER invent doctor names, hospital names, ratings, or appointment slots.",
    "3. VERIFIED_DATABASE_CONTEXT is currently empty on this stateless deployment. Honestly note that no verified live providers are registered yet if asked for specific doctors or hospitals.",
    "4. If URGENT_SYMPTOMS_DETECTED is true, clearly advise immediate in-person emergency medical assessment (112/108 or nearest ER).",
    `5. Respond strictly in ${lang === "hi" ? "Hindi (Devanagari script)" : "clear, calm English"}.`,
    "6. Keep your response concise (2–4 sentences), calm, and helpful.",
    'Return ONLY valid JSON with key: {"reply": "..."}.',
  ].join("\n");

  const contextPayload = {
    userMessage: message,
    language: lang,
    URGENT_SYMPTOMS_DETECTED: urgent,
    matchedSpecialty: spec ? spec.name : null,
    VERIFIED_DATABASE_CONTEXT: {
      verifiedHospitals: [],
      verifiedDoctors: [],
    },
  };

  try {
    // Uses GEMINI_API_KEY and GOOGLE_GEMINI_BASE_URL (Netlify AI Gateway) automatically
    const genAI = new GoogleGenAI({});
    const result = await genAI.models.generateContent({
      model,
      contents: JSON.stringify(contextPayload),
      config: {
        systemInstruction: systemRules,
        temperature: 0.2,
        maxOutputTokens: 512,
        responseMimeType: "application/json",
      },
    });

    const rawText = (result.text || "").trim();
    if (!rawText) return null;

    const cleaned = rawText
      .replace(/^```json\s*/i, "")
      .replace(/^```\s*/i, "")
      .replace(/\s*```$/, "")
      .trim();

    const parsed = JSON.parse(cleaned) as { reply?: unknown };
    const reply = typeof parsed.reply === "string" ? parsed.reply.trim() : "";
    return reply.length >= 10 ? reply : null;
  } catch (err) {
    console.error("Gemini API error:", err instanceof Error ? err.message : String(err));
    return null;
  }
}

export default async (req: Request, _context: Context): Promise<Response> => {
  const url = new URL(req.url);

  if (url.pathname === "/api/assistant/health") {
    if (req.method !== "GET") {
      return jsonResponse({ error: "Method not allowed" }, 405);
    }
    return jsonResponse({
      status: "ok",
      service: "jeevan-path-netlify-assistant",
      geminiConfigured: Boolean((Netlify.env.get("GEMINI_API_KEY") || "").trim()),
    });
  }

  if (url.pathname === "/api/assistant/chat") {
    if (req.method !== "POST") {
      return jsonResponse({ error: "Method not allowed" }, 405);
    }

    let payload: Record<string, unknown>;
    try {
      const parsed = await req.json();
      if (!parsed || typeof parsed !== "object" || Array.isArray(parsed)) {
        return jsonResponse({ error: "Invalid JSON request body." }, 400);
      }
      payload = parsed as Record<string, unknown>;
    } catch {
      return jsonResponse({ error: "Invalid JSON request body." }, 400);
    }

    const message = String(payload.message ?? "").trim();
    const requestedLang = String(payload.language ?? "auto").trim().toLowerCase();

    if (!message) {
      return jsonResponse({ error: "Please enter a question or health navigation topic." }, 400);
    }
    if (message.length > 800) {
      return jsonResponse(
        { error: "Message is too long. Please keep your question under 800 characters." },
        400
      );
    }

    const lang = detectLanguage(message, requestedLang);
    const urgent = detectUrgentSymptoms(message);
    const spec = matchSpecialty(message);
    const fallback = buildFallbackResponse(message, lang, urgent, spec);
    const geminiReply = await callGeminiApi(message, lang, urgent, spec);

    const disclaimer =
      lang === "hi"
        ? "यह केवल स्वास्थ्य नेविगेशन मार्गदर्शन है — चिकित्सा निदान या दवा का नुस्खा नहीं।"
        : "Healthcare navigation guidance only — not a medical diagnosis, prescription, or substitute for professional medical care.";

    return jsonResponse({
      reply: geminiReply ?? fallback.reply,
      language: lang,
      mode: geminiReply ? "gemini-api" : "verified-fallback",
      urgentAlert: urgent,
      recommendedSpecialty: spec ? { id: spec.id, name: spec.name, hi: spec.hi } : null,
      verifiedHospitals: [],
      verifiedDoctors: [],
      suggestedLinks: fallback.links,
      disclaimer,
    });
  }

  return jsonResponse({ error: "Not found" }, 404);
};

export const config: Config = {
  path: ["/api/assistant/health", "/api/assistant/chat"],
};
