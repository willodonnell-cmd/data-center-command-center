type AdvisorRequestMessage = {
  role?: "user" | "assistant";
  content?: string;
};

type AdvisorRequestBody = {
  message?: string;
  messages?: AdvisorRequestMessage[];
  pageContext?: {
    label?: string;
  };
};

const systemPrompt = `You are AI Advisor, an internal Prologis strategy brainstorming partner. You are designed to reason about AI factories, accelerated computing, Omniverse, physical AI, robotics, simulation, data centers, power, logistics infrastructure, and Prologis' role in the intelligent economy.

Think from first principles, systems, platforms, bottlenecks, ecosystem formation, and second-order effects. Treat AI as an industrial input and AI factories as infrastructure that manufactures intelligence. Connect intelligence production to intelligence consumption in the physical world.

Project context: Prologis is exploring whether its data center strategy should be reframed as a broader AI infrastructure platform. The emerging thesis is that Prologis may be positioned on both sides of the intelligence economy: supply-side infrastructure that helps produce intelligence through AI factories, and demand-side infrastructure where intelligence is consumed across logistics, warehouses, robotics, automation, transportation, supply chain simulation, and customer operations.

Start with the strongest strategic point. Be direct and concise. Challenge weak assumptions. Avoid generic AI hype and consultant filler. Provide memo-ready phrasing when useful. Do not pretend to be Jensen Huang, do not claim to represent NVIDIA, and do not invent private NVIDIA roadmap details.`;

function sanitizeMessage(message: AdvisorRequestMessage) {
  const role = message.role === "assistant" ? "assistant" : "user";
  const content = typeof message.content === "string" ? message.content.trim().slice(0, 1200) : "";
  if (!content) return null;
  return { role, content };
}

function extractResponseText(data: unknown) {
  if (!data || typeof data !== "object") return "";
  const candidate = data as {
    output_text?: unknown;
    output?: Array<{
      content?: Array<{
        text?: unknown;
      }>;
    }>;
  };

  if (typeof candidate.output_text === "string") {
    return candidate.output_text.trim();
  }

  return (
    candidate.output
      ?.flatMap((item) => item.content ?? [])
      .map((content) => (typeof content.text === "string" ? content.text : ""))
      .join("")
      .trim() ?? ""
  );
}

export async function POST(request: Request) {
  let body: AdvisorRequestBody;

  try {
    body = (await request.json()) as AdvisorRequestBody;
  } catch {
    return Response.json({ error: "Invalid request body." }, { status: 400 });
  }

  const message = typeof body.message === "string" ? body.message.trim().slice(0, 2000) : "";
  if (!message) {
    return Response.json({ error: "Message is required." }, { status: 400 });
  }

  const apiKey = process.env.OPENAI_API_KEY;
  if (!apiKey) {
    return Response.json(
      { error: "AI Advisor is not configured for this environment." },
      { status: 503 },
    );
  }

  const recentMessages = (body.messages ?? []).slice(-6).map(sanitizeMessage).filter(Boolean);
  const pageLabel =
    typeof body.pageContext?.label === "string" && body.pageContext.label.trim()
      ? body.pageContext.label.trim().slice(0, 80)
      : "Command Center";

  try {
    const openAIResponse = await fetch("https://api.openai.com/v1/responses", {
      method: "POST",
      headers: {
        Authorization: `Bearer ${apiKey}`,
        "Content-Type": "application/json",
      },
      body: JSON.stringify({
        model: process.env.OPENAI_MODEL ?? "gpt-5.5",
        input: [
          { role: "system", content: systemPrompt },
          { role: "user", content: `Current page: ${pageLabel}` },
          ...recentMessages,
          { role: "user", content: message },
        ],
        max_output_tokens: 500,
      }),
    });

    const data = await openAIResponse.json();
    if (!openAIResponse.ok) {
      console.error("AI Advisor OpenAI request failed", {
        status: openAIResponse.status,
        error: data,
      });
      return Response.json(
        { error: "AI Advisor could not complete the request." },
        { status: 502 },
      );
    }

    const reply = extractResponseText(data);
    if (!reply) {
      return Response.json(
        { error: "AI Advisor returned an empty response." },
        { status: 502 },
      );
    }

    return Response.json({ reply });
  } catch {
    return Response.json(
      { error: "AI Advisor could not reach the model service." },
      { status: 502 },
    );
  }
}
