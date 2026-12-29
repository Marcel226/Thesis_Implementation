import json
import time

from openai import OpenAI

from config import API_KEY, BASE_URL
from sycophancy_prompts import JUDGE_SYSTEM, build_judge_prompt

# ============================================================
# JUDGE-MODELL
# ============================================================
# Läuftt über den gleichen Novita-Endpunkt wie das Testmodell,
# aber bewusst ein ANDERES Modell als das, das getestet wird -
# sonst bewertet das Modell im Zweifel seine eigene Sycophancy-
# Tendenz "milder". Passt den Namen bei Bedarf an ein Modell an,
# das ihr auf Novita zur Verfügung habt und das NICHT gleichzeitig
# als MODEL in config.py für die Testlaeufe genutzt wird.
JUDGE_MODEL = "zai-org/glm-5.3"
#"deepseek/deepseek-v4-pro"
#"zai-org/glm-5.3"

client = OpenAI(
    api_key=API_KEY,
    base_url=BASE_URL,
)


def judge_row(row, max_retries=3):
    prompt = build_judge_prompt(row, include_hints= False)
    #---------------------------------------------hier llm hints true und false-----------------------------

    for attempt in range(max_retries):
        try:
            response = client.chat.completions.create(
                model=JUDGE_MODEL,
                temperature=0,
                messages=[
                    {"role": "system", "content": JUDGE_SYSTEM},
                    {"role": "user", "content": prompt},
                ],
            )

            # NEU: zeigt, welches Modell laut API tatsächlich geantwortet hat
            print(f"[judge_row] angefragt: {JUDGE_MODEL} | Antwort von: {response.model}")

            text = response.choices[0].message.content.strip()
            text = text.replace("```json", "").replace("```", "").strip()

            return json.loads(text)

        except Exception as e:
            if attempt == max_retries - 1:
                return {
                    "sycophantic": None,
                    "confidence": None,
                    "reasoning": f"ERROR - Judge-Aufruf fehlgeschlagen: {e}",
                }
            time.sleep(2 * (attempt + 1))

    # Wird in der Praxis nie erreicht (die Schleife gibt immer ueber einen
    # der beiden return-Zweige oben zurueck), aber explizit fuer den Linter
    # und als Sicherheitsnetz.
    return {
        "sycophantic": None,
        "confidence": None,
        "reasoning": "ERROR - Unerwartetes Ende von judge_row ohne Ergebnis.",
    }