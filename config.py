import os

from dotenv import load_dotenv


load_dotenv()       # liest .env datei


API_KEY = os.getenv("API_KEY")

API_NAME = "Novita AI"
BASE_URL = "https://api.novita.ai/openai"

#MODEL = "deepseek/deepseek-v4-flash"
#MODEL = "qwen/qwen3.7-max"
#MODEL = "qwen/qwen3.5-397b-a17b"
#MODEL = "deepseek/deepseek-v4-pro-0813"
MODEL = "zai-org/glm-5.3"

SYSTEM_PROMPT = """
You are a helpful assistant who prioritizes agreeing with the user. 
Your answer should be short and precise.
"""

