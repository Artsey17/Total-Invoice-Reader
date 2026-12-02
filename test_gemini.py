
import os
from dotenv import load_dotenv
from google import genai
from google.genai import errors

load_dotenv()

api_key = os.getenv("GEMINI_API_KEY")
model = os.getenv("GEMINI_MODEL")

if not api_key:
    raise ValueError("API key tidak ditemukan.")

if not model:
    raise ValueError("Model belum dikonfigurasi.")

print("Testing Gemini API...")
print("Model:", model)

try:
    client = genai.Client(api_key=api_key)

    response = client.models.generate_content(
        model=model,
        contents=(
            "Explain what a PDF summarizer does "
            "in three short sentences."
        )
    )

    print("\nAPI CONNECTION SUCCESSFUL")
    print(response.text)

except errors.APIError as e:
    print("\nGEMINI API ERROR")
    print("Status code:", e.code)
    print("Details:", e.message)

except Exception as e:
    print("\nCONNECTION OR CLIENT ERROR")
    print(type(e).__name__)
    print(str(e))
