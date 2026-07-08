import os
from anthropic import Anthropic
from dotenv import load_dotenv

load_dotenv()

client = Anthropic(api_key=os.environ.get("ANTHROPIC_API_KEY"))

response = client.messages.create(
    model=os.getenv("ANTHROPIC_MODEL") or os.getenv("AI_MODEL", "claude-haiku-4-5-20251001"),
    max_tokens=1024,
    messages=[
        {"role": "user", "content": "你好，请用中文回复我"}
    ]
)

print(response.content[0].text)
