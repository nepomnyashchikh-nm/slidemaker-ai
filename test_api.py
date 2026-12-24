# -*- coding: utf-8 -*-
import os
from openai import OpenAI

API_KEY = os.environ.get("CLOUDRU_API_KEY")
if not API_KEY:
    print("ОШИБКА: переменная CLOUDRU_API_KEY не найдена.")
    raise SystemExit(1)

BASE_URL = "https://foundation-models.api.cloud.ru/v1"
client = OpenAI(api_key=API_KEY, base_url=BASE_URL)

print("Отправляю тестовый запрос...")
try:
    response = client.chat.completions.create(
        model="GigaChat-2-Max",
        messages=[
            {"role": "user", "content": "Привет! Ответь одним предложением: какая ты модель?"}
        ],
        max_tokens=100,
    )
    print("ОТВЕТ:")
    print(response.choices[0].message.content)
except Exception as e:
    print("ОШИБКА при запросе:")
    print(type(e).__name__, e)