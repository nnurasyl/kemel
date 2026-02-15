"""
Kemel AI — standalone test script
==================================
Run this to verify your Ollama + LLaMA setup works correctly.

Setup:
  1. Install Ollama:  https://ollama.ai
  2. Pull the model:  ollama pull llama3.1
  3. Start server:    ollama serve
  4. Run this script: python doc_ai.py
"""

import requests
import sys

OLLAMA_URL   = 'http://localhost:11434/api/generate'
OLLAMA_MODEL = 'llama3.1'


def generate_document(from_name: str, to_name: str, doc_type: str, context: str) -> str:
    """Generate a formal document using Kemel AI (Ollama + LLaMA)."""
    from datetime import datetime
    now = datetime.now().strftime('%d.%m.%Y %H:%M')

    prompt = (
        f'Ты — юридический помощник Kemel AI. Составь {doc_type} '
        f'между "{from_name}" и "{to_name}".\n'
        f'Условия: {context}.\nДата: {now}.\n'
        'Текст должен быть формальным и подходить для официального документа. '
        'Внизу место для подписи. Только текст документа без комментариев.'
    )

    try:
        res = requests.post(OLLAMA_URL, json={
            'model': OLLAMA_MODEL,
            'prompt': prompt,
            'stream': False
        }, timeout=120)
        data = res.json()
        return data.get('response', '').strip()
    except requests.ConnectionError:
        return '[ОШИБКА] Ollama не запущен. Запустите: ollama serve'
    except Exception as e:
        return f'[ОШИБКА] {e}'


def review_document(content: str) -> str:
    """AI audit of a document — returns review notes and score."""
    prompt = (
        'Ты — ИИ-аудитор системы Kemel. Проверь документ:\n\n'
        f'{content}\n\n'
        'Дай оценку надёжности от 0 до 100 и конкретные замечания.\n'
        'Формат:\nОЦЕНКА: X\nЗАМЕЧАНИЯ: ...'
    )

    try:
        res = requests.post(OLLAMA_URL, json={
            'model': OLLAMA_MODEL,
            'prompt': prompt,
            'stream': False
        }, timeout=120)
        data = res.json()
        return data.get('response', '').strip()
    except requests.ConnectionError:
        return '[ОШИБКА] Ollama не запущен. Запустите: ollama serve'
    except Exception as e:
        return f'[ОШИБКА] {e}'


# ──────────── Interactive test ────────────
if __name__ == '__main__':
    print('=' * 50)
    print('  Kemel AI — Тест генерации документов')
    print('=' * 50)
    print()

    # Quick connectivity check
    print('[1/3] Проверка подключения к Ollama...')
    try:
        r = requests.get('http://localhost:11434/api/tags', timeout=5)
        models = [m['name'] for m in r.json().get('models', [])]
        print(f'  ✅ Ollama работает. Модели: {", ".join(models) if models else "нет моделей"}')
        if not any('llama3.1' in m for m in models):
            print(f'  ⚠️  Модель {OLLAMA_MODEL} не найдена. Запустите: ollama pull {OLLAMA_MODEL}')
            sys.exit(1)
    except requests.ConnectionError:
        print('  ❌ Ollama не запущен! Запустите: ollama serve')
        sys.exit(1)

    # Generate test document
    print()
    print('[2/3] Генерация тестового документа...')
    text = generate_document(
        from_name='ИП Нурасыл',
        to_name='ТОО АгроПрогресс',
        doc_type='договор на поставку',
        context='Поставка 500 тонн зерна с мая по октябрь 2026, Алматы'
    )
    print()
    print(text)
    print()

    # AI review
    print('[3/3] ИИ-аудит документа...')
    review = review_document(text)
    print()
    print(review)
    print()
    print('=' * 50)
    print('  Тест завершён. Kemel AI готов к работе!')
    print('=' * 50)
