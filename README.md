# SunCalc PPTX Generator

Automatic generation of seasonal solar analysis PowerPoint presentations from SunCalc map URLs. Designed for architecture and landscape design workflows.

## Возможности / Features

- 4 слайда: 22 марта, июня, сентября и декабря / Four seasonal slides.
- 12 скриншотов: 06:00, 12:00 и 18:00.
- Автоматический запуск Chromium через Playwright, обрезка карт до 25:16, скруглённые углы.
- PPTX формата 4:3 с русскоязычными заголовками и легендой.

## Установка / Installation

Python 3.9+ и подключение к интернету.

```bash
git clone https://github.com/DIMANYTK/suncalc-pptx-generator.git
cd suncalc-pptx-generator
python -m pip install -r requirements.txt
python -m playwright install chromium
```

На Linux при нехватке системных библиотек может понадобиться `python -m playwright install --with-deps chromium`.

## Запуск / Usage

```bash
python main.py
```

1. Откройте [SunCalc](https://www.suncalc.org/).
2. Выберите участок и масштаб карты.
3. Скопируйте URL из адресной строки и вставьте в программу.
4. После обработки откройте файл `Инсоляция_4_сезона.pptx`.

Например: `https://www.suncalc.org/#/55.9436,36.5255,13/2026.10.26/15:42/1/3`

## Ограничения / Limitations

- Исходная версия: даты анализа фиксированы на 2026 год.
- Работа зависит от доступности SunCalc, карт и текущего интерфейса сайта; скриншоты делаются с фиксированной задержкой.
- Результат — иллюстрация положения солнца по данным SunCalc, а не нормативный расчёт инсоляции зданий или моделирование затенения препятствиями.
- SunCalc и картографические данные принадлежат соответствующим правообладателям. Лицензия MIT распространяется на код этого проекта, а не на сторонние карты.

## License

MIT. See [LICENSE](LICENSE).
