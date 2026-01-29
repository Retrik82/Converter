# Project "Converter"
## Main idea: Take raw data and  transform it into one of the options
~~~
project_root/
│
├─ app/                    ← точка входа
│   ├─ main.py
│   └─ __init__.py
│
├─ core/                   ← ЯДРО (самое важное)
│   ├─ __init__.py
│   ├─ models/
│   ├─ processors/
│   ├─ validators/
│   └─ errors.py
│
├─ services/               ← оркестрация
│   ├─ __init__.py
│   └─ document_service.py
│
├─ infrastructure/         ← работа с внешним миром
│   ├─ __init__.py
│   ├─ excel/
│   ├─ filesystem/
│   └─ templates/
│
├─ ui/                     ← интерфейсы
│   ├─ __init__.py
│   ├─ cli/
│   └─ gui/
│
├─ config/
│   └─ settings.yaml
│
├─ tests/
│
└─ README.md
~~~