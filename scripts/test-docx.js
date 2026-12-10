const fs = require('node:fs');
const path = require('node:path');
const assert = require('node:assert');
const sharp = require('sharp');
const { buildReportDocx } = require('../src/docxBuilder');
const { preprocessScreenshots } = require('../src/imagePreprocessor');
const { extractTextFromDocx } = require('../src/sourceExtractor');
const db = require('../src/db');

/**
 * Renders a crisp realistic 960x500 screenshot via sharp SVG so the sample .docx looks 100% like a real student lab!
 */
async function createRealisticScreenshot(outPath, titleBar, lines, darkTheme = true) {
  const bg = darkTheme ? '#0c0c0c' : '#f8fafc';
  const headerBg = darkTheme ? '#1e293b' : '#e2e8f0';
  const textColor = darkTheme ? '#e2e8f0' : '#0f172a';
  const accentColor = darkTheme ? '#38bdf8' : '#2563eb';

  const escSvg = (s) =>
    String(s)
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;');

  const linesSvg = lines
    .map(
      (line, idx) =>
        `<text x="28" y="${96 + idx * 30}" fill="${
          idx === 0 ? accentColor : textColor
        }" font-family="Consolas, monospace" font-size="19">${escSvg(line)}</text>`
    )
    .join('\n');

  const svg = `
  <svg width="960" height="460" xmlns="http://www.w3.org/2000/svg">
    <rect width="960" height="460" rx="10" fill="${bg}" stroke="#475569" stroke-width="2"/>
    <rect width="960" height="44" rx="8" fill="${headerBg}"/>
    <circle cx="24" cy="22" r="7" fill="#ef4444"/>
    <circle cx="46" cy="22" r="7" fill="#f59e0b"/>
    <circle cx="68" cy="22" r="7" fill="#10b981"/>
    <text x="96" y="28" fill="${textColor}" font-family="Segoe UI, Arial, sans-serif" font-size="16" font-weight="bold">${escSvg(
    titleBar
  )}</text>
    ${linesSvg}
  </svg>`;

  await sharp(Buffer.from(svg)).png().toFile(outPath);
}

async function runTests() {
  const outDir = path.join(__dirname, '..', 'generated');
  if (!fs.existsSync(outDir)) fs.mkdirSync(outDir, { recursive: true });

  const raw1 = path.join(outDir, '_raw_shot1.png');
  const raw2 = path.join(outDir, '_raw_shot2.png');
  const raw3 = path.join(outDir, '_raw_shot3.png');

  await createRealisticScreenshot(
    raw1,
    'Проводник — C:\\Users\\Student\\source\\repos\\Laba5',
    [
      'Имя файла                 Дата изменения       Тип',
      '------------------------------------------------------------------',
      '[Папка] Laba5             08.11.2026 17:38     Папка с файлами',
      '[Папка] x64               08.11.2026 17:38     Сборка Debug x64',
      'Laba5.c                   08.11.2026 18:05     Исходный файл C',
      'Laba5.sln                 08.11.2026 17:27     Visual Studio Solution',
      'mas1                      08.11.2026 18:07     Выходной файл данных (31 байт)',
    ],
    false
  );

  await createRealisticScreenshot(
    raw2,
    'Microsoft Visual Studio Debug Console — Задание №1 (Массив и сумма)',
    [
      'Напиши 10 чисел в массив: 1',
      '2  3  4  5  6  7  8  9  1',
      'Массив успешно создан и записан в поток mas1!',
      '',
      'Содержимое текстового файла mas1:',
      '1 2 3 4 5 6 7 8 9 1 Result  46',
      '',
      'C:\\Users\\Student\\source\\repos\\Laba5\\x64\\Debug\\Laba5.exe (код завершения 0)',
    ],
    true
  );

  await createRealisticScreenshot(
    raw3,
    'Microsoft Visual Studio Debug Console — Задание №2 (Структура Book + fseek)',
    [
      'Кол-во записей в бинарном файле: 2',
      '[1] Автор: Керниган Б. | Название: Язык программирования Си | Издание: Вильямс | Год: 2020',
      '[2] Автор: Таненбаум Э. | Название: Современные ОС | Издание: Питер | Год: 2021',
      '',
      'Номер записи для изменения (fseek + r+b): 1 -> Запись №1 успешно обновлена!',
      '[1] Автор: Страуструп Б. | Название: Язык C++ | Издание: Бином | Год: 2022',
      'Введите автора для подсчёта книг: Таненбаум Э.',
      'Найдено книг указанного автора: 1',
    ],
    true
  );

  // 1. Test 1280px JPEG Pre-processing (img_1.jpg, img_2.jpg, img_3.jpg)
  const prep = await preprocessScreenshots(
    [{ path: raw1 }, { path: raw2 }, { path: raw3 }],
    'demo_kai_laba5_visual',
    [
      'Структура проекта Laba5 и созданный файл mas1 в проводнике',
      'Консольный ввод 10 элементов массива и проверка суммы Result = 46',
      'Работа с бинарным файлом структур Book и произвольным доступом fseek',
    ]
  );

  assert.strictEqual(prep.items.length, 3);
  assert.strictEqual(prep.items[0].fileId, 'img_1.jpg');
  assert(fs.existsSync(prep.items[0].filePath));

  // 2. Build a genuinely rich, A+ quality Word (.docx) Report with Structured Blocks, 3 real JPEGs, 2 GOST Tables, and C code!
  const richReportBlocks = [
    {
      id: 'b_1',
      type: 'paragraph',
      label: 'Цель работы:',
      text: 'Приобрести устойчивые практические навыки организации стандартного последовательного файлового ввода-вывода и произвольного доступа к типизированным бинарным файлам в языке программирования C.',
    },
    {
      id: 'b_2',
      type: 'heading',
      level: 1,
      text: '1. Постановка задачи и теоретические основы',
    },
    {
      id: 'b_3',
      type: 'paragraph',
      text: 'В рамках лабораторной работы № 5 требуется разработать два программных модуля на языке C. В первом задании реализуется ввод целочисленного массива из 10 элементов с клавиатуры, вычисление суммы элементов и форматированная запись исходного массива и итоговой суммы в текстовый файл с использованием функций `fopen_s` и `fprintf`. Во втором задании проектируется пользовательская структура `struct Book`, обеспечивается сохранение динамического массива записей в бинарный файл (`fwrite`), прямое позиционирование к выбранной записи по её порядковому номеру через `fseek` для модификации на месте в режиме `"r+b"`, а также подсчёт количества книг заданного автора.',
    },
    {
      id: 'b_4',
      type: 'table',
      category: 'comparison',
      caption: 'Таблица 1 — Сравнительная характеристика текстовых и бинарных файлов в языке C',
      headers: ['Критерий сравнения', 'Текстовый поток ("w", "r")', 'Бинарный поток ("wb", "rb", "r+b")'],
      rows: [
        ['Способ представления чисел', 'Символьные строки ASCII переменной длины', 'Фиксированный машинный образ ( например, 4 байта для int )'],
        ['Преобразование переводов строк', 'Автоматическая трансляция \\n <-> \\r\\n в ОС Windows', 'Отсутствует, побайтовая точность хранения'],
        ['Произвольный доступ к N-й записи', 'Требует последовательного чтения с начала файла', 'Выполняется за O(1) вызовом fseek(fb, (n-1)*sizeof(Book), SEEK_SET)'],
        ['Основные функции стандартной библиотеки', 'fprintf, fscanf_s, fgets, fputs', 'fwrite, fread, fseek, ftell'],
      ],
    },
    {
      id: 'b_5',
      type: 'heading',
      level: 1,
      text: '2. Ход выполнения работы и анализ результатов',
    },
    {
      id: 'b_6',
      type: 'paragraph',
      text: 'В среде разработки Microsoft Visual Studio было создано решение `Laba5.sln` и исходный файл `Laba5.c`. После компиляции и первого запуска программы в рабочей директории проекта автоматически сформировался выходной файл данных `mas1`, содержащий результаты работы файлового потока (см. рисунок 1).',
    },
    {
      id: 'b_7',
      type: 'image_insert',
      file: 'img_1.jpg',
      caption: 'Структура файлов проекта Laba5 и сформированный файл данных mas1',
    },
    {
      id: 'b_8',
      type: 'paragraph',
      text: 'На следующем этапе проведена проверка первого задания. В консольном окне последовательно введены 10 целых чисел: `1, 2, 3, 4, 5, 6, 7, 8, 9, 1`. Программа корректно открыла поток в режиме записи, сохранила все элементы через пробел и дописала контрольную сумму `Result 46`, после чего закрыла дескриптор функцией `fclose` (рисунок 2).',
    },
    {
      id: 'b_9',
      type: 'image_insert',
      file: 'img_2.jpg',
      caption: 'Консольный ввод элементов массива и верификация записанной суммы в файле mas1',
    },
    {
      id: 'b_10',
      type: 'paragraph',
      text: 'Для выполнения второго задания выделен динамический буфер через `malloc(a * sizeof(struct Book))` с последующим освобождением памяти `free`. Размер файла и число записей определяются перемещением указателя в конец потока `fseek(fb, 0, SEEK_END)` и делением позиции `ftell(fb)` на `sizeof(struct Book)`. Модификация конкретной карточки книги без перезаписи всего файла выполнена открытием потока в режиме `"r+b"` и точечным смещением указателя на `(n - 1) * sizeof(struct Book)` байт от начала файла (рисунок 3).',
    },
    {
      id: 'b_11',
      type: 'image_insert',
      file: 'img_3.jpg',
      caption: 'Тестирование чтения, модификации записи по номеру и фильтрации по автору в бинарном файле',
    },
    {
      id: 'b_12',
      type: 'table',
      category: 'test_results',
      caption: 'Таблица 2 — Результаты функционального тестирования программных модулей',
      headers: ['№ теста', 'Проверяемая операция', 'Входные данные', 'Ожидаемый результат', 'Статус'],
      rows: [
        ['1', 'Запись массива и расчёт суммы', 'Числа: 1, 2, 3, 4, 5, 6, 7, 8, 9, 1', 'Строка "1..1 Result 46" в файле mas1', 'Успешно'],
        ['2', 'Определение числа записей через ftell', 'Бинарный файл из 2 структур Book', 'Кол-во записей = 2', 'Успешно'],
        ['3', 'Изменение записи №1 на месте (r+b)', 'Новый автор: Страуструп Б., Год: 2022', 'Запись №1 обновлена, запись №2 не затронута', 'Успешно'],
        ['4', 'Обработка несуществующего индекса', 'Номер записи для чтения: 99', 'Вывод сообщения "Записи №99 нет" без сбоя', 'Успешно'],
        ['5', 'Поиск количества книг по фамилии автора', 'Автор: "Таненбаум Э."', 'Возвращено значение 1', 'Успешно'],
      ],
    },
    {
      id: 'b_13',
      type: 'heading',
      level: 1,
      text: '3. Листинг программного кода',
    },
    {
      id: 'b_14',
      type: 'code_block',
      title: 'Задание 1. Форматированный вывод массива и суммы в текстовый файл:',
      language: 'c',
      code: `#include <stdio.h>\n#include <locale.h>\n\nint main(void) {\n    setlocale(LC_ALL, "");\n    FILE* f = NULL;\n    int mas[10];\n    int sum = 0;\n\n    printf("Напиши 10 чисел в массив:\\n");\n    if (fopen_s(&f, "mas1", "w") != 0) {\n        printf("Ошибка открытия файла\\n");\n        return 1;\n    }\n    for (int i = 0; i < 10; i++) {\n        scanf_s("%d", &mas[i]);\n        sum += mas[i];\n        fprintf(f, "%d ", mas[i]);\n    }\n    fprintf(f, "Result  %d\\n", sum);\n    fclose(f);\n    printf("Массив создан\\n");\n    return 0;\n}`,
    },
    {
      id: 'b_15',
      type: 'code_block',
      title: 'Задание 2. Произвольный доступ к структурам Book в бинарном файле:',
      language: 'c',
      code: `#include <stdio.h>\n#include <stdlib.h>\n#include <string.h>\n\nstruct Book {\n    char Aut[50];\n    char title[50];\n    char Publ[50];\n    int year_book;\n};\n\nint readByNum(int n, struct Book* out) {\n    FILE* fb = NULL;\n    if (n < 1 || fopen_s(&fb, "mas1", "rb") != 0) return 0;\n    if (fseek(fb, (long)(n - 1) * sizeof(struct Book), SEEK_SET) != 0 ||\n        fread(out, sizeof(struct Book), 1, fb) != 1) {\n        fclose(fb);\n        return 0;\n    }\n    fclose(fb);\n    return 1;\n}`,
    },
    {
      id: 'b_16',
      type: 'paragraph',
      label: 'Вывод:',
      text: 'В ходе выполнения лабораторной работы № 5 были изучены и практически опробованы механизмы последовательного и произвольного доступа к файлам в языке C. Реализована запись расчётных данных массива в текстовый поток, а также создана система управления записями фиксированной длины `struct Book` в бинарном файле с поддержкой прямого позиционирования через `fseek` и `ftell` без необходимости полной перезаписи файла.',
    },
  ];

  const visualDocxBuf = await buildReportDocx({
    titleData: {
      university:
        '«Казанский национальный исследовательский технический университет им. А.Н. Туполева-КАИ»\n(КНИТУ-КАИ)',
      faculty: 'Колледж информационных технологий «КИТ»',
      subject: 'Системное программирование',
      workType: 'Лабораторная работа № 5',
      topic: 'Работа с файлами',
      studentName: 'Хаметов Н.Ф.',
      studentGroup: '4333',
      teacherName: 'Григорьева В.В.',
      city: 'Казань',
      year: 2026,
    },
    mediaDir: prep.mediaDir,
    reportData: { blocks: richReportBlocks },
  });

  const outVisualReport = path.join(outDir, 'Пример_Отчет_КАИ_Лаба5_Полный_с_Таблицами_и_Скринами.docx');
  fs.writeFileSync(outVisualReport, visualDocxBuf);
  assert(visualDocxBuf.length > 60000, `Expected rich report with 3 JPEGs & 2 tables > 60KB, got ${visualDocxBuf.length}`);

  const extracted = await extractTextFromDocx(outVisualReport);
  assert(extracted.includes('Таблица 1 — Сравнительная характеристика'), 'GOST Table 1 must be present');
  assert(extracted.includes('Таблица 2 — Результаты функционального тестирования'), 'GOST Table 2 must be present');
  assert(extracted.includes('Рисунок 1 — Структура файлов проекта'), 'Figure 1 caption must be present');
  assert(extracted.includes('Рисунок 3 — Тестирование чтения'), 'Figure 3 caption must be present');

  // 3. Verify Hourly Revision Limits State Machine:
  //    - Hour 1 (t = 0..59 min): 5 free revisions allowed, 6th blocked (needs 1 Star)
  //    - Hour 2+ (t = +65 min): limit becomes 2 free revisions per hour! 2 allowed, 3rd blocked -> paying 1 Star unlocks immediately!
  const t0 = Date.now();
  const uid = `rev_tester_${t0}`;
  db.upsertUser({ tgId: uid, firstName: 'Тестер Правок' });
  const testOrder = db.createOrder({
    tgId: uid,
    kind: 'report',
    title: 'Тестовый отчёт',
    fullPath: outVisualReport,
    reportState: { reportData: { blocks: richReportBlocks } },
    nowMs: t0,
  });

  // First hour: 5 free revisions must succeed
  for (let i = 1; i <= 5; i++) {
    const res = db.consumeAndRecordRevision({
      tgId: uid,
      orderId: testOrder.id,
      instruction: `Правка первого часа №${i}`,
      isAdmin: false,
      nowMs: t0 + i * 60 * 1000,
    });
    assert.strictEqual(res.ok, true, `1st-hour revision #${i} should be free`);
    assert.strictEqual(res.method, 'free_hourly');
  }

  // 6th revision in 1st hour must be blocked and request 1 Star!
  const sixthInHour1 = db.consumeAndRecordRevision({
    tgId: uid,
    orderId: testOrder.id,
    instruction: 'Шестая правка в первый час',
    isAdmin: false,
    nowMs: t0 + 15 * 60 * 1000,
  });
  assert.strictEqual(sixthInHour1.ok, false, '6th revision in 1st hour must hit limit');
  assert.strictEqual(sixthInHour1.status.method, 'need_1_star');

  // Fast-forward to Hour 2 (t0 + 75 minutes, so all Hour-1 revisions are >60m old AND order is >60m old):
  // Now maxFreePerHour MUST drop from 5 to 2!
  const tHour2 = t0 + 75 * 60 * 1000;
  const qHour2Start = db.getRevisionQuotaStatus(uid, testOrder.id, false, tHour2);
  assert.strictEqual(qHour2Start.isFirstHour, false);
  assert.strictEqual(qHour2Start.maxFreePerHour, 2, 'After 1st hour, free hourly limit must be 2/hr');
  assert.strictEqual(qHour2Start.remainingFree, 2);

  // 2 free revisions in Hour 2 succeed:
  assert.strictEqual(
    db.consumeAndRecordRevision({ tgId: uid, orderId: testOrder.id, nowMs: tHour2 + 1000 }).ok,
    true
  );
  assert.strictEqual(
    db.consumeAndRecordRevision({ tgId: uid, orderId: testOrder.id, nowMs: tHour2 + 2000 }).ok,
    true
  );

  // 3rd revision in Hour 2 is blocked (needs 1 Star):
  const thirdInHour2 = db.consumeAndRecordRevision({
    tgId: uid,
    orderId: testOrder.id,
    nowMs: tHour2 + 3000,
  });
  assert.strictEqual(thirdInHour2.ok, false, '3rd revision in Hour 2 must require 1 Star');

  // User buys 1 revision for 1 Star -> immediately unlocks!
  db.addPaidRevisionCredits(uid, 1);
  const paidRev = db.consumeAndRecordRevision({
    tgId: uid,
    orderId: testOrder.id,
    nowMs: tHour2 + 4000,
  });
  assert.strictEqual(paidRev.ok, true, '1-Star paid revision must succeed immediately');
  assert.strictEqual(paidRev.method, 'paid_credit');

  fs.unlinkSync(raw1);
  fs.unlinkSync(raw2);
  fs.unlinkSync(raw3);

  console.log('✅ Visual Report + GOST Tables + 5/hr -> 2/hr -> 1-Star Revision tests passed!');
  console.log(`   -> ${outVisualReport} (${Math.round(visualDocxBuf.length / 1024)} KB)`);
}

runTests().catch((err) => {
  console.error('❌ Test failed:', err);
  process.exit(1);
});
