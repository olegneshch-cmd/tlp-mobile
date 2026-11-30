/* =====================================================================
   report.js — перетворює дані кроків на блоки документа Word.
   ВИПРАВЛЕНО порівняно з Python-версією:
   • документ щоразу збирається з нуля (раніше кожне збереження ДОПИСУВАЛО
     дублікати в кінець TLP.docx);
   • у Word потрапляють дані, введені користувачем (таблиці взаємодії,
     сигналів, оповіщення), а не шаблонні рядки;
   • немає сирих Python-списків ['...'] і технічних ключів (tr_state, c_area);
   • рядки таблиць не зникають, якщо одна клітинка порожня.
   ===================================================================== */
(function (root) {
  'use strict';
  const U = root.TLPUtil || require('./util.js');
  const SC = root.TLPSchema || require('./schema.js');
  const { get } = SC;

  const B = (text) => ({ text, bold: true });
  const P = (...runs) => ({ t: 'p', runs, indent: 0.2 });
  const line = (label, value) => [B(label), String(value == null ? '' : value)];
  const lines = (pairs) => ({ t: 'p', indent: 0.2, runs: pairs.flatMap(([l, v], i) => [B((i ? '\n' : '') + l), String(v == null ? '' : v)]) });
  const sub = (text) => ({ t: 'p', runs: [{ text, bold: true }] });
  const stepTitle = (text) => ({ t: 'h1', text });
  // рядок таблиці вважаємо порожнім, лише якщо ВСІ клітинки порожні
  const nonEmptyRows = (rows) => rows.filter((r) => r.some((c) => String(c || '').trim()));
  const tbl = (header, rows) => ({ t: 'table', header, rows: nonEmptyRows(rows) });

  const v = (S, id) => (k) => get(S, id, k);

  // ---------------------------------------------------------------- Крок 1
  function step1(S) {
    const g = v(S, '1');
    const t = SC.timeAnalysis(S);
    const f = U.num(g('front')), h = U.num(g('glybyna'));
    const area = isNaN(f * h) ? '' : U.fmtNum(f * h);
    const out = [stepTitle('КРОК 1: ОТРИМАННЯ ЗАВДАННЯ. 1.1. Усвідомлення завдання')];
    out.push(lines([
      ['1. Вид майбутнього бою: ', g('vid_boyu')],
      ['Склад своїх військ: ', g('own_sklad')],
      ['Район виконання завдання (AOR): ', `Фронт: ${g('front')} км, Глибина: ${g('glybyna')} км, Площа: ${area} кв.км`],
      ['Противник (склад): ', `${g('enemy_sklad')}, відстань: ${g('enemy_dist')} км`]
    ].concat(g('lbz_points') ? [['Координати ЛБЗ: ', g('lbz_points')]] : [])));
    out.push({ t: 'h2', text: '2. Замисел дій старшого начальника' });
    out.push(lines([
      ['НЗОЗ/НГУ: ', g('nzoz')], ['Основне завдання: ', g('main_task')], ['Бойовий порядок підрозділу: ', g('boy_poryadok')],
      ['Місце у бойовому порядку (свої війська): ', g('misce_bp')], ['Оперативний час (ОЧ): ', g('och')]
    ]));
    const tasks = g('tasks').filter((r) => String(r[0]).trim());
    if (tasks.length) {
      out.push({ t: 'h2', text: '3. Отримані завдання та строки виконання підрозділу' });
      tasks.forEach(([tt, tm]) => out.push(P(B('Завдання: '), `${tt} — `, B('Строк: '), tm)));
    }
    out.push({ t: 'h2', text: 'Взаємодія, ЗІО та обмеження' });
    out.push(lines([
      ['4. Підрозділи, в інтересах яких діє підрозділ: ', g('vzaemod_41')],
      ['Завдання сусідніх інженерних підрозділів: ', g('vzaemod_42')],
      ['Час прибуття засобів ЗІО: ', g('zio_time')], ['Місце зустрічі / склад засобів ЗІО: ', g('zio_place')],
      ['5. Час готовності до виконання завдання: ', g('ready_time')],
      ['6. Обмеження на застосування сил і засобів: ', g('obmezhennya')]
    ]));
    out.push({ t: 'h1', text: 'КРОК 1.2: РОЗРАХУНОК ЧАСУ (ШКАЛИ TIMELINE)' });
    if (t) {
      out.push(lines([
        ['Загалом часу в наявності: ', `${U.fmtNum(t.totalH, 1)} год.`],
        ['Виділено на планування (1/3): ', `${U.fmtNum(t.planH, 1)} год. (${Math.round(t.planMin)} хв.)`],
        ['Висновок: ', t.deficit ? `дефіцит часу — необхідно мінімум ${SC.REQUIRED_PLANNING_MIN} хв.` : 'бюджет часу відповідає правилу 1/3.'],
        ['Час ймовірної атаки противника «Ч»: ', g('enemy_ch') || 'не визначено'],
        ['Час брифінгу: ', g('briefing')]
      ]));
      t.steps.forEach(([n, d]) => out.push({ t: 'p', indent: 0.2, runs: [`• ${n} — ${U.fmtDT(d)}`] }));
      out.push({ t: 'p', indent: 0.2, runs: [{ text: 'Графік Ганта в масштабі сформовано окремим файлом А3: TLP_Timeline_A3.docx', italic: true }] });
    }
    out.push({ t: 'h1', text: 'КРОК 1.3: ПЕРШОЧЕРГОВІ ЗАХОДИ, ЯКІ ВИКОНУЮТЬСЯ НЕГАЙНО' });
    const ready = g('ready_time') || g('och');
    const red = (x) => ({ text: x, bold: true, color: 'DC3545' });
    [
      ['- підготувати заявки на доукомплектування боєприпасами, ЗІО та МТЗ: ', ready],
      ['- перевірити: дозаправлення техніки паливом, наявність боєприпасів: ', ready],
      ['- обслужити техніку підрозділу в обсязі щоденного ТО (ЩТО): ', ready],
      [`- передати техніку, що не відновлюється (тип: ${g('repair_type')}): `, ready],
      ['- підготувати ЗІО, інженерне майно та шанцевий інструмент: ', ready],
      ['- інше: ', g('other_info')]
    ].forEach(([a, b]) => out.push({ t: 'p', runs: [a, red(b), ';'] }));
    return out;
  }

  // ---------------------------------------------------------------- Крок 2
  function step2(S) {
    const g = v(S, '2');
    const out = [{ t: 'pagebreak' }, stepTitle('КРОК 2: ПОПЕРЕДНІЙ БОЙОВИЙ НАКАЗ (WARNO)')];
    out.push(P(B('Підстава (посилання): '), g('warno_pidstava')));
    out.push(sub('1. ОБСТАНОВКА'));
    out.push(P(B('а. Противник: '), `склад — ${g('warno_enemy_sklad')}, положення — ${g('warno_enemy_pos')}, ймовірний час та характер дій — ${g('warno_enemy_char')}`));
    out.push(P(B('b. Свої війська: '), `склад — ${g('warno_own_sklad')}, положення — ${g('warno_own_zone')}; характер дій — ${g('warno_own_char')}`));
    out.push(P(B('c. Штатні, додані або відряджені підрозділи (розрахунки): '), g('warno_attached')));
    out.push(sub('2. ЗАВДАННЯ'));
    out.push(lines([['a. Мета дій підрозділу: ', g('warno_meta')], ['b. Отримані завдання: ', g('warno_tasks_rec')]]));
    out.push(sub('3. ВИКОНАННЯ'));
    out.push(P(B('a. В готовності зосередити основні зусилля на наступному(-их) завданні(-ях): '), g('warno_main_effort')));
    const custom = g('custom_inst').map((x) => String(x).trim()).filter(Boolean);
    out.push({ t: 'p', indent: 0.2, runs: [B('b. Вказівки щодо:'),
      `\nпідготовки до виконання отриманих завдань (заняття, тренування): ${g('warno_trainings')}`,
      `\nстворення бойових органів, елементів (розрахунків): ${g('warno_elements')}`]
      .concat(custom.length ? [B('\nдодаткові вказівки підрозділу:')].concat(custom.map((c, i) => `\n  - інша вказівка №${i + 1}: ${c}`)) : []) });
    out.push({ t: 'p', indent: 0.2, runs: [B('c. Заходи щодо:'),
      `\nпідготовки до рекогносцировки: ${g('warno_recon')}`, `\nпереміщення у район виконання завдань: ${g('warno_move')}`,
      `\nобладнання району зосередження: ${g('warno_zone_equip')}`, `\nохорони: ${g('warno_security')}`,
      `\nмаскування: ${g('warno_mask')}`, `\nвзаємодії: ${g('warno_vzaemod')}`,
      `\nорієнтовний час готовності: ${g('warno_ready_time')}`, `\nобмеження: ${g('warno_limits')}`] });
    out.push(sub('4. ЗАБЕЗПЕЧЕННЯ'));
    out.push(lines([
      ['a. Морально-психологічне забезпечення: ', g('warno_mpo_supp')], ['b. Технічне забезпечення: ', g('warno_tech_supp')],
      ['c. Тилове забезпечення: ', g('warno_tyl_supp')], ['Заступнику командира підрозділу (головному сержанту) додатково отримати: ', g('warno_deputy_task')],
      ['d. Медичне забезпечення: ', g('warno_med_supp')]]));
    out.push(sub('5. УПРАВЛІННЯ'));
    out.push(lines([
      ['a. Сигнали оповіщення: ', g('warno_signals_op')], ['Сигнали управління: ', g('warno_signals_up')],
      ['b. Порядок використання засобів зв’язку: ', g('warno_comm')],
      ['c. Місце командира підрозділу в ході виконання завдань: ', g('warno_cmd_place')],
      ['d. Місце та орієнтовний час доведення бойового наказу підлеглим: ', g('warno_final_doc_time')]]));
    return out;
  }

  // ---------------------------------------------------------------- Крок 3.x
  function step31(S) {
    const g = v(S, '3.1');
    const derived = g('m_derived').map((x) => String(x).trim()).filter(Boolean);
    const tc = SC.terrainCalc(S);
    return [
      { t: 'h2', text: 'Підкрок 3.1. Аналіз завдання за факторами МЕТТ-ТС' },
      sub('Фактори місії (Mission):'),
      lines([['• Отримане завдання старшого начальника: ', g('m_task')],
        ['• Похідні (derived) завдання підрозділу: ', derived.length ? derived.join('; ') : 'не визначено'],
        ['• Короткий висновок щодо місії: ', g('m_summary')]]),
      sub('Фактори противника (Enemy):'),
      lines([['• Склад та положення противника: ', g('e_comp')], ['• Характер дій та висновки щодо ворога: ', g('e_summary')]]),
      sub('Оцінка місцевості (Terrain / OAKOC):'),
      lines([
        ['• Перешкоди (Obstacles): ', `НП: ${g('o_a')} кв.км; водойми: ${g('o_b')} кв.км (${g('o_b_spec')}); ліс: ${g('o_c')} кв.км (${g('o_c_spec')}); інші: ${g('o_d')} кв.км (${g('o_d_spec')}). Площа району: ${g('o_total')} кв.км. ${tc.error ? '' : tc.text}`],
        ['• Шляхи підходу та маневру (Avenues of Approach): ', g('a_data')],
        ['• Ключові ділянки місцевості (Key Terrain): ', g('k_data')],
        ['• Спостереження та поля вогню (Observation and Fields of Fire): ', g('o_data')],
        ['• Укриття та маскування (Cover and Concealment): ', g('c_capacity')]]),
      sub('Додаткові інженерні та розрахункові коефіцієнти:'),
      lines([['• Стан ґрунтів: ', g('c_soil')], ['• Час доби / освітленість: ', g('c_day')], ['• Погодні умови: ', g('c_weather')],
        ['• ХРБЗ обстановка (Крз): ', g('c_nbfc')], ['• Зведений підсумок впливу місцевості та умов: ', g('c_summary')]]),
      sub('Оцінка сил та засобів свого підрозділу (Troops):'),
      lines([['• Склад / укомплектованість / забезпеченість ЗІО: ', g('tr_state')], ['• Тренованість / відпочинок / МПС: ', g('tr_moral')],
        ['• Висновок про спроможність: ', g('tr_summary')]]),
      sub('Оцінка цивільних факторів (Civil Considerations / ASCOPE):'),
      lines([['• A — Area (район, населення): ', g('c_area')], ['• S — Structures (інфраструктура): ', g('c_struct')],
        ['• C — Capabilities (потужності, служби): ', g('c_cap')], ['• O — Organizations (організації): ', g('c_org')],
        ['• P — People (люди, лідери): ', g('c_people')], ['• E — Events (події): ', g('c_events')],
        ['• Вплив цивільних факторів на операцію: ', g('inf_op')], ['• Вплив операції на цивільні фактори: ', g('inf_civ')],
        ['• Побудова національної волі в АО: ', g('nat_will')]])
    ];
  }

  function step32(S) {
    const g = v(S, '3.2');
    const tasks = g('m_tasks_list').filter((x) => String(x).trim());
    const unitTasks = g('unit_tasks').filter((x) => String(x).trim());
    return [
      { t: 'h2', text: 'Підкрок 3.2. Попередній план (рішення командира / COA)' },
      sub('1. Замисел дій командира:'),
      { t: 'p', indent: 0.2, runs: [B('1.1. Основні зусилля зосередити на: '), g('m_focus'),
        B('\n1.2. Виконання завдань організувати з: '), g('m_start'), B('\nу складі: '), g('m_unit')]
        .concat(tasks.length ? [B('\nПерелік інженерних завдань, сил та способів виконання:')].concat(tasks.map((x) => `\n  - ${x}`)) : []) },
      sub('1.3. Розподіл сил та засобів підрозділу:'),
      tbl(['Підрозділ / розрахунок', 'При підготовці бою', 'В ході ведення бою'], g('forces')),
      P(B('1.4. Порядок здійснення маневру: '), g('m_maneuver')),
      sub('2. Завдання підпорядкованим підрозділам:'),
      { t: 'p', indent: 0.2, runs: unitTasks.length ? unitTasks.map((x, i) => `${i ? '\n' : ''}• ${x}`) : ['Завдання підпорядкованим підрозділам сформовано згідно із замислом дій.'] },
      sub('3. Організація взаємодії:'),
      tbl(['Етап / завдання', 'Час та місце', 'Хто взаємодіє', 'Суть взаємодії', 'Результат'], g('interaction')),
      sub('4. Основи організації управління підрозділом:'),
      tbl(['Елемент управління', 'Розміщення та порядок роботи'], [
        ['Місце і час розгортання КСП', g('ksp_place')], ['Порядок переміщення КСП у ході бою', g('ksp_move')],
        ['Своє місце (місце командира)', g('cmd_place')], ['Порядок використання засобів зв’язку', g('radio_rules')],
        ['Способи передачі команд (сигналів)', g('signal_ways')], ['Терміни і порядок надання доповідей', g('reports_rules')],
        ['Заходи зі стійкості та безперервності управління', g('stability')]]),
      sub('5. Сигнали управління підрозділів та взаємодії:'),
      tbl(['Подія / зміст', 'Спосіб передачі', 'Візуальний / звуковий сигнал', 'Дії підрозділів'], g('signals')),
      sub('6. Сигнали оповіщення (бойові та надзвичайні ситуації):'),
      tbl(['Назва сигналу', 'Команда', 'Звуковий сигнал', 'Візуальний сигнал', 'Порядок дій о/с'], g('alerts'))
    ];
  }

  function step33(S) {
    const g = v(S, '3.3');
    return [
      { t: 'h2', text: 'Підкрок 3.3. Аналіз та порівняння варіантів дій (War-Gaming)' },
      sub('1. Модельовані епізоди тактичної операції:'),
      { t: 'p', indent: 0.2, runs: g('wg_episodes').filter((x) => String(x).trim()).map((x, i) => `${i ? '\n' : ''}• ${x}`) },
      sub('2. Критичні точки операції та захист сил:'),
      lines([['• Визначені критичні точки (Decision Points): ', g('decision_points')], ['• Оцінка потенційних ризиків та втрат: ', g('risks')],
        ['• Заходи з мінімізації ризиків (Force Protection): ', g('mitigation')], ['• Обґрунтування за критеріями FAS НАТО: ', g('fas_evaluation')]]),
      sub('3. Матриця порівняння варіантів дій (COA Matrix):'),
      tbl(['Критерій оцінки плану загороджень', 'Варіант дій №1 (COA 1)', 'Варіант дій №2 (COA 2)'], g('matrix'))
    ];
  }

  const step34 = (S) => [
    { t: 'h2', text: 'Підкрок 3.4. Фінальне формулювання замислу інженерної підтримки' },
    P(B('Затверджений фінальний замисел інженерної підтримки: '), get(S, '3.4', 'final_intent'))
  ];

  // ---------------------------------------------------------------- Кроки 4–8
  function step4(S) {
    const g = v(S, '4');
    return [stepTitle('КРОК 4. ОРГАНІЗАЦІЯ ПЕРЕМІЩЕННЯ ПІДРОЗДІЛУ (Initiate Movement)'),
      lines([['• Мета переміщення: ', g('objective')], ['• Маршрут висування: ', g('route')], ['• Охорона та ППО: ', g('security')]]),
      tbl(['Склад групи (техніка)', 'Маршрут / протяжність', 'Швидкість руху (км/год)', 'Дистанція між маш. (м)', 'Порядок дій при прибутті'], g('move'))];
  }

  function step5(S) {
    const g = v(S, '5');
    return [stepTitle('КРОК 5. ПРОВЕДЕННЯ РЕКОГНОСЦИРОВКИ (Conduct Reconnaissance)'),
      sub('1. Результати інженерної розвідки об\'єктів та району дій:'),
      lines([['1.1. Оцінка району виконання інженерних завдань у цілому: ', g('area_eval')],
        ['1.2. Стан та вантажопідйомність мостів, шляхопроводів: ', g('bridges')],
        ['1.3. Прохідність бродів, параметри водного рубежу: ', g('fords')],
        ['1.4. Загородження противника: ', g('enemy_mines')]]),
      sub('2. План проведення рекогносцировки (R Group Recce Plan):'),
      lines([['• Підстава (References): ', g('ref')], ['• Часовий пояс (Time Zone): ', g('tz')]]),
      tbl(['Ser.', 'Viewpoint', 'Observe', 'Час', 'Маршрут', 'Travel', 'Method', 'Висновки'], g('recce')),
      lines([['• Квадрат сітки карти (RV point): ', g('rv_point')], ['• Безпека групи (Security): ', g('rv_security')]])];
  }

  function step6(S) {
    const g = v(S, '6');
    const c = SC.supplyCalc(S);
    return [stepTitle('КРОК 6. ЗАВЕРШЕННЯ ПЛАНУВАННЯ (Complete the Plan)'),
      sub('1. Розрахунок потреби в матеріально-технічних засобах:'),
      P(`Вихідні дані: ПТМП ${g('mines_len')} м, крок мінування ${g('mines_step')} м, «Єгоза» ${g('wire_len')} м. `, B(c.error ? c.error : c.text)),
      sub('2. Завершення розробки елементів бойового наказу (OPORD):'),
      lines([['2.1. Тактичне маскування та імітація: ', g('camouflage')], ['2.2. Комендантська служба та маркування загороджень: ', g('marking')],
        ['2.3. Інженерно-технічне та тилове забезпечення: ', g('logistics')]]),
      sub('3. Зведена специфікація матеріальних засобів за підрозділами:'),
      tbl(['Підрозділ', 'Тип засобів', 'Кількість', 'Транспорт', 'Відповідальний'], g('spec'))];
  }

  function step7(S) {
    const g = v(S, '7');
    const pairs = (arr) => arr.map(([l, k]) => P(B(l), g(k)));
    return [{ t: 'pagebreak' }, stepTitle('КРОК 7. ВІДДАННЯ БОЙОВОГО НАКАЗУ (Issue the Operations Order — OPORD)'),
      { t: 'p', runs: [B(g('title')), { text: `\nІнженерно-саперний взвод: ${g('time_issue')}, КСП ${g('ksp_geo')}\nПосилання: ${g('ref_map')}`, italic: true }] },
      sub('1. ОБСТАНОВКА (SITUATION):'),
      ...pairs([['а. Відомості про противника: ', 's1a'], ['b. Відомості про свої війська: ', 's1b'], ['c. Бойовий склад взводу: ', 's1c'], ['d. Район виконання завдання: ', 's1d']]),
      sub('2. ЗАВДАННЯ (MISSION):'),
      ...pairs([['Мета дій підрозділу: ', 's2a'], ['Бойові завдання підрозділу: ', 's2b']]),
      sub('3. ВИКОНАННЯ (EXECUTION):'),
      ...pairs([['a. Замисел дій: ', 's3a'], ['b. Бойові завдання підпорядкованим підрозділам: ', 's3b'], ['c. Завдання з бойового забезпечення: ', 's3c'],
        ['d. Показники взаємодії: ', 's3d'], ['e. Обмеження: ', 's3e']]),
      sub('4. ЗАБЕЗПЕЧЕННЯ (SUSTAINMENT):'),
      ...pairs([['a. Морально-психологічне забезпечення: ', 's4a'], ['b. Технічне забезпечення: ', 's4b'], ['c. Тилове забезпечення: ', 's4c'], ['d. Медичне забезпечення: ', 's4d']]),
      sub('5. УПРАВЛІННЯ (COMMAND AND SIGNAL):'),
      ...pairs([['a. Сигнали управління та оповіщення: ', 's5a'], ['b. Порядок використання засобів зв’язку: ', 's5b'], ['c. Місце командира взводу: ', 's5c']])];
  }

  function step8(S) {
    const g = v(S, '8');
    return [stepTitle('КРОК 8. НАГЛЯД ТА ПЕРЕВІРКА ГОТОВНОСТІ ПІДРОЗДІЛУ (Supervise and Refine)'),
      sub('1. Заходи контролю готовності підрозділу та уточнення плану:'),
      P(B('а. Тренування розрахунків (Rehearsals): '), g('rehearsals')),
      P(B('b. Фінальне уточнення інженерного плану (Refine): '), g('refine')),
      P(B('c. Доповідь старшому командиру про готовність сил: '), g('report')),
      sub('2. Чек-лист інспекції готовності (Pre-Combat Inspection — PCI Checklist):'),
      tbl(['Елемент інспекції', 'Критерії готовності', 'Статус', 'Недоліки та термін усунення', 'Відповідальна особа'], g('pci'))];
  }

  const BUILDERS = { '1': step1, '2': step2, '3.1': step31, '3.2': step32, '3.3': step33, '3.4': step34, '4': step4, '5': step5, '6': step6, '7': step7, '8': step8 };

  function author(S) {
    return `${get(S, '1', 'author_posada')} ${get(S, '1', 'author_zvantya')} ${get(S, '1', 'author_prizvysche')}`.trim();
  }

  // Повний документ TLP.docx (лише збережені кроки, у правильному порядку)
  function buildReportBlocks(S) {
    const blocks = [{ t: 'title', text: 'ЗВІТ ЗА ПРОЦЕДУРАМИ КЕРІВНИЦТВА ВІЙСЬКАМИ (TLP)' }];
    let step3Header = false;
    for (const st of SC.STEPS) {
      if (!S.saved[st.id]) continue;
      if (st.id.startsWith('3.') && !step3Header) {
        blocks.push({ t: 'pagebreak' }, { t: 'h1', text: 'КРОК 3. ВИРОБЛЕННЯ ПОПЕРЕДНЬОГО ПЛАНУ' });
        step3Header = true;
      }
      blocks.push(...BUILDERS[st.id](S));
    }
    blocks.push({ t: 'p', runs: ['\n'] },
      { t: 'p', align: 'right', runs: [B(get(S, '1', 'author_posada')), B(`\n${get(S, '1', 'author_zvantya')}                  ${get(S, '1', 'author_prizvysche')}`)] });
    return blocks;
  }

  // Таймлайн А3 (альбомна) — як generate_monolithic_reports у step1.py
  function buildTimelineBlocks(S) {
    const t = SC.timeAnalysis(S);
    if (!t) return null;
    let cur = new Date(t.och); cur.setMinutes(0, 0, 0);
    if (cur.getHours() % 2) cur = U.addMin(cur, -60);
    const slots = [];
    for (let i = 0; i < 35; i++) {
      const first = slots.length < 24;
      slots.push({ d: cur, len: first ? 120 : 240 });
      cur = U.addMin(cur, first ? 120 : 240);
      if (cur > t.end && slots.length >= 12) break;
    }
    const col = (d) => {
      if (d < slots[0].d) return 0;
      for (let i = 0; i < slots.length; i++) if (d >= slots[i].d && d < U.addMin(slots[i].d, slots[i].len)) return i;
      return slots.length - 1;
    };
    const rows = [[], [], [], []]; // ENY, HQ, PLANS накопичувачі (рядки 2–4) + запас
    const add = (r, i, s) => { rows[r][i] = rows[r][i] ? rows[r][i] + '\n' + s : s; };
    t.steps.forEach(([n, d]) => add(2, col(d), `• ${n} (${U.fmtDT(d).slice(0, 5)})`));
    const ec = U.parseDT(get(S, '1', 'enemy_ch'), t.och);
    if (ec) add(0, col(ec), `Ч: ${get(S, '1', 'enemy_ch')}`);
    for (const [name, tm] of get(S, '1', 'tasks')) {
      const d = U.parseDT(tm, t.och);
      if (!d || !String(name).trim()) continue;
      add(1, col(d), `• ${name} (${tm})`);
      add(2, col(d), `• [HQ] ${name} (${tm})`);
    }
    // рядок ДОБА: об'єднуємо однакові дати (gridSpan)
    const dayRow = [{ text: 'ДОБА', bold: true }];
    for (let i = 0; i < slots.length;) {
      const key = `${U.pad(slots[i].d.getDate())}.${U.pad(slots[i].d.getMonth() + 1)}`;
      let j = i;
      while (j + 1 < slots.length && `${U.pad(slots[j + 1].d.getDate())}.${U.pad(slots[j + 1].d.getMonth() + 1)}` === key) j++;
      dayRow.push({ text: key, span: j - i + 1, fill: 'D3D3D3', bold: true, align: 'center', size: 9 });
      i = j + 1;
    }
    const cellF = (txt, fill) => ({ text: txt || '', fill, size: 8, bold: true, align: 'center' });
    const hourRow = [{ text: 'ГОДИНА (ГГ:00)', bold: true }].concat(slots.map((s) => cellF(`${U.pad(s.d.getHours())}:00`, 'EAEAEA')));
    const enyRow = [{ text: 'ENY', bold: true }].concat(slots.map((_, i) => cellF(rows[0][i], 'FF9999')));
    const hqRow = [{ text: 'HIGHER HQ', bold: true }].concat(slots.map((_, i) => cellF(rows[1][i], 'D3D3D3')));
    const plRow = [{ text: 'PLANS', bold: true }].concat(slots.map((_, i) => cellF(rows[2][i], '3399FF')));
    const inner = 23818 - 2 * 576;
    const first = 1700;
    const w = Math.floor((inner - first) / slots.length);
    return [
      { t: 'title', text: 'TIMELINE' },
      { t: 'p', align: 'center', runs: [`ОЧ: ${get(S, '1', 'och')}   •   кінцевий строк: ${U.fmtDT(t.end, true)}   •   на планування (1/3): ${U.fmtNum(t.planH, 1)} год.`] },
      { t: 'table', rows: [dayRow, hourRow, enyRow, hqRow, plRow], widths: [first].concat(Array(slots.length).fill(w)), totalWidth: first + w * slots.length, center: true }
    ];
  }

  const api = { buildReportBlocks, buildTimelineBlocks, author, BUILDERS };
  root.TLPReport = api;
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
})(typeof window !== 'undefined' ? window : globalThis);
