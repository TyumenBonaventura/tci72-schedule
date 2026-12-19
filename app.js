const $ = id => document.getElementById(id);
const search = $('search');
const teacher = $('teacher');
const remember = $('remember');
const choiceKey = 'tci72-schedule:last-confirmed-teacher';
const teacherListHint = 'В списке только преподаватели, у которых есть занятия в этом файле.';
const submit = $('submit');
const dropZone = $('dropZone');
let data = null;
let currentFile = null;

function readChoice() {
  try {
    return localStorage.getItem(choiceKey);
  } catch {
    return null;
  }
}

function saveChoice(value) {
  try {
    localStorage.setItem(choiceKey, value);
  } catch {
    $('teacherHint').textContent = 'Браузер не смог сохранить настройку. Расписание доступно без сохранения.';
  }
}

// An empty value remembers the opt-out without retaining a teacher.
remember.checked = readChoice() !== '';
remember.onchange = () => {
  if (!remember.checked) {
    if (data && !teacher.disabled) $('teacherHint').textContent = teacherListHint;
    saveChoice('');
  } else if (!$('loaded').hidden && selectedTeacher()) {
    saveChoice(teacher.value);
  }
};

function el(tag, text, cls) {
  const node = document.createElement(tag);
  if (text !== undefined) node.textContent = text;
  if (cls) node.className = cls;
  return node;
}

function hideSchedule() {
  $('loaded').hidden = true;
  $('empty').hidden = false;
  $('nextStep').textContent = !data ? 'Загрузите файл и выберите преподавателя.'
    : submit.disabled ? 'Выберите свою фамилию в списке.' : 'Нажмите «Показать расписание».';
  $('heading').textContent = '';
  $('source').textContent = '';
  $('dateTag').textContent = '';
  $('cards').replaceChildren();
  $('summary').replaceChildren();
  $('warnings').textContent = '';
  $('warnings').hidden = true;
}

function resetFile() {
  currentFile = null;
  data = null;
  $('file').value = '';
  $('fileLabel').textContent = 'Выберите Excel-файл';
  $('fileHint').textContent = 'или перетащите его сюда';
  $('error').hidden = true;
  search.value = '';
  search.disabled = true;
  teacher.replaceChildren(new Option('Сначала загрузите файл', ''));
  teacher.disabled = true;
  $('teacherHint').textContent = '';
  submit.disabled = true;
  hideSchedule();
}

async function setFile(file) {
  if (!file) return;
  resetFile();
  currentFile = file;
  $('fileLabel').textContent = file.name;
  $('fileHint').textContent = 'Читаем расписание…';

  try {
    if (!/\.(xlsx|xls)$/i.test(file.name)) {
      throw Error('Выберите файл Excel с расширением .xlsx или .xls.');
    }
    if (file.size > 10 * 1024 * 1024) throw Error('Размер файла превышает 10 МБ.');
    if (!window.XLSX) throw Error('Не удалось загрузить модуль Excel. Обновите страницу.');
    Schedule.dateFromFilename(file.name);

    const bytes = await file.arrayBuffer();
    if (currentFile !== file) return;
    let workbook;
    try {
      workbook = XLSX.read(bytes, { type: 'array', cellText: true });
    } catch {
      throw Error('Не удалось прочитать Excel. Проверьте, что файл не повреждён и не защищён паролем.');
    }
    data = Schedule.parseWorkbook(workbook, file.name);
    search.disabled = false;
    fillTeachers(remember.checked ? readChoice() : null);
    $('fileHint').textContent = 'Файл загружен. Нажмите, чтобы заменить.';
  } catch (error) {
    if (currentFile !== file) return;
    resetFile();
    $('error').textContent = error.message;
    $('error').hidden = false;
  }
}

$('file').onchange = event => setFile(event.target.files[0]);
for (const type of ['dragenter', 'dragover']) {
  dropZone.addEventListener(type, event => {
    event.preventDefault();
    dropZone.classList.add('drag');
  });
}
for (const type of ['dragleave', 'drop']) {
  dropZone.addEventListener(type, event => {
    event.preventDefault();
    dropZone.classList.remove('drag');
    if (type === 'drop') setFile(event.dataTransfer.files[0]);
  });
}

function fillTeachers(savedKey) {
  if (!data) return;
  const query = search.value.trim().toLocaleLowerCase('ru');
  const matches = data.teachers.filter(t => t.name.toLocaleLowerCase('ru').includes(query));
  const placeholder = matches.length ? 'Выберите из списка' : 'Нет совпадений';
  teacher.replaceChildren(
    new Option(placeholder, '', true, true),
    ...matches.map(t => new Option(t.name, t.key))
  );
  teacher.disabled = !matches.length;
  const saved = savedKey && matches.find(t => t.key === savedKey);
  if (saved) teacher.value = saved.key;
  submit.disabled = !saved;
  $('teacherHint').textContent = matches.length
    ? teacherListHint
    : 'Проверьте фамилию или очистите поиск.';
  if (savedKey) {
    $('teacherHint').textContent = saved
      ? 'Выбран преподаватель из прошлого расписания. Фамилию можно изменить.'
      : 'Сохранённого преподавателя нет в этом файле. Выберите другого из списка.';
  }
  hideSchedule();
}

function selectedTeacher() {
  if (!data || teacher.disabled || !teacher.value) return null;
  return data.teachers.find(t => t.key === teacher.value);
}

search.oninput = () => fillTeachers();
teacher.onchange = () => {
  submit.disabled = !selectedTeacher();
  $('teacherHint').textContent = teacherListHint;
  hideSchedule();
};

$('uploadForm').onsubmit = event => {
  event.preventDefault();
  const selected = selectedTeacher();
  if (!selected) return;

  render(selected);
  if (remember.checked) saveChoice(selected.key);
  $('empty').hidden = true;
  $('loaded').hidden = false;
  if (innerWidth <= 760) $('loaded').scrollIntoView({ behavior: 'smooth', block: 'start' });
};
$('clear').onclick = resetFile;

function render(selected) {
  const date = data.date.toLocaleDateString('ru-RU');
  const day = data.date.toLocaleDateString('ru-RU', { weekday: 'long' });
  const bells = data.date.getDay() === 6 ? 'Субботние звонки'
    : data.date.getDay() === 0 ? 'Время звонков неизвестно' : 'Будние звонки';
  $('heading').textContent = `Расписание на ${date} (${day}) для ${selected.name}`;
  $('dateTag').textContent = day.charAt(0).toUpperCase() + day.slice(1) + ' · ' + bells;
  $('source').textContent = data.filename;
  const lessons = data.lessons
    .filter(lesson => lesson.teacherKey === selected.key)
    .sort((a, b) => a.number - b.number);
  $('cards').replaceChildren();
  $('summary').replaceChildren();
  const slots = [...new Set(lessons.map(lesson => lesson.number))];
  const first = Schedule.timeFor(data.date, slots[0]);
  const last = Schedule.timeFor(data.date, slots.at(-1));
  for (const [value, label] of [
    [slots.length, 'пар в расписании'],
    [first?.[0] || '—', 'начало'],
    [last?.[1] || '—', 'окончание']
  ]) {
    const box = el('div');
    box.append(el('strong', String(value)), document.createTextNode(label));
    $('summary').append(box);
  }

  lessons.forEach((lesson, index) => {
    const time = Schedule.timeFor(data.date, lesson.number);
    const previous = lessons[index - 1];
    const previousTime = previous && Schedule.timeFor(data.date, previous.number);
    if (time && previousTime && previous.number !== lesson.number) {
      const minutes = value => +value.slice(0, 2) * 60 + +value.slice(3);
      const gap = minutes(time[0]) - minutes(previousTime[1]);
      const label = lesson.number - previous.number > 1 ? 'Окно' : 'Перемена';
      if (gap > 0) {
        $('cards').append(el('div', `${label} · ${gap} мин · ${previousTime[1]}–${time[0]}`, 'break'));
      }
    }
    const card = el('article', undefined, index === 0 ? 'lesson first' : 'lesson');
    const slot = el('div', undefined, 'slot');
    slot.append(
      el('span', `${lesson.number}-я пара`),
      el('strong', time?.[0] || '—'),
      el('small', time ? 'до ' + time[1] : 'Время неизвестно')
    );
    const content = el('div');
    content.append(el('h3', lesson.subject));
    const meta = el('div', undefined, 'lesson-meta');
    meta.append(el('span', 'Группа ' + lesson.group), el('span', 'Кабинет ' + lesson.room));
    content.append(meta);
    if (lessons.filter(item => item.number === lesson.number).length > 1) {
      content.append(el('p', 'В файле несколько занятий на эту пару. Проверьте группы и кабинеты.', 'small'));
    }
    card.append(slot, content);
    $('cards').append(card);
  });
  const notes = [];
  if (lessons.some(lesson => !Schedule.timeFor(data.date, lesson.number))) {
    notes.push('Для некоторых пар время звонков не задано. Уточните его в техникуме.');
  }
  if (data.warnings.length) {
    notes.push(`В файле есть занятия без преподавателя (${data.warnings.length}). Они не включены в выборку.`);
  }
  $('warnings').textContent = notes.join(' ');
  $('warnings').hidden = !notes.length;
}

const table = el('table');
const head = el('tr');
['Пара', 'Пн–Пт', 'Суббота'].forEach(title => head.append(el('th', title)));
table.append(head);
for (let i = 0; i < 6; i++) {
  const row = el('tr');
  const times = [i + 1, Schedule.bells.weekday[i].join('–'), Schedule.bells.saturday[i].join('–')];
  times.forEach(value => row.append(el('td', String(value))));
  table.append(row);
}
$('bellTable').append(table);
