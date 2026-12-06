(function(root){
const clean=v=>String(v??'').replace(/\s+/g,' ').trim();
const key=v=>clean(v).toLocaleLowerCase('ru').replace(/[.\s]/g,'');
const name=v=>{const m=clean(v).match(/^([А-ЯЁа-яё-]+)\s+([А-ЯЁ])\.?\s*([А-ЯЁ])?\.?$/);return m?`${m[1]} ${m[2]}.${m[3]?m[3]+'.':''}`:clean(v)};
const bells={weekday:[['08:15','09:35'],['09:45','11:05'],['11:35','12:55'],['13:25','14:45'],['15:05','16:25'],['16:30','17:50']],saturday:[['08:30','09:30'],['09:40','10:40'],['10:50','11:50'],['12:00','13:00'],['13:05','14:05'],['14:10','15:10']]};
function dateFromFilename(filename){const m=filename.match(/(?:^|\D)(\d{1,2})[.\-_](\d{1,2})[.\-_](\d{4})(?!\d)/);if(!m)throw Error('В имени файла нет даты. Добавьте дату в формате ДД.ММ.ГГГГ и загрузите файл снова.');const [d,mo,y]=m.slice(1).map(Number),date=new Date(y,mo-1,d,12);if(date.getFullYear()!==y||date.getMonth()!==mo-1||date.getDate()!==d)throw Error('В имени файла указана некорректная дата.');return date}
function parseWorkbook(wb,filename){const date=dateFromFilename(filename),lessons=[],warnings=[];let headers=0;
for(const sheetName of wb.SheetNames){const s=wb.Sheets[sheetName];if(!s['!ref'])continue;const range=XLSX.utils.decode_range(s['!ref']);if(range.e.r>20000||range.e.c>500)throw Error('Таблица слишком большая для этого просмотрщика.');const cell=(r,c)=>clean(s[XLSX.utils.encode_cell({r,c})]?.w??s[XLSX.utils.encode_cell({r,c})]?.v);let columns=[],groupCol=-1;
for(let r=range.s.r;r<=range.e.r;r++){let gc=-1;for(let c=range.s.c;c<=range.e.c;c++)if(/^групп[аы]$/i.test(cell(r,c)))gc=c;
if(gc>=0){groupCol=gc;columns=[];for(let c=gc+1;c<=range.e.c;c++){const m=cell(r,c).match(/^(\d+)\s*пара$/i);if(m)columns.push({c,n:+m[1]})}if(columns.length)headers++;continue}
if(groupCol<0||!columns.length)continue;const group=cell(r,groupCol);if(!group)continue;
for(const {c,n} of columns){const subject=cell(r,c),teacher=cell(r+1,c),room=cell(r+2,c);if(!teacher){if(subject)warnings.push(`${group}, ${n}-я пара: преподаватель не указан.`);continue}lessons.push({group,number:n,subject:subject||'Дисциплина не указана',teacher:name(teacher),teacherKey:key(teacher),room:room||'Не указан',sheet:sheetName})}
r+=2;
}}
if(!headers||!lessons.length)throw Error('Не удалось найти занятия. Ожидается столбец «Группа», заголовки «1 пара», «2 пара» и три строки: дисциплина, преподаватель, кабинет.');
const teachers=[...new Map(lessons.map(l=>[l.teacherKey,{key:l.teacherKey,name:l.teacher}])).values()].sort((a,b)=>a.name.localeCompare(b.name,'ru'));
return {date,lessons,teachers,warnings,filename};}
function timeFor(date,n){return date.getDay()===0?null:(date.getDay()===6?bells.saturday:bells.weekday)[n-1]||null}
root.Schedule={parseWorkbook,dateFromFilename,timeFor,key,bells};
})(typeof window==='undefined'?globalThis:window);
