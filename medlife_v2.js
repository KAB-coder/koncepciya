const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  Header, AlignmentType, HeadingLevel, BorderStyle, WidthType, ShadingType,
  VerticalAlign, LevelFormat, PageBreak
} = require('docx');
const fs = require('fs');

// ─── Palette ─────────────────────────────────────────────────────────────────
const C = {
  navy:  "1B3A6B",
  teal:  "1A7A8A",
  gold:  "C8960A",
  green: "1A7A4A",
  violet:"5A3A8A",
  coral: "C84A2A",
  light: "E8F4F6",
  light2:"FDF6E3",
  lightG:"E8F6EE",
  lightV:"F0EAF8",
  mid:   "C5DCE2",
  white: "FFFFFF",
  gray:  "F4F4F4",
  gray2: "E8E8E8",
  dark:  "222222",
  sub:   "555555",
};

const bNone = { style: BorderStyle.NONE, size: 0, color: "FFFFFF" };
const bSingle = (c, sz=4) => ({ style: BorderStyle.SINGLE, size: sz, color: c });
const noBorders = { top: bNone, bottom: bNone, left: bNone, right: bNone };
const bAll = (c, sz=4) => ({ top: bSingle(c,sz), bottom: bSingle(c,sz), left: bSingle(c,sz), right: bSingle(c,sz) });

const TW = 9360; // total content width

const run = (text, o={}) => new TextRun({
  text, font:"Arial", size:o.size||22,
  bold:o.bold||false, color:o.color||C.dark,
  italics:o.italic||false,
});

const p = (children, o={}) => new Paragraph({
  children: Array.isArray(children)?children:[children],
  alignment: o.align||AlignmentType.LEFT,
  spacing: { before: o.before??60, after: o.after??60 },
  heading: o.heading,
  numbering: o.numbering,
  border: o.border,
});

const sp = (n=1) => Array(n).fill(null).map(()=>p(run(""),{before:0,after:0}));

// Section heading bar
function secHead(text, bg=C.navy, fg=C.white) {
  return new Table({
    width:{size:TW,type:WidthType.DXA}, columnWidths:[TW],
    rows:[new TableRow({ children:[new TableCell({
      borders:noBorders, shading:{fill:bg,type:ShadingType.CLEAR},
      margins:{top:140,bottom:140,left:240,right:120},
      children:[p(run(text,{bold:true,size:26,color:fg}),{before:0,after:0})]
    })]})]
  });
}

// Sub-section label (teal left-border paragraph)
function subHead(text, color=C.teal) {
  return p(run(text,{bold:true,size:24,color:color}),{
    before:120,after:60,
    border:{ left:{ style:BorderStyle.SINGLE,size:12,color:color,space:8 } }
  });
}

// Highlight box
function box(lines, bg=C.light2, leftColor=C.gold) {
  const children = [];
  if(typeof lines==="string") {
    children.push(p(run(lines,{size:21}),{before:0,after:0}));
  } else {
    lines.forEach((l,i)=>children.push(p(run(l,{size:21}),{before:0,after:i<lines.length-1?40:0})));
  }
  return new Table({
    width:{size:TW,type:WidthType.DXA}, columnWidths:[TW],
    rows:[new TableRow({children:[new TableCell({
      borders:{top:bNone,bottom:bNone,left:bSingle(leftColor,12),right:bNone},
      shading:{fill:bg,type:ShadingType.CLEAR},
      margins:{top:140,bottom:140,left:240,right:160},
      children
    })]})]
  });
}

// Two-col info table
function infoTable(rows, cols=[3200,6160]) {
  return new Table({
    width:{size:TW,type:WidthType.DXA}, columnWidths:cols,
    rows: rows.map(([label,value],i)=>new TableRow({children:[
      new TableCell({
        borders:noBorders, shading:{fill:i%2===0?C.light:C.gray,type:ShadingType.CLEAR},
        margins:{top:100,bottom:100,left:160,right:80},
        width:{size:cols[0],type:WidthType.DXA},
        children:[p(run(label,{bold:true,size:20,color:C.navy}),{before:0,after:0})]
      }),
      new TableCell({
        borders:noBorders, shading:{fill:i%2===0?C.white:C.gray,type:ShadingType.CLEAR},
        margins:{top:100,bottom:100,left:160,right:80},
        width:{size:cols[1],type:WidthType.DXA},
        children:[p(run(value,{size:20}),{before:0,after:0})]
      }),
    ]}))
  });
}

// Module card – now with before/after strip for inter-training
function moduleCard(num, title, hours, compet, topics, formats, preBot, intermod, postNote, accent=C.teal) {
  const rows = [];

  // Header row
  rows.push(new TableRow({children:[
    new TableCell({
      borders:noBorders, shading:{fill:accent,type:ShadingType.CLEAR},
      margins:{top:120,bottom:100,left:200,right:120},
      width:{size:1300,type:WidthType.DXA},
      verticalAlign:VerticalAlign.CENTER,
      children:[p(run(num,{bold:true,size:38,color:C.white}),{align:AlignmentType.CENTER,before:0,after:0})]
    }),
    new TableCell({
      borders:{top:bSingle(accent),bottom:bNone,left:bNone,right:bNone},
      shading:{fill:C.light,type:ShadingType.CLEAR},
      margins:{top:100,bottom:80,left:200,right:120},
      width:{size:8060,type:WidthType.DXA},
      children:[
        p(run(title,{bold:true,size:26,color:accent}),{before:0,after:20}),
        p([run("Компетенции: ",{bold:true,size:19,color:C.navy}),run(compet,{size:19,color:C.sub})],{before:0,after:10}),
        p(run(hours,{size:19,color:C.sub,italic:true}),{before:0,after:0}),
      ]
    }),
  ]}));

  // Content: topics + formats
  rows.push(new TableRow({children:[
    new TableCell({
      borders:noBorders, shading:{fill:accent,type:ShadingType.CLEAR},
      margins:{top:0,bottom:0,left:0,right:0},
      width:{size:1300,type:WidthType.DXA},
      children:[p(run(""),{before:0,after:0})]
    }),
    new TableCell({
      borders:{top:bNone,bottom:bNone,left:bNone,right:bNone},
      shading:{fill:C.white,type:ShadingType.CLEAR},
      margins:{top:80,bottom:60,left:200,right:120},
      width:{size:8060,type:WidthType.DXA},
      children:[
        p([run("Ключевые темы: ",{bold:true,size:20,color:C.navy}),run(topics,{size:20})],{before:0,after:40}),
        p([run("Форматы работы: ",{bold:true,size:20,color:C.navy}),run(formats,{size:20})],{before:0,after:0}),
      ]
    }),
  ]}));

  // Pre-training strip (chatbot before)
  if(preBot) {
    rows.push(new TableRow({children:[
      new TableCell({
        borders:noBorders, shading:{fill:C.green,type:ShadingType.CLEAR},
        margins:{top:80,bottom:80,left:100,right:80},
        width:{size:1300,type:WidthType.DXA},
        verticalAlign:VerticalAlign.CENTER,
        children:[p(run("ДО",{bold:true,size:18,color:C.white}),{align:AlignmentType.CENTER,before:0,after:0})]
      }),
      new TableCell({
        borders:noBorders, shading:{fill:C.lightG,type:ShadingType.CLEAR},
        margins:{top:80,bottom:80,left:200,right:120},
        width:{size:8060,type:WidthType.DXA},
        children:[p([run("Чат-бот (за 7 дней): ",{bold:true,size:20,color:C.green}),run(preBot,{size:20})],{before:0,after:0})]
      }),
    ]}));
  }

  // Inter-module strip
  rows.push(new TableRow({children:[
    new TableCell({
      borders:noBorders, shading:{fill:C.gold,type:ShadingType.CLEAR},
      margins:{top:80,bottom:80,left:100,right:80},
      width:{size:1300,type:WidthType.DXA},
      verticalAlign:VerticalAlign.CENTER,
      children:[p(run("ПОСЛЕ",{bold:true,size:16,color:C.white}),{align:AlignmentType.CENTER,before:0,after:0})]
    }),
    new TableCell({
      borders:noBorders, shading:{fill:C.light2,type:ShadingType.CLEAR},
      margins:{top:80,bottom:80,left:200,right:120},
      width:{size:8060,type:WidthType.DXA},
      children:[
        p([run("Межмодульное задание: ",{bold:true,size:20,color:C.gold}),run(intermod,{size:20})],{before:0,after:postNote?40:0}),
        ...(postNote?[p([run("Peer-пара: ",{bold:true,size:20,color:C.violet}),run(postNote,{size:20})],{before:0,after:0})]:[] )
      ]
    }),
  ]}));

  // Bottom accent line
  rows.push(new TableRow({children:[
    new TableCell({
      borders:{top:bSingle(accent),bottom:bNone,left:bNone,right:bNone},
      shading:{fill:C.white,type:ShadingType.CLEAR},
      margins:{top:0,bottom:0,left:0,right:0},
      columnSpan:2,
      children:[p(run(""),{before:0,after:0})]
    }),
  ]}));

  return new Table({ width:{size:TW,type:WidthType.DXA}, columnWidths:[1300,8060], rows });
}

// Competency mapping table
function competTable(data) {
  const hRow = new TableRow({children:["Модуль","Компетенции модели","Индикаторы (№)"].map((h,i)=>{
    const ws=[2200,4000,3160];
    return new TableCell({
      borders:noBorders, shading:{fill:C.navy,type:ShadingType.CLEAR},
      margins:{top:100,bottom:100,left:140,right:80},
      width:{size:ws[i],type:WidthType.DXA},
      children:[p(run(h,{bold:true,size:20,color:C.white}),{before:0,after:0})]
    });
  })});
  const dRows = data.map(([mod,comp,ind],i)=>{
    const ws=[2200,4000,3160];
    return new TableRow({children:[mod,comp,ind].map((v,ci)=>new TableCell({
      borders:noBorders, shading:{fill:i%2===0?C.light:C.white,type:ShadingType.CLEAR},
      margins:{top:90,bottom:90,left:140,right:80},
      width:{size:ws[ci],type:WidthType.DXA},
      children:[p(run(v,{size:20,bold:ci===0}),{before:0,after:0})]
    }))});
  });
  return new Table({width:{size:TW,type:WidthType.DXA},columnWidths:[2200,4000,3160],rows:[hRow,...dRows]});
}

// Inter-training ecosystem visual (horizontal timeline table)
function ecoTimeline() {
  const phases = [
    { label:"–7 дней\nДО модуля", bg:C.green,  fg:C.white, items:[
      ["Чат-бот «Предтрен»","7 дней × 1 задание в день: мини-кейс, вопрос, пример из практики. Тренер получает сводку ответов."],
      ["Видео «5 минут теории»","Авторский ролик тренера: суть темы, производственный пример, вопрос для размышления."],
    ]},
    { label:"~3 недели\nМЕЖДУ модулями", bg:C.navy, fg:C.white, items:[
      ["Дневник в боте","Бот раз в неделю задаёт 2–3 рефлексивных вопроса. Лента прогресса для участника и тренера."],
      ["Peer-пары","20 мин / 2 недели: разбор реальной ситуации с коллегой. Пары ротируются каждый модуль."],
      ["Книжный клуб «По главе»","Одна глава к каждому модулю. 5 мин в начале следующей сессии: что взял в практику."],
    ]},
    { label:"Всегда\nПОД РУКОЙ", bg:C.violet, fg:C.white, items:[
      ["AI-ассистент тренера","Отвечает на вопросы по контенту программы в любое время. Передаёт сложное — тренеру."],
      ["Telegram-чат группы","Обмен практическими результатами, мини-кейсы, поддержка тренера и куратора HR."],
    ]},
  ];

  const allRows = [];

  phases.forEach(phase=>{
    // Phase header
    allRows.push(new TableRow({children:[
      new TableCell({
        borders:noBorders, shading:{fill:phase.bg,type:ShadingType.CLEAR},
        margins:{top:100,bottom:100,left:160,right:120},
        width:{size:TW,type:WidthType.DXA},
        children:[p(run(phase.label.replace("\n"," | "),{bold:true,size:22,color:phase.fg}),{before:0,after:0})]
      })
    ]}));

    // Items
    phase.items.forEach((item,idx)=>{
      const [title,desc]=item;
      allRows.push(new TableRow({children:[
        new TableCell({
          borders:{top:bNone,bottom:idx===phase.items.length-1?bSingle(phase.bg):bNone,left:bSingle(phase.bg,8),right:bNone},
          shading:{fill:idx%2===0?C.white:C.gray,type:ShadingType.CLEAR},
          margins:{top:90,bottom:90,left:200,right:120},
          width:{size:TW,type:WidthType.DXA},
          children:[p([
            run(title+". ",{bold:true,size:21,color:phase.bg}),
            run(desc,{size:21}),
          ],{before:0,after:0})]
        })
      ]}));
    });
    allRows.push(new TableRow({children:[new TableCell({borders:noBorders,shading:{fill:C.white,type:ShadingType.CLEAR},margins:{top:4,bottom:4,left:0,right:0},width:{size:TW,type:WidthType.DXA},children:[p(run(""),{before:0,after:0})]})]}));
  });

  return new Table({width:{size:TW,type:WidthType.DXA},columnWidths:[TW],rows:allRows});
}

// Book list table
function bookTable(rows) {
  const colW=[2600,1400,5360];
  const hRow=new TableRow({children:["Модуль","Книга","Глава / фокус"].map((h,i)=>new TableCell({
    borders:noBorders, shading:{fill:C.navy,type:ShadingType.CLEAR},
    margins:{top:90,bottom:90,left:140,right:80},
    width:{size:colW[i],type:WidthType.DXA},
    children:[p(run(h,{bold:true,size:20,color:C.white}),{before:0,after:0})]
  }))});
  const dRows=rows.map(([mod,book,focus],i)=>new TableRow({children:[mod,book,focus].map((v,ci)=>new TableCell({
    borders:noBorders, shading:{fill:i%2===0?C.light:C.white,type:ShadingType.CLEAR},
    margins:{top:85,bottom:85,left:140,right:80},
    width:{size:colW[ci],type:WidthType.DXA},
    children:[p(run(v,{size:20,bold:ci===0,italic:ci===1}),{before:0,after:0})]
  }))}));
  return new Table({width:{size:TW,type:WidthType.DXA},columnWidths:colW,rows:[hRow,...dRows]});
}

// Chatbot flow table
function botFlow(steps) {
  const colW=[700,2000,6660];
  const hRow=new TableRow({children:["День","Действие","Пример задания"].map((h,i)=>new TableCell({
    borders:noBorders, shading:{fill:C.green,type:ShadingType.CLEAR},
    margins:{top:90,bottom:90,left:120,right:80},
    width:{size:colW[i],type:WidthType.DXA},
    children:[p(run(h,{bold:true,size:20,color:C.white}),{before:0,after:0})]
  }))});
  const dRows=steps.map(([day,action,example],i)=>new TableRow({children:[day,action,example].map((v,ci)=>new TableCell({
    borders:noBorders, shading:{fill:i%2===0?C.lightG:C.white,type:ShadingType.CLEAR},
    margins:{top:85,bottom:85,left:120,right:80},
    width:{size:colW[ci],type:WidthType.DXA},
    children:[p(run(v,{size:20,bold:ci===0,color:ci===0?C.green:C.dark}),{before:0,after:0})]
  }))}));
  return new Table({width:{size:TW,type:WidthType.DXA},columnWidths:colW,rows:[hRow,...dRows]});
}

// ─────────────────────────────────────────────────────────────────────────────
// DOCUMENT
// ─────────────────────────────────────────────────────────────────────────────
const doc = new Document({
  styles:{
    default:{ document:{ run:{ font:"Arial",size:22 } } },
    paragraphStyles:[
      { id:"Heading1",name:"Heading 1",basedOn:"Normal",next:"Normal",quickFormat:true,
        run:{size:32,bold:true,font:"Arial",color:C.navy},
        paragraph:{spacing:{before:300,after:160},outlineLevel:0} },
    ]
  },
  numbering:{
    config:[
      { reference:"bullets", levels:[{ level:0, format:LevelFormat.BULLET, text:"•", alignment:AlignmentType.LEFT,
        style:{ run:{font:"Arial",color:C.teal,bold:true}, paragraph:{indent:{left:480,hanging:280},spacing:{before:40,after:40}} } }] },
      { reference:"bullets2", levels:[{ level:0, format:LevelFormat.BULLET, text:"-", alignment:AlignmentType.LEFT,
        style:{ run:{font:"Arial",color:C.sub}, paragraph:{indent:{left:480,hanging:280},spacing:{before:30,after:30}} } }] },
      { reference:"nums", levels:[{ level:0, format:LevelFormat.DECIMAL, text:"%1.", alignment:AlignmentType.LEFT,
        style:{ run:{font:"Arial",bold:true,color:C.navy}, paragraph:{indent:{left:560,hanging:320},spacing:{before:40,after:40}} } }] },
    ]
  },
  sections:[{
    properties:{
      page:{
        size:{width:11906,height:16838},
        margin:{top:1134,right:1134,bottom:1134,left:1134}
      }
    },
    headers:{
      default: new Header({
        children:[
          p([
            run("ПРОГРАММА «ВЕКТОР УПРАВЛЕНИЯ»  •  КОМПАНИЯ «МЕДЛАЙФ»  •  2026",{size:16,color:C.teal,bold:true}),
          ],{
            before:0,after:60,
            border:{bottom:{style:BorderStyle.SINGLE,size:4,color:C.teal}}
          })
        ]
      })
    },
    children:[

      // ══════════════════════════════════════════════════════════
      // COVER
      // ══════════════════════════════════════════════════════════
      ...sp(2),
      new Table({ width:{size:TW,type:WidthType.DXA}, columnWidths:[TW],
        rows:[new TableRow({children:[new TableCell({
          borders:noBorders, shading:{fill:C.navy,type:ShadingType.CLEAR},
          margins:{top:440,bottom:440,left:480,right:480},
          children:[
            p(run("КОНЦЕПЦИЯ МОДУЛЬНОЙ ПРОГРАММЫ",{bold:true,size:19,color:C.mid}),{align:AlignmentType.CENTER,before:0,after:80}),
            p(run("РАЗВИТИЯ НАЧИНАЮЩИХ РУКОВОДИТЕЛЕЙ",{bold:true,size:34,color:C.white}),{align:AlignmentType.CENTER,before:0,after:80}),
            p(run("Компания «Медлайф»",{bold:true,size:26,color:C.gold}),{align:AlignmentType.CENTER,before:0,after:140}),
            p(run("Программа «ВЕКТОР УПРАВЛЕНИЯ»",{bold:false,size:24,color:C.mid}),{align:AlignmentType.CENTER,before:0,after:100}),
            p(run("Версия 2.0 — с межтренинговой экосистемой",{size:20,color:C.mid,italic:true}),{align:AlignmentType.CENTER,before:0,after:0}),
          ]
        })]})]}),
      ...sp(1),

      // Stats bar
      (() => {
        const items=[
          ["6 модулей","включая Kick-off",C.teal],
          ["14–15 участников","единая когорта",C.navy],
          ["5 месяцев","цикл программы",C.gold],
          ["3 цифровых формата","чат-бот, AI, Telegram",C.green],
        ];
        return new Table({
          width:{size:TW,type:WidthType.DXA},
          columnWidths:[2340,2340,2340,2340],
          rows:[new TableRow({children:items.map(([h,s,bg])=>new TableCell({
            borders:noBorders, shading:{fill:bg,type:ShadingType.CLEAR},
            margins:{top:120,bottom:120,left:160,right:160},
            width:{size:2340,type:WidthType.DXA},
            children:[
              p(run(h,{bold:true,size:23,color:C.white}),{align:AlignmentType.CENTER,before:0,after:20}),
              p(run(s,{size:18,color:C.white}),{align:AlignmentType.CENTER,before:0,after:0}),
            ]
          }))})]
        });
      })(),

      ...sp(2),

      // ══════════════════════════════════════════════════════════
      // 1. АНАЛИЗ ЗАПРОСА
      // ══════════════════════════════════════════════════════════
      secHead("1. АНАЛИЗ ЗАПРОСА ЗАКАЗЧИКА"),
      ...sp(1),

      subHead("Целевая аудитория"),
      p(run("Начинающие и состоявшиеся (1–2 года) руководители производственных, инженерных, технологических и смежных подразделений «Медлайф». Типичный профиль: высококвалифицированный эксперт, повышенный в управленческую роль без системной подготовки. Группа 14–15 человек, единая когорта на весь цикл.",{size:21}),{before:0,after:80}),

      subHead("Рабочий контекст и типичные управленческие ситуации"),
      infoTable([
        ["Производственная специфика","Непрерывные циклы, сменная организация труда, жёсткие регламенты (GMP), высокая цена ошибки, зависимость от смежных служб."],
        ["Постановка задач","«Сказал — забыл»: задача не выполнена в срок или выполнена не так. Нет привычки обозначать критерии результата и контрольные точки."],
        ["Делегирование","Привычка делать самому: страх ошибки сотрудника или убеждение «быстрее сделать самому»."],
        ["Обратная связь","Либо молчание, либо выговор. Нет культуры развивающей, регулярной обратной связи."],
        ["Мотивация","Опора только на формальные рычаги (премия, выговор). Нет понимания индивидуальных мотиваторов."],
        ["Коммуникация","Трудности с аргументацией перед вышестоящим руководством, конфликты со смежными отделами."],
        ["Изменения","Сопротивление новым стандартам. Неумение объяснить команде смысл и необходимость изменений."],
      ]),

      ...sp(1),
      subHead("Разрыв: текущее vs целевое поведение"),
      infoTable([
        ["Текущее поведение","Целевое поведение"],
        ["Берёт задачи на себя — боится делегировать","Делегирует с учётом готовности сотрудника, назначает контрольные точки"],
        ["Контролирует через давление или избегает контроля","Использует чёткие критерии, даёт обратную связь по факту результата"],
        ["Работает с командой «на автопилоте»","Регулярно проводит развивающие беседы, знает мотиваторы каждого"],
        ["Избегает сложных разговоров или решает конфликт давлением","Конструктивно работает с разногласиями по модели DESC"],
        ["Транслирует изменения «как сверху сказали»","Объясняет смысл изменений, работает с сопротивлением команды"],
      ]),

      ...sp(1),
      subHead("Влияние на бизнес"),
      p(run("Управленческие ошибки на уровне производственных линий напрямую влияют на соблюдение регуляторных требований, объём брака, сроки выпуска и текучесть производственного персонала. Программа — инвестиция в операционную стабильность и кадровый резерв компании.",{size:21}),{before:0,after:80}),

      ...sp(1),
      box(["Рекомендуется до старта программы: провести фокус-группу (30–40 мин) с 4–6 участниками, интервью с 2–3 руководителями Н+1, предтренинговую самооценку по компетенциям модели. Данные используются для настройки чат-бота и кастомизации кейсов под реальные ситуации «Медлайф»."]),

      ...sp(2),
      p(run(""),{before:0,after:0,border:{bottom:{style:BorderStyle.SINGLE,size:4,color:C.teal}}}),
      ...sp(1),

      // ══════════════════════════════════════════════════════════
      // 2. ПАСПОРТ
      // ══════════════════════════════════════════════════════════
      secHead("2. ПАСПОРТ ПРОГРАММЫ"),
      ...sp(1),

      subHead("Цель"),
      box("По завершении программы участники уверенно выполняют базовые управленческие функции в производственном контексте: ставят и делегируют задачи с учётом готовности сотрудников, контролируют без давления, дают развивающую обратную связь, конструктивно взаимодействуют со смежными подразделениями и сопровождают изменения в своих командах.",C.light,C.teal),

      ...sp(1),
      subHead("Задачи (знания / навыки / установки)"),
      ...[
        "Сформировать осознанное отношение к управленческой роли: что изменилось с переходом, каковы личные управленческие ценности (установки).",
        "Освоить инструменты постановки задач, делегирования и контроля в условиях производственной среды (навыки).",
        "Развить умение давать конструктивную обратную связь и выстраивать мотивирующую атмосферу в команде (навыки + установки).",
        "Освоить техники управленческих переговоров и конструктивной работы с разногласиями (навыки).",
        "Сформировать инструментарий для сопровождения изменений и внедрения новых производственных стандартов (знания + навыки).",
        "Составить индивидуальный план управленческого развития на 6 месяцев (знания + установки).",
      ].map(t=>p(run(t,{size:21}),{numbering:{reference:"nums",level:0}})),

      ...sp(1),
      subHead("Результаты"),
      new Table({
        width:{size:TW,type:WidthType.DXA}, columnWidths:[4680,4680],
        rows:[
          new TableRow({children:[
            new TableCell({borders:noBorders,shading:{fill:C.teal,type:ShadingType.CLEAR},margins:{top:100,bottom:100,left:160,right:120},width:{size:4680,type:WidthType.DXA},children:[p(run("Для участников",{bold:true,size:22,color:C.white}),{before:0,after:0})]}),
            new TableCell({borders:noBorders,shading:{fill:C.navy,type:ShadingType.CLEAR},margins:{top:100,bottom:100,left:160,right:120},width:{size:4680,type:WidthType.DXA},children:[p(run("Для компании «Медлайф»",{bold:true,size:22,color:C.white}),{before:0,after:0})]}),
          ]}),
          new TableRow({children:[
            new TableCell({borders:noBorders,shading:{fill:C.light,type:ShadingType.CLEAR},margins:{top:100,bottom:120,left:160,right:120},width:{size:4680,type:WidthType.DXA},children:[
              "Системное понимание управленческой роли и новой идентичности",
              "Арсенал инструментов, апробированных в своих подразделениях",
              "Навык конструктивной коммуникации и переговоров",
              "Личный план развития на 6 месяцев (ИПР)",
              "Сообщество руководителей внутри компании",
              "Трек прогресса и «портфолио руководителя»",
            ].map(t=>p(run("• "+t,{size:20}),{before:20,after:20}))}),
            new TableCell({borders:noBorders,shading:{fill:C.white,type:ShadingType.CLEAR},margins:{top:100,bottom:120,left:160,right:120},width:{size:4680,type:WidthType.DXA},children:[
              "Рост управленческой зрелости производственного контура",
              "Снижение сбоев, связанных с управленческими ошибками",
              "Рост вовлечённости и удержания производственного персонала",
              "Укрепление кадрового резерва и управленческой культуры",
              "Цифровой слой данных о прогрессе участников (бот, ИПР)",
            ].map(t=>p(run("• "+t,{size:20}),{before:20,after:20}))}),
          ]}),
        ]
      }),

      ...sp(1),
      subHead("Инструменты оценки (модель Kirkpatrick)"),
      infoTable([
        ["Уровень 1 — Реакция","Анкета после каждого модуля (NPS + качественная ОС); оценка форматов, темпа, тренера."],
        ["Уровень 2 — Обучение","Входная самооценка по модели компетенций → самооценка после каждого модуля → итоговое тестирование. Данные чат-бота фиксируют динамику между сессиями."],
        ["Уровень 3 — Поведение","Чек-лист самонаблюдения в Дневнике руководителя + наблюдение куратора HR через 1 и 3 месяца + опциональный мини-360 (5–7 участников)."],
        ["Уровень 4 — Результат","Через 6 месяцев: текучесть, выполнение производственных планов, количество сбоев. Оценивается совместно с HR и производственными директорами."],
      ]),

      ...sp(2),
      p(run(""),{before:0,after:0,border:{bottom:{style:BorderStyle.SINGLE,size:4,color:C.teal}}}),
      ...sp(1),

      // ══════════════════════════════════════════════════════════
      // 3. АРХИТЕКТУРА
      // ══════════════════════════════════════════════════════════
      secHead("3. ЛОГИКА И АРХИТЕКТУРА ПРОГРАММЫ"),
      ...sp(1),

      subHead("Базовая логика: «от себя — к команде — вовне — в изменения»"),
      p(run("Программа выстроена по спирали нарастающей сложности. Участник начинает с осознания собственной роли, затем осваивает инструменты управления командой, учится выстраивать коммуникацию вовне (со смежниками, руководством) и завершает программу, получив навыки сопровождения изменений. Каждый последующий модуль опирается на инструменты предыдущего.",{size:21}),{before:0,after:80}),

      // Architecture visual
      new Table({
        width:{size:TW,type:WidthType.DXA},
        columnWidths:[1300,160,1700,160,1600,160,1500,160,1560,160,1400],
        rows:[new TableRow({children:[
          ["М0\nКик-офф",C.mid,"2B6070"],
          [">",C.white,C.teal],
          ["М1\nЯ-руководитель",C.teal,C.white],
          [">",C.white,C.teal],
          ["М2\nКоманда в деле",C.navy,C.white],
          [">",C.white,C.teal],
          ["М3\nРост людей",C.teal,C.white],
          [">",C.white,C.teal],
          ["М4\nКоммуникации",C.navy,C.white],
          [">",C.white,C.teal],
          ["М5\nИзменения",C.gold,C.navy],
        ].map(([t,bg,fg],i)=>{
          const ws=[1300,160,1700,160,1600,160,1500,160,1560,160,1400];
          return new TableCell({
            borders:noBorders, shading:{fill:bg,type:ShadingType.CLEAR},
            margins:{top:100,bottom:100,left:60,right:60},
            width:{size:ws[i],type:WidthType.DXA},
            verticalAlign:VerticalAlign.CENTER,
            children:[p(run(t.replace("\n"," "),{bold:true,size:18,color:fg}),{align:AlignmentType.CENTER,before:0,after:0})]
          });
        })})]
      }),

      ...sp(1),
      subHead("Общие параметры"),
      infoTable([
        ["Продолжительность","6 модулей (Kick-off + 5 учебных дней) + межтренинговые активности; цикл ~5 месяцев"],
        ["Длительность модуля","Kick-off — 4 ак. часа; М1–М5 — 8 ак. часов каждый"],
        ["Периодичность","Один модуль раз в 3–4 недели"],
        ["Формат","Blended: очные тренинговые сессии + межтренинговая цифровая экосистема"],
        ["Группа","14–15 человек, единая когорта на весь цикл"],
        ["Ведущие","Бизнес-тренер (очные сессии) + куратор HR (межмодульное сопровождение)"],
        ["Цифровые инструменты","Telegram-бот (чат-бот), AI-ассистент, Telegram-чат группы"],
      ]),

      ...sp(2),
      p(run(""),{before:0,after:0,border:{bottom:{style:BorderStyle.SINGLE,size:4,color:C.teal}}}),
      ...sp(1),

      // ══════════════════════════════════════════════════════════
      // 4. МЕЖТРЕНИНГОВАЯ ЭКОСИСТЕМА
      // ══════════════════════════════════════════════════════════
      secHead("4. МЕЖТРЕНИНГОВАЯ ЭКОСИСТЕМА", C.green),
      ...sp(1),

      p(run("Очные сессии занимают не более 15–20% времени программы. Остальное время — рабочая практика участника. Задача экосистемы: сделать это время обучающим, а не просто промежутком между тренингами.",{size:21}),{before:80,after:100}),

      ecoTimeline(),

      ...sp(1),
      subHead("Формат 1. Чат-бот «Предтрен» (за 7 дней до каждого модуля)",C.green),
      p(run("Telegram-бот автоматически активируется за 7 дней до каждой очной сессии. Каждый день участник получает одно задание — короткое и конкретное. Перед модулем тренер получает автоматическую сводку ответов: он знает болевые точки группы ещё до начала тренинга и не тратит время на диагностику.",{size:21}),{before:0,after:80}),

      botFlow([
        ["День 1","Провокационный вопрос","«Вспомните ситуацию, когда вы сделали что-то за сотрудника вместо того, чтобы делегировать. Почему так вышло?»"],
        ["День 2","Мини-кейс","«Начальник цеха Иванов снова переделывает за своим мастером всё планирование. Что здесь происходит?»"],
        ["День 3","Самодиагностика","«Оцените по шкале 1–5: насколько ваши сотрудники понимают, чего именно от них ждут?»"],
        ["День 4","Наблюдение","«Сегодня обратите внимание: сколько раз за день вы взяли задачу, которую могли бы передать. Запишите ответ вечером.»"],
        ["День 5","Теория за 3 минуты","Видео тренера: «Матрица делегирования — суть за 3 минуты»"],
        ["День 6","Вопрос к тренеру","«Какой вопрос по теме делегирования вы хотите разобрать на тренинге? Присылайте — лучшие войдут в программу дня.»"],
        ["День 7","Напоминание","«Завтра — тренинг! Возьмите с собой 1 реальную ситуацию из практики для разбора в группе.»"],
      ]),

      ...sp(1),
      subHead("Формат 2. Дневник руководителя в боте",C.navy),
      p(run("Раз в неделю бот присылает 2–3 рефлексивных вопроса по теме прошедшего модуля. Ответы сохраняются — участник видит хронологическую ленту своего прогресса. Тренер перед каждым модулем получает агрегированную сводку: что применяли, где застряли. Это материал для разбора в начале следующей сессии.",{size:21}),{before:0,after:80}),
      box([
        "Примеры еженедельных вопросов (после М2 «Команда в деле»):",
        "• Неделя 1: «Какую задачу вы делегировали на этой неделе? Что случилось?»",
        "• Неделя 2: «Назначили ли вы контрольную точку? Как прошла проверка?»",
        "• Неделя 3: «Была ли ситуация, когда хотелось взять задачу обратно? Что вас остановило (или не остановило)?»",
      ],C.light,C.navy),

      ...sp(1),
      subHead("Формат 3. Peer-пары (обмен практикой)",C.violet),
      p(run("Участники разбиваются на пары раз в две недели на 20 минут (очно или в Zoom). Структура встречи: один рассказывает реальную ситуацию из практики, второй помогает её разобрать в рамках изученных инструментов. Затем меняются. Пары ротируются после каждого модуля — к концу программы каждый участник поработал в паре с большинством коллег.",{size:21}),{before:0,after:80}),
      infoTable([
        ["Почему это работает","Коллеги из одной производственной среды понимают контекст лучше любого внешнего тренера. Обсуждение со «своим» снижает тревогу и повышает честность рефлексии."],
        ["Роль куратора HR","Куратор фиксирует факт встреч, помогает парам, у которых возникают затруднения. Не проверяет содержание разговора."],
        ["Материал для пар","Чек-лист из 5 вопросов для структурирования peer-сессии (выдаётся в конце каждого модуля)."],
      ],[2800,6560]),

      ...sp(1),
      subHead("Формат 4. Книжный клуб «По одной главе»",C.teal),
      p(run("К каждому модулю — одна рекомендованная книга и одна конкретная глава (не «прочитай всю книгу»). В начале следующего модуля 5 минут в группе: кто прочитал — делится одним инсайтом, который применил в работе. Никаких докладов и сочинений — только практика.",{size:21}),{before:0,after:80}),

      bookTable([
        ["М1 Я-руководитель","М. Голдсмит «Прыгни выше головы»","Гл. 1–2: «Почему мы убеждены в правоте своих взглядов». Идентичность перехода."],
        ["М2 Команда в деле","К. Бланшар «Одноминутный менеджер»","Вся книга (120 стр.): три инструмента в одном карманном томике."],
        ["М3 Рост людей","Д. Пинк «Драйв»","Гл. 4–5: автономия, мастерство, цель как мотивационные драйверы."],
        ["М4 Коммуникации","К. Паттерсон «Ключевые переговоры»","Гл. 3–4: как сохранить безопасность в сложном разговоре."],
        ["М5 Изменения","Дж. Коттер «Впереди перемен»","Гл. 3 + 7: создание ощущения срочности и формирование коалиции."],
      ]),

      ...sp(1),
      subHead("Формат 5. AI-ассистент тренера",C.violet),
      p(run("Между модулями участник может обратиться к AI-боту в любое время. Бот настроен на контент программы: знает изученные модели и инструменты, отвечает в рамках концепции программы. Основные сценарии использования:",{size:21}),{before:0,after:80}),
      ...[
        "«Как применить матрицу делегирования к сотруднику, который говорит, что всё понял, но раз за разом делает не так?»",
        "«Мне нужно провести сложный разговор с инженером, который системно срывает сроки. С чего начать?»",
        "«У нас внедряют новый регламент. Команда сопротивляется. Какие шаги из М5 подойдут?»",
      ].map(t=>p(run(t,{size:21,italic:true}),{numbering:{reference:"bullets2",level:0}})),
      ...sp(1),
      box("Бот не заменяет тренера: вопросы, требующие глубокого разбора или содержащие признаки серьёзного конфликта, автоматически фиксируются и передаются тренеру или куратору HR на следующей сессии.",C.lightV,C.violet),

      ...sp(2),
      p(run(""),{before:0,after:0,border:{bottom:{style:BorderStyle.SINGLE,size:4,color:C.teal}}}),
      ...sp(1),

      // ══════════════════════════════════════════════════════════
      // 5. МОДУЛИ
      // ══════════════════════════════════════════════════════════
      secHead("5. МОДУЛИ ПРОГРАММЫ"),
      ...sp(1),

      p(run("Каждый модуль описан в единой структуре: компетенции → темы → форматы → подготовка чат-бота (ДО) → межмодульное задание и peer-пара (ПОСЛЕ).",{size:21,italic:true}),{before:60,after:80}),

      moduleCard(
        "М0","KICK-OFF: «СТАРТ В УПРАВЛЕНИЕ»",
        "Вводная сессия · 4 академических часа",
        "Адаптация и гибкость (28–30); Восприятие нового (24–27)",
        "Знакомство. Карта управленческих вызовов. Диагностика по модели компетенций. Логика программы и правила. Инструктаж по Дневнику и боту.",
        "Мировое кафе; самодиагностика; презентация острых ситуаций в парах; договорённости о peer-парах",
        "Вопрос для активации: «Вспомни момент, когда ты впервые почувствовал себя руководителем. Что тогда произошло?»",
        "Зафиксировать в Дневнике 3 острые управленческие ситуации за последние 2 недели. Обменяться контактами peer-пары.",
        null, "8BAFC0"
      ),

      ...sp(1),

      moduleCard(
        "М1","Я — РУКОВОДИТЕЛЬ: НОВАЯ РОЛЬ И ИДЕНТИЧНОСТЬ",
        "Очный тренинг · 8 академических часов",
        "Принятие решений (1–3); Ориентация на результат (11–14); Адаптация и гибкость (28–30)",
        "Переход «эксперт → руководитель»: что меняется. Управленческое мышление vs экспертное. Личный стиль управления. Принятие решений в неопределённости. Инструмент «Карта решения».",
        "Кейс-анализ реальных ситуаций участников; ролевая игра «Руководитель в роли»; самодиагностика стиля; инструмент «Карта решения»",
        "День 1–7: провокационный вопрос + мини-кейс про переход в роль + самодиагностика стиля + видео тренера «Чем отличается мышление руководителя»",
        "Применить «Карту решения» к реальной управленческой задаче. Описать в Дневнике: ситуация → решение → результат.",
        "Peer-пара: разберите ситуацию, в которой хотелось «вернуться» в экспертную роль. Что помогает оставаться в роли руководителя?",
      ),

      ...sp(1),

      moduleCard(
        "М2","КОМАНДА В ДЕЛЕ: ПОСТАНОВКА, ДЕЛЕГИРОВАНИЕ, КОНТРОЛЬ",
        "Очный тренинг · 8 академических часов",
        "Эффективная организация работы (4–7); Ориентация на результат (11–14)",
        "Цикл управления. SMART+ для производственного контекста. Матрица делегирования. Уровни готовности (ситуационное лидерство). Контрольные точки без микроменеджмента. Обратная связь по факту: модель ОРУ.",
        "Практикум «Поставь задачу за 3 минуты»; симуляция производственного совещания; разбор кейсов участников; отработка ОРУ в парах",
        "7 дней: наблюдения за делегированием + мини-кейс + самодиагностика «Кому я могу делегировать и почему не делегирую» + видео о матрице делегирования",
        "Делегировать одну реальную задачу с матрицей, назначить контрольную точку, дать ОРУ по результату. Зафиксировать в Дневнике.",
        "Peer-пара: расскажите об опыте делегирования. Где было труднее всего? Что сработало?"
      ),

      ...sp(1),

      moduleCard(
        "М3","РОСТ ЛЮДЕЙ: РАЗВИТИЕ, МОТИВАЦИЯ, ОБРАТНАЯ СВЯЗЬ",
        "Очный тренинг · 8 академических часов",
        "Развитие и мотивация сотрудников (8–10); Эффективная коммуникация (20–23); Ориентация на клиента (15–19)",
        "Мотивационные драйверы (автономия, мастерство, цель). Нематериальные инструменты руководителя. Адаптация новичков. Развивающая беседа. Регулярная ОС. Индивидуальный план развития сотрудника (ИПР).",
        "Практикум «Беседа о развитии»; кейс «Как удержать ценного специалиста»; ролевая игра «Адаптационная встреча»; «Мотивационная карта»",
        "7 дней: кейс про демотивированного сотрудника + вопрос «Что мотивирует ваших людей прямо сейчас?» + глава из «Драйва» Пинка + видео о развивающей беседе",
        "Провести развивающую беседу с одним сотрудником. Составить черновик ИПР. Зафиксировать в Дневнике.",
        "Peer-пара: поделитесь историей о сотруднике, которого удалось «зажечь». Что сделали? Что это говорит о вашем стиле мотивации?"
      ),

      ...sp(1),

      moduleCard(
        "М4","КОММУНИКАЦИИ: ВНУТРИ И СНАРУЖИ КОМАНДЫ",
        "Очный тренинг · 8 академических часов",
        "Эффективная коммуникация (20–23); Ориентация на клиента (15–19); Принятие решений (1–3)",
        "Коммуникация в производственной среде. Переговоры со смежными подразделениями. Модель DESC. Сложный разговор: невыполнение задачи, конфликт. Коммуникация с руководством.",
        "Ролевые игры «Переговоры со смежниками», «Сложный разговор»; разбор конфликтных ситуаций участников; «5 шагов переговоров»; видеоанализ коммуникации",
        "7 дней: провокация про конфликт со смежниками + кейс «Что делать, если склад снова не отгрузил вовремя» + вопрос «Какой разговор вы откладываете уже давно?»",
        "Провести один сложный разговор с использованием DESC. Зафиксировать в Дневнике: что сделал иначе, что получилось.",
        "Peer-пара: разберите отложенный сложный разговор вместе. Как вы подготовитесь? Репетиция в паре."
      ),

      ...sp(1),

      moduleCard(
        "М5","ИЗМЕНЕНИЯ + ИПР: СТАНДАРТЫ И ПЛАН РАЗВИТИЯ",
        "Очный тренинг · 8 академических часов",
        "Восприятие нового (24–27); Адаптация и гибкость (28–30); Эффективная коммуникация (20–23)",
        "Психология изменений. Роль руководителя в сопровождении изменений. Перевод регламентов в язык команды. «Дорожная карта изменений». Работа с сопротивлением. Итоговая интеграция. Индивидуальный план развития на 6 месяцев.",
        "Кейс «Внедрение нового стандарта»; ролевая игра «Встреча с командой об изменениях»; работа над ИПР; финальная рефлексия; мини-презентации ИПР в группе",
        "7 дней: кейс про провальное внедрение регламента + вопрос «С чьим сопротивлением вы сталкивались в последнее время?» + глава из Коттера + «Чего ты ждёшь от финала программы?»",
        "Применить «Дорожную карту изменений» к одному актуальному изменению в своём подразделении.",
        "Нет: М5 — финальный модуль. Участник уходит с готовым ИПР и договорённостью о check-in с куратором через 1 месяц.",
        C.gold
      ),

      ...sp(2),
      p(run(""),{before:0,after:0,border:{bottom:{style:BorderStyle.SINGLE,size:4,color:C.teal}}}),
      ...sp(1),

      // ══════════════════════════════════════════════════════════
      // 6. СТРУКТУРА УЧЕБНОГО ДНЯ
      // ══════════════════════════════════════════════════════════
      secHead("6. СТРУКТУРА УЧЕБНОГО ДНЯ"),
      ...sp(1),

      infoTable([
        ["09:00–09:30","Практическая лаборатория: разбор межмодульных заданий и Дневника. Тренер использует сводку чат-бота. Что применили, что застряло, что удивило."],
        ["09:30–11:30","Теоретический блок 1: мини-лекция (20 мин) → упражнение → разбор в малых группах."],
        ["11:30–11:45","Перерыв"],
        ["11:45–13:15","Кейс-блок: разбор реальных ситуаций участников. Применение освоенных инструментов в новых контекстах."],
        ["13:15–14:00","Обед"],
        ["14:00–15:45","Практикум: отработка ключевого инструмента в парах/тройках с обратной связью тренера."],
        ["15:45–16:00","Перерыв"],
        ["16:00–17:00","Интеграция: рефлексия дня, фиксация в Дневнике, формулировка межмодульного задания, инструктаж по peer-паре."],
        ["17:00–17:30","Закрытие. Q&A. Тренер анонсирует темы чат-бота следующего модуля."],
      ],[2000,7360]),

      ...sp(2),
      p(run(""),{before:0,after:0,border:{bottom:{style:BorderStyle.SINGLE,size:4,color:C.teal}}}),
      ...sp(1),

      // ══════════════════════════════════════════════════════════
      // 7. МОДЕЛЬ КОМПЕТЕНЦИЙ
      // ══════════════════════════════════════════════════════════
      secHead("7. СООТНЕСЕНИЕ С КОРПОРАТИВНОЙ МОДЕЛЬЮ КОМПЕТЕНЦИЙ"),
      ...sp(1),

      competTable([
        ["М0 Kick-off","Адаптация и гибкость; Восприятие нового","28, 29, 30; 24, 25, 26, 27"],
        ["М1 Я-руководитель","Принятие решений; Ориентация на результат; Адаптация и гибкость","1, 2, 3; 11, 12, 13, 14; 28, 29, 30"],
        ["М2 Команда в деле","Эффективная организация работы; Ориентация на результат","4, 5, 6, 7; 11, 12, 13, 14"],
        ["М3 Рост людей","Развитие и мотивация сотрудников; Эффективная коммуникация; Ориентация на клиента","8, 9, 10; 20, 21, 22, 23; 15, 16, 17, 18, 19"],
        ["М4 Коммуникации","Эффективная коммуникация; Ориентация на клиента; Принятие решений","20, 21, 22, 23; 15, 16, 17, 18, 19; 1, 2, 3"],
        ["М5 Изменения","Восприятие нового; Адаптация и гибкость; Эффективная коммуникация","24, 25, 26, 27; 28, 29, 30; 20, 21, 22, 23"],
      ]),

      ...sp(1),
      p(run("Программа охватывает все 8 компетенций корпоративной модели. Межтренинговые активности (чат-бот, Дневник, peer-пары) обеспечивают непрерывную работу с компетенциями между очными сессиями и дают тренеру и HR данные для отслеживания динамики по каждому индикатору.",{size:21}),{before:0,after:80}),

      ...sp(2),
      p(run(""),{before:0,after:0,border:{bottom:{style:BorderStyle.SINGLE,size:4,color:C.teal}}}),
      ...sp(1),

      // ══════════════════════════════════════════════════════════
      // 8. ТЕОРИЯ И ИСТОЧНИКИ
      // ══════════════════════════════════════════════════════════
      secHead("8. ТЕОРЕТИЧЕСКАЯ ОСНОВА И ИСТОЧНИКИ"),
      ...sp(1),

      infoTable([
        ["Ситуационное лидерство","Hersey & Blanchard (1969, 1977) — уровни готовности сотрудников и адаптация стиля. Основа М2."],
        ["Модели ОС","ОРУ; SBI (CCL) — практичные в производственном контексте. М2, М3."],
        ["Самодетерминация","Deci & Ryan (1985) — автономия, компетентность, принадлежность. Основа М3."],
        ["Теория изменений Коттера","Kotter (1996) «Leading Change» — 8 шагов, адаптация для линейного руководителя. М5."],
        ["Кривая изменений","Kübler-Ross (адаптация) — стадии принятия. М5."],
        ["SMART-постановка задач","Doran (1981), расширен до SMART+. М2."],
        ["Принятие решений","Hammond, Keeney, Raiffa «Smart Choices» (1999). М1."],
        ["Групповая динамика","Tuckman (1965) — учтена в архитектуре программы и peer-парах."],
        ["Оценка обучения","Kirkpatrick (2006) — 4 уровня. Основа системы оценки результативности."],
        ["Межтренинговый трансфер","Broad & Newstrom «Transfer of Training» (1992); Wick, Pollock, Jefferson «The Six Disciplines» (2010). Методологическая основа экосистемы."],
      ]),

      ...sp(2),
      box([
        "Список литературы для участников (выдаётся на Kick-off):",
        "Бланшар К. «Одноминутный менеджер» • Голдсмит М. «Прыгни выше головы!» • Пинк Д. «Драйв» • Паттерсон К. «Ключевые переговоры» • Коттер Дж. «Впереди перемен» • Минцберг Г. «Менеджмент: природа и практика»",
      ]),

      ...sp(2),

      // ══════════════════════════════════════════════════════════
      // ИТОГОВЫЙ БАННЕР
      // ══════════════════════════════════════════════════════════
      new Table({ width:{size:TW,type:WidthType.DXA}, columnWidths:[TW],
        rows:[new TableRow({children:[new TableCell({
          borders:noBorders, shading:{fill:C.navy,type:ShadingType.CLEAR},
          margins:{top:280,bottom:280,left:360,right:360},
          children:[
            p(run("ПРОГРАММА «ВЕКТОР УПРАВЛЕНИЯ» — ЧЕМ ОТЛИЧАЕТСЯ",{bold:true,size:22,color:C.gold}),{align:AlignmentType.CENTER,before:0,after:120}),
            p([
              run("Системность: ",{bold:true,size:20,color:C.mid}),
              run("6 модулей, 5 месяцев, единая когорта.   ",{size:20,color:C.white}),
              run("Цифровой слой: ",{bold:true,size:20,color:C.mid}),
              run("чат-бот, AI-ассистент, Дневник в боте.",{size:20,color:C.white}),
            ],{before:0,after:60}),
            p([
              run("Peer-практика: ",{bold:true,size:20,color:C.mid}),
              run("живое сообщество руководителей внутри компании.   ",{size:20,color:C.white}),
              run("Перенос: ",{bold:true,size:20,color:C.mid}),
              run("каждый инструмент — в реальную рабочую ситуацию.",{size:20,color:C.white}),
            ],{before:0,after:0}),
          ]
        })]})]}),
    ]
  }]
});

Packer.toBuffer(doc).then(buf=>{
  fs.writeFileSync("/home/claude/Medlife_Вектор_Управления_v2.docx",buf);
  console.log("Done!");
});
