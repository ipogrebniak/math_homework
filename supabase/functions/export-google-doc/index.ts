import { createClient } from "npm:@supabase/supabase-js@2";

// Источник: лист «Задачи» присланной Excel-базы, A2:F19.
// При изменении серверного банка синхронизируйте этот справочник.
const TASKS: Record<string, {topic:string;level:string;text:string;answer:number;explanation:string;review:string}> = {
  "TR-01": {
    "topic": "тригонометрия",
    "level": "простая",
    "text": "Найдите sin 30°. Введите десятичное число.",
    "answer": 0.5,
    "explanation": "1. В прямоугольном треугольнике катет напротив 30° равен половине гипотенузы.\n2. По определению синуса делим этот катет на гипотенузу и получаем 0,5.",
    "review": "Определение синуса, значения sin 30° и sin 60°."
  },
  "TR-02": {
    "topic": "тригонометрия",
    "level": "простая",
    "text": "Найдите cos 60°. Введите десятичное число.",
    "answer": 0.5,
    "explanation": "1. Для дополнительных углов cos 60° = sin 30°.\n2. Подставляем sin 30° = 1/2 и получаем 0,5.",
    "review": "Косинус дополнительных углов, табличные значения."
  },
  "TR-03": {
    "topic": "тригонометрия",
    "level": "средняя",
    "text": "Вычислите 2·sin(30°)·cos(30°). Округлите ответ до сотых.",
    "answer": 0.87,
    "explanation": "1. По формуле двойного угла 2·sin 30°·cos 30° = sin 60°.\n2. Точное значение sin 60° = √3/2 = 0,8660…\n3. Округляем до сотых и получаем 0,87.",
    "review": "Формула двойного угла, табличные значения и округление."
  },
  "TR-04": {
    "topic": "тригонометрия",
    "level": "средняя",
    "text": "Известно, что cos α = 0,8. Найдите sin² α.",
    "answer": 0.36,
    "explanation": "1. Из тождества sin² α + cos² α = 1 выражаем sin² α.\n2. Получаем 1 − 0,8² = 1 − 0,64 = 0,36.",
    "review": "Основное тригонометрическое тождество и возведение в квадрат."
  },
  "TR-05": {
    "topic": "тригонометрия",
    "level": "сложная",
    "text": "Сколько решений уравнения sin(2x) = 1/2 на промежутке 0° ≤ x < 360°?",
    "answer": 4,
    "explanation": "1. Подставим t = 2x. Тогда 0° ≤ t < 720°.\n2. В первом периоде sin t = 1/2 при t = 30° и 150°, во втором — при 390° и 510°.\n3. Каждому значению t соответствует одно x, поэтому решений 4.",
    "review": "Периодичность синуса, замена переменной и подсчёт корней на интервале."
  },
  "TR-06": {
    "topic": "тригонометрия",
    "level": "сложная",
    "text": "Угол α острый, tg α = 2. Найдите cos(2α).",
    "answer": -0.6,
    "explanation": "1. Делим числитель и знаменатель выражения (cos² α − sin² α)/(cos² α + sin² α) на cos² α.\n2. Получаем cos(2α) = (1 − tg² α)/(1 + tg² α).\n3. Подставляем 2 и получаем −3/5 = −0,6.",
    "review": "Формула косинуса двойного угла через тангенс."
  },
  "LG-01": {
    "topic": "логарифмы",
    "level": "простая",
    "text": "Вычислите log₂ 32.",
    "answer": 5,
    "explanation": "1. Логарифм равен показателю, в который надо возвести 2, чтобы получить 32.\n2. Поскольку 2⁵ = 32, ответ 5.",
    "review": "Определение логарифма, связь со степенью."
  },
  "LG-02": {
    "topic": "логарифмы",
    "level": "простая",
    "text": "Вычислите log₃(1/27).",
    "answer": -3,
    "explanation": "1. Записываем 27 как 3³.\n2. Тогда 1/27 = 3⁻³, поэтому логарифм равен −3.",
    "review": "Отрицательные показатели степени и логарифмы дробей."
  },
  "LG-03": {
    "topic": "логарифмы",
    "level": "средняя",
    "text": "Решите уравнение log₂(x − 1) = 3.",
    "answer": 9,
    "explanation": "1. Для логарифма необходимо x − 1 > 0, то есть x > 1.\n2. Переходим к степени и получаем x − 1 = 2³ = 8.\n3. Отсюда x = 9, что удовлетворяет условию x > 1.",
    "review": "Область допустимых значений и переход от логарифма к степени."
  },
  "LG-04": {
    "topic": "логарифмы",
    "level": "средняя",
    "text": "Вычислите log₅ 125 − log₅ 25 + log₅ 5.",
    "answer": 2,
    "explanation": "1. Представляем аргументы как степени 5: 125 = 5³, 25 = 5², 5 = 5¹.\n2. После подстановки получаем 3 − 2 + 1 = 2.",
    "review": "Табличные степени, вычисление логарифмов и порядок действий."
  },
  "LG-05": {
    "topic": "логарифмы",
    "level": "сложная",
    "text": "Решите уравнение log₂(x − 1) + log₂(x − 3) = 3.",
    "answer": 5,
    "explanation": "1. Оба аргумента должны быть положительными, поэтому x > 3.\n2. Объединяем логарифмы и получаем (x − 1)(x − 3) = 8.\n3. Раскрываем скобки и раскладываем x² − 4x − 5 = (x − 5)(x + 1).\n4. Из корней 5 и −1 условию x > 3 удовлетворяет 5.",
    "review": "ОДЗ, сумма логарифмов и решение квадратного уравнения."
  },
  "LG-06": {
    "topic": "логарифмы",
    "level": "сложная",
    "text": "Найдите сумму всех действительных решений уравнения (log₂ x)² − 5·log₂ x + 6 = 0.",
    "answer": 12,
    "explanation": "1. Область допустимых значений: x > 0. Вводим t = log₂ x.\n2. Уравнение (t − 2)(t − 3) = 0 даёт t = 2 и t = 3.\n3. Возвращаемся к x и получаем 2² = 4, 2³ = 8. Оба корня положительны, их сумма 12.",
    "review": "Замена переменной, квадратное уравнение и обратный переход к x."
  },
  "TX-01": {
    "topic": "текстовые задачи",
    "level": "простая",
    "text": "Тетрадь стоила 240 рублей. Цену снизили на 15%. Сколько рублей стоит тетрадь после скидки?",
    "answer": 204,
    "explanation": "1. Скидка составляет 240 · 0,15 = 36 рублей.\n2. Вычитаем скидку: 240 − 36 = 204 рубля.",
    "review": "Расчёт скидки и процентов от числа."
  },
  "TX-02": {
    "topic": "текстовые задачи",
    "level": "простая",
    "text": "Велосипедист ехал 2,5 часа со скоростью 16 км/ч. Сколько километров он проехал?",
    "answer": 40,
    "explanation": "1. При постоянной скорости расстояние равно произведению скорости и времени.\n2. Умножаем 16 на 2,5 и получаем 40 км.",
    "review": "Формула расстояния s = vt и единицы измерения."
  },
  "TX-03": {
    "topic": "текстовые задачи",
    "level": "средняя",
    "text": "Два велосипедиста одновременно выехали навстречу друг другу из пунктов в 72 км друг от друга. Их скорости 14 и 10 км/ч. Через сколько часов они встретятся?",
    "answer": 3,
    "explanation": "1. За каждый час расстояние между ними уменьшается на 14 + 10 = 24 км.\n2. Делим исходное расстояние на скорость сближения: 72 / 24 = 3 часа.",
    "review": "Скорость сближения при движении навстречу."
  },
  "TX-04": {
    "topic": "текстовые задачи",
    "level": "средняя",
    "text": "Цену товара повысили на 20%. Затем новую цену снизили на 20%, и получилось 960 рублей. Найдите исходную цену в рублях.",
    "answer": 1000,
    "explanation": "1. Повышение умножает исходную цену на 1,2, снижение новой цены — на 0,8.\n2. Общий множитель равен 1,2 · 0,8 = 0,96.\n3. Исходная цена равна 960 / 0,96 = 1000 рублей.",
    "review": "Последовательные процентные изменения и обратный расчёт."
  },
  "TX-05": {
    "topic": "текстовые задачи",
    "level": "сложная",
    "text": "Два насоса вместе наполняют бак за 6 часов. Первый насос в одиночку наполняет бак за 10 часов. За сколько часов наполнит бак второй насос при постоянной производительности?",
    "answer": 15,
    "explanation": "1. Вместе насосы наполняют 1/6 бака в час, первый — 1/10.\n2. На второй приходится 1/6 − 1/10 = 1/15 бака в час.\n3. Для целого бака второму насосу нужно 15 часов.",
    "review": "Совместная работа, производительность и дроби."
  },
  "TX-06": {
    "topic": "текстовые задачи",
    "level": "сложная",
    "text": "Смешали 10%-й и 35%-й растворы соли и получили 20 кг 25%-го раствора. Сколько килограммов 35%-го раствора использовали?",
    "answer": 12,
    "explanation": "1. Пусть x — масса 35%-го раствора. Тогда масса 10%-го раствора равна 20 − x.\n2. Соль сохраняется при смешивании: 0,35x + 0,10(20 − x) = 0,25 · 20.\n3. Отсюда 0,25x + 2 = 5, поэтому x = 12 кг. Проверка: 4,2 + 0,8 = 5 кг соли.",
    "review": "Концентрация раствора, баланс массы вещества и линейные уравнения."
  }
};

const cors = {
  "Access-Control-Allow-Origin": "*",
  "Access-Control-Allow-Headers": "authorization, x-client-info, apikey, content-type",
  "Access-Control-Allow-Methods": "POST, OPTIONS"
};
function reply(data: unknown, status = 200) {
  return new Response(JSON.stringify(data), {status, headers: {...cors, "Content-Type": "application/json"}});
}
Deno.serve(async (req) => {
  if (req.method === "OPTIONS") return new Response(null, {headers: cors});
  if (req.method !== "POST") return reply({error: "Method not allowed"}, 405);
  try {
    const auth = req.headers.get("Authorization");
    if (!auth?.startsWith("Bearer ")) return reply({error: "Необходима авторизация"}, 401);
    const supabase = createClient(Deno.env.get("SUPABASE_URL")!, Deno.env.get("SUPABASE_ANON_KEY")!, {
      global: {headers: {Authorization: auth}}, auth: {persistSession: false, autoRefreshToken: false}
    });
    const {data: {user}, error: authError} = await supabase.auth.getUser(auth.slice(7));
    if (authError || !user) return reply({error: "Необходима авторизация"}, 401);
    if (!user.email || !user.email_confirmed_at) return reply({error: "Подтвердите адрес электронной почты"}, 403);
    // Старый assignmentId намеренно не используется: отчёт по всей истории аккаунта.
    const attempts = [];
    const cutoff = new Date().toISOString();
    let offset = 0;
    const pageSize = 200;
    while (true) {
      const {data: page, error} = await supabase.from("trainer_events")
        .select("id,assignment_id,task_id,topic,level,raw_answer,correct,created_at")
        .eq("user_id", user.id).eq("event_type", "answer").lte("created_at", cutoff)
        .order("created_at", {ascending: true}).order("id", {ascending: true})
        .range(offset, offset + pageSize - 1);
      if (error) {
        console.error("Database read failed:", error.message);
        return reply({error: "Ошибка чтения данных"}, 500);
      }
      if (!page?.length) break;
      for (const row of page) {
        const task = Object.hasOwn(TASKS, row.task_id) ? TASKS[row.task_id] : null;
        // Не сопоставляем разные версии задач только по похожему ID.
        const matches = task && task.topic === row.topic && task.level === row.level;
        attempts.push({...row, task: matches ? task : null});
      }
      offset += page.length;
    }
    if (!attempts.length) return reply({error: "Нет сохранённых попыток"}, 404);
    const source = JSON.stringify({version: "analytics-v3", userId: user.id, email: user.email, attempts});
    const digest = await crypto.subtle.digest("SHA-256", new TextEncoder().encode(source));
    const reportKey = Array.from(new Uint8Array(digest), b => b.toString(16).padStart(2, "0")).join("");
    const scriptUrl = Deno.env.get("GOOGLE_SCRIPT_URL");
    const secret = Deno.env.get("GOOGLE_SCRIPT_SECRET");
    if (!scriptUrl || !secret) return reply({error: "Интеграция не настроена"}, 500);
    const response = await fetch(scriptUrl, {method: "POST", headers: {"Content-Type":"application/json"},
      body: JSON.stringify({secret, reportKey, email: user.email, attempts}), signal: AbortSignal.timeout(60000)});
    const result = await response.json();
    if (!response.ok || !result.ok || typeof result.url !== "string" || !/^https:\/\/docs\.google\.com\/document\/d\//.test(result.url)) {
      console.error(JSON.stringify({reportKey, status: "failed", googleHttpStatus: response.status, googleError: result.error || "Invalid response"}));
      return reply({error: "Не удалось создать документ. Попробуйте ещё раз."}, 502);
    }
    console.log(JSON.stringify({reportKey, status: "success", reused: result.reused, attempts: attempts.length}));
    return reply({ok: true, url: result.url, reused: result.reused, count: attempts.length});
  } catch (error) {
    console.error("Google Docs export failed:", error instanceof Error ? error.message : String(error));
    return reply({error: "Ошибка интеграции с Google Docs"}, 500);
  }
});
