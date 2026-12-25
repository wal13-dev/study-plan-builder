# Planning Method: From a Goal to a Week-by-Week Workbook

The generator can make almost any plan look orderly. This guide is about making
the plan **credible, doable, and evidence-producing**. Use it before writing
the JSON spec.

## 1. Start with the learner and the destination

Ask only what changes the design:

- **Destination:** What role, project, exam, or capability should exist at the
  end? What does a good outcome look like in observable terms?
- **Starting point:** What has the learner already built or studied? What can
  they do without notes? What do they repeatedly get stuck on?
- **Time budget:** What is the real available time on weekdays, Saturdays, and
  Sundays? Which weeks are holidays, exam weeks, or travel weeks?
- **Constraints:** Budget for courses or hardware, device/OS, internet access,
  preferred language, accessibility needs, and deadlines.
- **Evidence:** What are they willing to show — code, demos, tests, reports,
  recordings, a portfolio, applications? “Be able to say it” is weaker than
  “ship a small working artifact.”

If a learner supplies a resume or project list, separate **verified facts** from
possible targets. Do not put aspirational numbers (latency, mAP, user counts)
into a plan as if they already exist. Mark them as targets to measure.

## 2. Design backwards from the evidence

1. Write 3–6 milestone statements: “By [time], the learner can show [artifact]
   that meets [observable criteria].”
2. For each milestone, identify the smallest demo that proves it. For example:
   - “Understand interrupts” → a button/EXTI demo with a measured ISR latency
     and a written explanation of the path from pin to ISR.
   - “Understand RTOS queues” → two tasks passing typed messages with a stress
     test and observed overflow policy.
   - “Understand embedded AI deployment” → one model on a target board with
     input size, quantization, latency, RAM/Flash, and a repeated benchmark.
3. Work backwards into weeks and days. Every practice task should feed a
   milestone or a clearly named sub-skill; delete tasks that only create motion.

## 3. Sequence phases by dependency, not by textbook order

Use a small number of phases (typically 3–6) that each answer a different
question:

- **Foundation:** Can the learner read and write safe code and explain memory?
- **Execution:** Can they make hardware or a runtime do something reliably?
- **Systems:** Can they connect components, handle timing/failures, and measure?
- **Portfolio and interviews:** Can they explain, demonstrate, and defend it?

Later phases must reuse earlier skills. If a week's project needs a skill not
yet taught, either move the skill earlier or lower the project scope. A plan
that introduces five unrelated tools in one week usually produces familiarity
without capability.

The embedded example follows:

1. C and memory foundations (with single tests and a ring buffer).
2. MCU peripherals and communication (one peripheral chain at a time).
3. RTOS tasks, synchronization, and practical reliability.
4. Project-depth week: turn two projects into stories with evidence.
5. Communication, Linux userspace/drivers, architecture, embedded AI.
6. Interview execution and portfolio maintenance.

Notice that embedded AI comes *after* software and systems foundations. That is
a design decision, not a universal rule: for another learner, data work may
come earlier.

## 4. Build a realistic weekly rhythm

A good rhythm alternates input, production, and reflection:

| Block | Default shape | Must produce |
|---|---|---|
| Weekday | Short focused sessions: recall → read/watch → code → log | A note, code, test, or question |
| Weekend project | Longer protected block; hands on keyboard | A working increment + tests/logs + commit |
| Weekly review | Slower session: retrieval, failure review, plan next week | Self-test answers, review card, next-week focus |

Guidelines:

- Protect one longer block per week for practice. Split attention every 20–30
  minutes between watching and doing.
- Reduce load during holidays or crunch weeks. The example reduces Spring
  Festival weeks from 14 h to 12 h / 8 h and replaces new heavy labs with
  portfolio/interview maintenance.
- State a **minimum viable rhythm** for busy weeks (for example 6 h/week) so a
  bad week does not collapse the whole plan.
- Include a rest or catch-up buffer. Do not schedule all seven days at full
  intensity every week.
- Never let the plan require all activities to be finished perfectly before the
  next phase starts. Mark low-priority reading as optional/backup.

## 5. Write daily tasks that pass the “where + do + show” test

Each daily task should answer three questions:

1. **Where exactly?** A named resource and section, chapter, page, or video
   episode. “Watch some videos” is not a location.
2. **What do I do?** An active operation: explain, derive, code, test, measure,
   compare, draw, debug, simulate, or teach back.
3. **What exists at the end?** A file, code snippet, waveform, diagram, test
   list, benchmark table, recording, or written answer.

Weak: “Study I²C.”

Strong: “Watch episodes on I²C start/stop/ACK and clock stretching; in your own
words write the transaction sequence; use HAL or registers to read the sensor
register over I²C; add timeouts and a retry; capture SDA/SCL or log the ACK/NACK
status; note one hardware difference from the manual.”

Keep difficulty increasing within a week: recall/read → guided practice →
independent production → review. Schedule retrieval of earlier topics instead
of only new content. For code-heavy topics, make the learner write, run, and
break the code; reading finished code is not the same skill.

## 6. Curate resources instead of dumping links

For each resource record:

- **Language and type** so the learner knows whether it is a video, manual, or
  reference.
- **Priority:** one primary path; a small number of optional expansions; a
  clearly labeled backup/reference layer. Do not present ten equivalent
  tutorials as equally required.
- **Exact sections:** chapter/lesson/episode numbers checked against the
  resource where possible. If the source is an outline-only course page that
  hides the videos, use an accessible playlist or another source instead; be
  honest about access.
- **How to use it:** read/watch to what depth, what to skip, and what output to
  produce immediately afterward.

Language fairness matters: if the learner studies in Chinese, primary
explanations should be in Chinese where available; English official docs can be
marked as reference/backup with a suggested lookup strategy. Do not pretend an
English reference is a step-by-step beginner course.

## 7. Make practice and retrieval frequent

- **Generation over recognition:** after reading, close the material and write
  the explanation or reproduce the code.
- **Interleaving:** mix related question types during weekly review.
- **Spaced revisits:** schedule short callbacks to older topics in later weeks.
- **Error journals:** keep mistakes, root causes, and a corrected explanation.
- **Explain-to-learn:** a 60–90 second spoken answer exposes gaps that
  recognition hides.
- **Deliberate failure:** in labs, test invalid input, full buffers, timeouts,
  disconnect/reconnect, repeated commands, and stuck buses where relevant.
- **Transfer:** change one condition (different pin, baud, payload length, or
  sensor) and check whether the learner can adapt rather than copy.

## 8. Pair every technical target with evidence

For a target metric, write down:

- dataset/protocol version, split, and whether data is synthetic or real;
- hardware, toolchain, runtime, input size, batching, and precision;
- what is included in latency (pre/post-processing? camera? queue?);
- repetition count and statistic (mean/median/p95);
- acceptance threshold and what counts as failure.

Never convert a goal (“target under 50 ms”) into a result (“achieves 33 ms”).
If existing project facts are uncertain, phrase the task as **verify and
measure**. In resumes and interviews, only claims traceable to a test, log,
file, or documented calculation should survive.

## 9. Plan for real life

- Build in a catch-up mechanism: if a week is missed, what is the smallest
  recovery action?
- Do not pile a second new curriculum on a week that already has a project
  deadline.
- Keep job applications or external actions in a dedicated field. They can run
  in parallel with learning, but should not silently consume study hours.
- Make progress visible: status dropdown per task, planned vs actual hours,
  weekly completion rate, and a reflective note.
- Revisit the plan weekly. Change the spec and rebuild; do not let a stale
  spreadsheet silently drift from the real plan.

## 10. Quality checklist before delivery

- [ ] The goal, starting point, time budget, and constraints are reflected.
- [ ] Phase order is justified by dependencies.
- [ ] Weekly hours are realistic and total matches the dashboard.
- [ ] Every day has `hours`, `kind`, `where`, `task`, `deliver`.
- [ ] `where` includes exact sections or episodes, not only a course name.
- [ ] Hands-on production, retrieval, and reflection appear every week.
- [ ] Resources mix is deliberate: primary path, optional, backup.
- [ ] Links open and are relevant; untested links are labeled if necessary.
- [ ] Milestone criteria are observable and have a fallback.
- [ ] No personal data is present in a public example; statuses are reset.
- [ ] No invented metrics, credentials, or resource availability claims.
- [ ] `--check` passes; workbook opens; formulas recalc to expected values;
      dropdowns, filters, links, and layout were visually inspected.
- [ ] The user knows to update statuses/actual hours in Daily Tasks and to
      review Weekly Check-in.

## 11. Common failure modes

| Smell | Likely problem | Repair |
|---|---|---|
| “Learn C in week 1” | Unscoped wish, not a task | Name sections + concrete tests |
| Resource dump | No priority or depth | Pick one primary, mark backup |
| Only video/reading rows | Passive plan | Add closed-book recall, coding, tests |
| Unrealistic hours | Hidden time costs | Measure a real day; reduce scope; add buffer |
| Every week a new stack | No transfer or depth | Remove optional tool; tell one coherent project |
| Metrics without conditions | Unverifiable claims | Record dataset/hardware/runtime and repeat |
| Beautiful workbook, no review | Tracking without learning | Weekly self-test, bug story, plan adjustment |
| Generic AI text | Disconnected from learner’s resume | Anchor tasks in their projects and gaps |
| Unchanged statuses for months | Plan abandoned | Shrink minimum rhythm; rebuild after review |

The workbook is a contract with your future self. Keep it specific enough to
start today and flexible enough to rebuild tomorrow.
