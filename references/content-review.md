# Content review before Word insertion

Freeze a readable draft of structured blocks, then switch from authoring to a separate reviewer pass. Read afresh against user requirements, factual evidence, template topics and relevant local preferences. Do not treat author explanations or prior self-assessment as proof. This is a separate self-review, not a claim of genuinely independent blind peer review. Delegate only when authorized for the current task.

Check sentence clarity, missing subjects, ambiguous references, awkward expression and redundancy. Rewrite stiff, telegraphic, or mechanical "AI-flavored" prose into natural, fluent human academic expression without changing facts or inventing support; preserve protected quotations and template labels. Check paragraph logic, unsupported conclusions, contradictions, causal links, transitions and repetition. Enforce strict evidence boundaries: never conflate text mention counts with narrative appearances, never state sample correlation as causation, and never extrapolate historical indicators into predictive or investment advice.

Check structural depth and template fidelity:
- Do not invent extra bold subheadings (`1.1`, `1.2`, etc.) when the template uses flat numbered paragraphs (`（1）（2）（3）`) under its main sections.
- Summary / conclusion sections (`五、总结：` / `实验总结`) must never be 1–2 perfunctory boilerplate lines; expand them into 2–3 substantive paragraphs covering concrete technical takeaways, real debugging/engineering pitfalls resolved during execution, and evidence-bounded limitations or next steps.
- Audit every included code snippet line-for-line against the real executed script: ensure core logic is intact (no broken loops, duplicated lines, or unexplained variables), line lengths do not awkwardly wrap inside the code box, and database/API credentials are masked (`<user>:<pwd>`).

Check manual-experiment voice & anti-automation-trace hygiene (for course/lab reports):
- Write in the natural, grounded voice of a careful student who executed the lab manually following the teacher's guide. Never expose agent harnesses, wrapper CLI flags (`RunStep`, `--reset-cookies`, driver script names), earlier failed workaround history (e.g., "早期桌面 UI 自动化树"), internal DB inspection engines (e.g., "32 位 Jet OLEDB"), or repair-prompt emphasis words ("真正/原生" spam).
- Keep screenshot captions concise and natural (e.g., "哈尔滨理工大学教务在线登录界面" instead of "已填充学号、暂停等待人工输入密码与验证码"); never imply automated credential filling where the teacher's lab guide calls for manual student input or breakpoint replay.
- Strip AI/corporate buzzwords ("全链路闭环", "业务闭环编排", "工程落地", "乘积级", "横向扩展测试数据集", "规范性与可审计性大幅提升") and replace them with clear, plain academic Chinese while keeping every factual number, screenshot, order ID, and result 100% honest and unfabricated.
- Cross-check the teacher's lab guide before finalizing prose so operational details (mouse click vs Enter, breakpoint before dynamic CAPTCHA, English input mode for regex brackets, menu reset steps) match the assignment naturally.

Check document-wide terminology, names, numbers, implemented/planned distinctions, section-topic alignment and requested coverage.

Record concrete findings in the task-local QA ledger with passage, defect, repair and recheck result. Repair and reread changed passages in context; search all affected occurrences when facts or terminology change. Stop when no actionable content defect remains and required claims have evidence. Unknown facts stay explicitly unknown or blank. Keep private memory details out of shareable review records.

Only then insert reviewed prose into Word. Later prose changes require a review of affected content before reinsertion. Formatting-only tasks do not authorize rewriting. This content gate precedes and does not replace the existing rendered-page verification. Keep review drafts task-local unless requested as deliverables.
