# -*- coding: utf-8 -*-
"""Arabic text for the Production Plan workbook (used by i18n_ar.localize)."""

SHEETS = {"Dashboard": "لوحة المعلومات", "Projects": "المشاريع", "Timeline": "الجدول الزمني",
          "Milestones": "المعالم", "Risks & Issues": "المخاطر والمشكلات", "Team": "الفريق",
          "Change Log": "سجل التغييرات", "Settings": "الإعدادات", "Guide": "الدليل", "Calc": "حسابات"}

# Values that formulas compare (statuses, health, priorities, lists) - translated identically everywhere.
VALUES = {
    # project status
    "Not Started": "لم يبدأ", "In Progress": "قيد التنفيذ", "In Review": "قيد المراجعة", "Rework": "إعادة عمل",
    "On Hold": "معلّق", "Completed": "مكتمل", "Cancelled": "ملغى",
    # health
    "On Track": "ضمن المسار", "At Risk": "معرّض للخطر", "Delayed": "متأخر",
    # priority / risk rating
    "Critical": "حرجة", "High": "عالية", "Medium": "متوسطة", "Low": "منخفضة",
    # RAID
    "Risk": "خطر", "Issue": "مشكلة", "Assumption": "افتراض", "Dependency": "اعتمادية",
    "Open": "مفتوح", "Monitoring": "تحت المراقبة", "Closed": "مغلق",
    # change log
    "Scope": "النطاق", "Schedule": "الجدول الزمني", "Resource": "الموارد", "Quality": "الجودة",
    "Baseline": "خط الأساس", "Other": "أخرى", "Pending": "قيد الانتظار", "Approved": "معتمد", "Rejected": "مرفوض",
    # weekend
    "Fri-Sat": "الجمعة-السبت", "Sat-Sun": "السبت-الأحد", "Thu-Fri": "الخميس-الجمعة",
    # milestone status
    "Achieved": "تحقق", "Achieved late": "تحقق متأخرًا", "No date": "بلا تاريخ", "Overdue": "متجاوز الموعد",
    "Due soon": "مستحق قريبًا", "Upcoming": "قادم",
    # team load
    "Over-allocated": "تحميل زائد", "At capacity": "بكامل الطاقة", "Available": "متاح",
    # look-ahead events and misc values
    "Kick-off": "انطلاق", "Delivery": "التسليم", "Milestone": "معلم", "Portfolio": "المحفظة",
    "Unassigned": "غير مُسند", "Done": "منجز", "OK": "سليم", "Later": "لاحقًا",
    # deliverable types
    "AR Experience": "تجربة واقع معزز", "VR Experience": "تجربة واقع افتراضي", "XR Experience": "تجربة واقع ممتد",
    "Video Production": "إنتاج فيديو", "3D Model Library": "مكتبة نماذج ثلاثية الأبعاد",
    "Interactive Content": "محتوى تفاعلي", "Application": "تطبيق", "Graphics & Animation": "رسوميات ورسوم متحركة",
    "E-Learning Module": "وحدة تعلم إلكتروني",
    # phases
    "Initiation": "البدء", "Pre-Production": "ما قبل الإنتاج", "Production": "الإنتاج",
    "Post-Production": "ما بعد الإنتاج", "Review & QA": "المراجعة والجودة",
    # months (Gantt and pipeline labels; Arabic has no short month names)
    "Jan": "يناير", "Feb": "فبراير", "Mar": "مارس", "Apr": "أبريل", "May": "مايو", "Jun": "يونيو",
    "Jul": "يوليو", "Aug": "أغسطس", "Sep": "سبتمبر", "Oct": "أكتوبر", "Nov": "نوفمبر", "Dec": "ديسمبر",
}

# Fictional sample data
SAMPLE = {
    "Project Alpha": "المشروع (أ)", "Project Bravo": "المشروع (ب)", "Project Charlie": "المشروع (ج)",
    "Project Delta": "المشروع (د)", "Project Echo": "المشروع (هـ)", "Project Foxtrot": "المشروع (و)",
    "Project Golf": "المشروع (ز)", "Project Hotel": "المشروع (ح)", "Project India": "المشروع (ط)",
    "Project Juliet": "المشروع (ي)", "Project Kilo": "المشروع (ك)", "Project Lima": "المشروع (ل)",
    "Project Mike": "المشروع (م)", "Project Oscar": "المشروع (ن)",
    "Program A": "البرنامج (أ)", "Program B": "البرنامج (ب)", "Program C": "البرنامج (ج)",
    "Team Member 1": "عضو الفريق 1", "Team Member 2": "عضو الفريق 2", "Team Member 3": "عضو الفريق 3",
    "Team Member 4": "عضو الفريق 4", "Team Member 5": "عضو الفريق 5",
    "Project Manager": "مدير مشروع", "AR/VR Developer": "مطوّر واقع معزز/افتراضي", "Video Producer": "منتج فيديو",
    "3D Artist": "فنان ثلاثي الأبعاد", "Instructional Designer": "مصمم تعليمي",
    "[Department name]": "[اسم الإدارة]", "[Reporting period]": "[فترة التقرير]",
    "Storyboard approval": "اعتماد القصة المصورة", "Beta review": "مراجعة النسخة التجريبية",
    "Prototype sign-off": "اعتماد النموذج الأولي", "SME review complete": "اكتمال مراجعة الخبير المختص",
    "Script approval": "اعتماد النص", "Final cut approval": "اعتماد النسخة النهائية",
    "Sample: scenes 6-10 in production.": "مثال: المشاهد 6-10 قيد الإنتاج.",
    "Sample: scope increased - change request pending.": "مثال: زاد النطاق - طلب التغيير قيد الانتظار.",
    "Sample: with the reviewer for comments.": "مثال: لدى المراجع لإبداء الملاحظات.",
    "Sample: fixing review comments.": "مثال: معالجة ملاحظات المراجعة.",
    "Sample: paused pending a budget decision.": "مثال: متوقف بانتظار قرار الميزانية.",
    "Sample: delivered 10 days late.": "مثال: سُلِّم بتأخير 10 أيام.",
    "Sample: delivered on time.": "مثال: سُلِّم في الموعد.",
    "Sample: kick-off planned.": "مثال: الانطلاق مخطط.",
    "Sample: style frames in progress.": "مثال: الإطارات المرجعية للأسلوب قيد التنفيذ.",
    "Sample: final edit.": "مثال: المونتاج النهائي.",
    "Sample: cancelled by the sponsor.": "مثال: ألغاه الراعي.",
    "Sample: awaiting final approval.": "مثال: بانتظار الاعتماد النهائي.",
    "Sample: the key reviewer has limited availability in January.":
        "مثال: المراجع الرئيسي متاح بشكل محدود في يناير.",
    "Book review slots now; agree a backup reviewer.": "احجز مواعيد المراجعة الآن واتفق على مراجع بديل.",
    "Sample: final approval is pending and the planned end date has passed.":
        "مثال: الاعتماد النهائي معلّق وتجاوز المشروع تاريخ الانتهاء المخطط.",
    "Escalate to the sponsor; enter a forecast end date.": "صعّد الأمر إلى الراعي وأدخل تاريخ انتهاء متوقعًا.",
    "Sample: needs 3D assets from Project Echo, which is on hold.":
        "مثال: يحتاج إلى أصول ثلاثية الأبعاد من المشروع (هـ) المعلّق.",
    "Agree placeholder assets so Delta can continue.": "اتفق على أصول مؤقتة حتى يستمر المشروع (د).",
    "Sample: Team Member 4 leads three active projects against a capacity of two.":
        "مثال: عضو الفريق 4 يقود ثلاثة مشاريع نشطة وطاقته مشروعان.",
    "Rebalance assignments on the Team sheet.": "أعد توزيع المهام في ورقة الفريق.",
    "Sample: the budget decision may slip to next quarter.": "مثال: قد يتأخر قرار الميزانية إلى الربع القادم.",
    "Raise it at the next steering meeting.": "اطرحه في اجتماع اللجنة التوجيهية القادم.",
    "Sample: VR test hardware is available from February.": "مثال: أجهزة اختبار الواقع الافتراضي متاحة من فبراير.",
    "Confirm the delivery date with IT.": "أكّد تاريخ التوريد مع إدارة تقنية المعلومات.",
    "Sample: delivered 10 days late after rework.": "مثال: سُلِّم بتأخير 10 أيام بعد إعادة العمل.",
    "Lessons learned recorded.": "سُجِّلت الدروس المستفادة.",
    "Sample: move the end date from 31-Jan-27 to 28-Feb-27 after two extra scenes were added.":
        "مثال: نقل تاريخ الانتهاء من 31/01/2027 إلى 28/02/2027 بعد إضافة مشهدين.",
    "Client requested additional scenes.": "طلب العميل مشاهد إضافية.",
    "Sample: pause the project until the budget is confirmed.": "مثال: إيقاف المشروع مؤقتًا حتى تأكيد الميزانية.",
    "Budget not yet approved.": "لم تُعتمد الميزانية بعد.",
}

# Interface text
UI = {
    # formula fragments (joined to numbers)
    "   Prepared by: ": "   إعداد: ",
    "DUE IN NEXT ": "مستحق خلال ", " DAYS": " يومًا",
    "LOOK-AHEAD  -  next ": "نظرة مستقبلية  -  خلال ", " days": " يومًا القادمة",
    " days late": " يوم تأخير", " days left": " يوم متبقٍ", "Due today": "مستحق اليوم",
    " early": " مبكرًا", " late": " متأخرًا", "on time": "في الموعد",
    "Showing the 15 most critical of ": "عرض أهم 15 مشروعًا من أصل ",
    " projects - full list on the Projects sheet.": " - القائمة الكاملة في ورقة المشاريع.",
    " rated High": " بخطورة عالية",
    "Data check: ": "فحص البيانات: ",
    " project(s) to fix - see the Data Check column on the Projects sheet.":
        " من المشاريع تحتاج إلى تصحيح - راجع عمود فحص البيانات في ورقة المشاريع.",
    "Data check: all projects have complete and consistent data.":
        "فحص البيانات: بيانات جميع المشاريع مكتملة ومتسقة.",
    "Data check: no projects yet - add them on the Projects sheet.":
        "فحص البيانات: لا توجد مشاريع بعد - أضفها في ورقة المشاريع.",
    "% of all projects": "% من جميع المشاريع", "% of open projects": "% من المشاريع المفتوحة",
    "% planned to date": "% مخطط حتى الآن", "vs ": "مقابل ",
    "no dated active projects": "لا توجد مشاريع نشطة بتواريخ",
    "Planned start  (lead: ": "بداية مخططة  (المسؤول: ", "Planned start": "بداية مخططة",
    "Due  (currently ": "تسليم مستحق  (حاليًا: ",
    "No lead, ": "بلا مسؤول، ", "No priority, ": "بلا أولوية، ", "No status, ": "بلا حالة، ",
    "No start date, ": "بلا تاريخ بدء، ", "No end date, ": "بلا تاريخ انتهاء، ",
    "End before start, ": "الانتهاء قبل البدء، ", "100% but not Completed, ": "100% وغير مكتمل، ",
    "Completed below 100%, ": "مكتمل بأقل من 100%، ",
    "Forecast/actual end before start, ": "الانتهاء المتوقع/الفعلي قبل البدء، ",
    "Not Started but progress above 0%, ": "لم يبدأ مع إنجاز أكبر من 0%، ",
    "Completed without actual end date, ": "مكتمل بلا تاريخ انتهاء فعلي، ",
    "Actual end after status date, ": "الانتهاء الفعلي بعد تاريخ الحالة، ",
    "Closed phase but status open, ": "المرحلة مغلقة والحالة مفتوحة، ",
    "Completed but phase not Closed, ": "مكتمل والمرحلة غير مغلقة، ",
    "Not Started but phase under way, ": "لم يبدأ والمرحلة متقدمة، ",
    "Portfolio Status Report  -  ": "تقرير حالة المحفظة  -  ",
    "&8&A": "&8&A", "&8Page &P of &N": "&8صفحة &P من &N",
    # cell ranges named in the Guide (kept as is)
    "B7:D31": "B7:D31", "B7:G106": "B7:G106", "C7:L56": "C7:L56", "C7:O66": "C7:O66",
    "C6, C8, C9 and the Programs list (H7:H26)": "C6 وC8 وC9 وقائمة البرامج (H7:H26)",
    # titles and section headers
    "Production Plan": "خطة الإنتاج", "Production Plan Template": "قالب خطة الإنتاج",
    "Production Timeline": "الجدول الزمني للإنتاج", "Project Register": "سجل المشاريع",
    "Settings & Lists": "الإعدادات والقوائم", "Team & Workload": "الفريق وعبء العمل",
    "Risks & Issues Log (RAID)": "سجل المخاطر والمشكلات (RAID)",
    "Change Log  (change control & baselines)": "سجل التغييرات  (ضبط التغيير وخطوط الأساس)",
    "Guide  -  how to use this production plan": "الدليل  -  طريقة استخدام خطة الإنتاج",
    "Milestones": "المعالم", "Projects": "المشاريع", "Settings": "الإعدادات", "Team": "الفريق",
    "Change Log": "سجل التغييرات", "Risks & Issues": "المخاطر والمشكلات",
    "PROJECT INPUT  -  type here": "إدخال المشاريع  -  اكتب هنا",
    "AUTOMATIC  -  calculated, do not type": "تلقائي  -  محسوب، لا تكتب هنا", "AUTOMATIC": "تلقائي",
    "MILESTONE  -  type here": "المعالم  -  اكتب هنا", "LOG  -  type here": "السجل  -  اكتب هنا",
    "TEAM  -  type here": "الفريق  -  اكتب هنا", "WORKLOAD  -  automatic": "عبء العمل  -  تلقائي",
    "REPORT SETTINGS": "إعدادات التقرير", "HEALTH (RAG) THRESHOLDS": "حدود مؤشر الحالة (RAG)",
    "DROPDOWN LISTS (add, rename or remove freely)": "القوائم المنسدلة (أضف أو أعد التسمية أو احذف بحرية)",
    "PUBLIC HOLIDAYS": "الإجازات الرسمية", "RISK MATRIX  -  open items": "مصفوفة المخاطر  -  البنود المفتوحة",
    "SCHEDULE HEALTH": "مؤشر حالة الجدول", "PROJECTS BY STATUS": "المشاريع حسب الحالة",
    "DELIVERY PIPELINE  (open projects by end date)": "خط التسليم  (المشاريع المفتوحة حسب تاريخ الانتهاء)",
    "PROJECT STATUS  -  most critical first (Delayed, At Risk, On Track, Not Started, Completed)":
        "حالة المشاريع  -  الأكثر حرجًا أولًا (متأخر، معرّض للخطر، ضمن المسار، لم يبدأ، مكتمل)",
    "TOP OPEN RISKS & ISSUES  (by score)": "أهم المخاطر والمشكلات المفتوحة  (حسب الدرجة)",
    "STATUS DATE": "تاريخ الحالة",
    # KPI tiles
    "TOTAL PROJECTS": "إجمالي المشاريع", "ACTIVE": "نشطة", "COMPLETED": "مكتملة", "NOT STARTED": "لم تبدأ",
    "AVG. PROGRESS (ACTIVE)": "متوسط الإنجاز (النشطة)", "SPI  (SCHEDULE INDEX)": "مؤشر أداء الجدول (SPI)",
    "ON TRACK": "ضمن المسار", "AT RISK": "معرّضة للخطر", "DELAYED": "متأخرة",
    "OPEN ISSUES": "مشكلات مفتوحة", "OPEN RISKS": "مخاطر مفتوحة",
    "in the production plan": "في خطة الإنتاج", "currently in production": "قيد الإنتاج حاليًا",
    "in the pipeline": "في قائمة الانتظار", "1.00 = on plan, below 1 = behind": "1.00 = حسب الخطة، أقل من 1 = متأخر",
    "open projects due to finish": "مشاريع مفتوحة مستحقة الإنجاز", "from the Risks & Issues log": "من سجل المخاطر والمشكلات",
    # column headers
    "ID": "الرقم", "CR ID": "رقم الطلب", "Project": "المشروع", "Project *": "المشروع *",
    "Project Name *": "اسم المشروع *", "Program / Book": "البرنامج / الكتاب", "Deliverable Type": "نوع المُخرَج",
    "Project Lead": "مسؤول المشروع", "Project Lead *": "مسؤول المشروع *", "Lead": "المسؤول",
    "Priority": "الأولوية", "Priority *": "الأولوية *", "Phase": "المرحلة", "Status": "الحالة", "Status *": "الحالة *",
    "Start": "البدء", "End": "الانتهاء", "Start Date *": "تاريخ البدء *", "End Date *\n(baseline)": "تاريخ الانتهاء *\n(خط الأساس)",
    "Forecast /\nActual End": "الانتهاء المتوقع /\nالفعلي", "Forecast / Actual End": "الانتهاء المتوقع / الفعلي",
    "% Complete *": "نسبة الإنجاز *", "% Complete": "نسبة الإنجاز", "Health\nOverride": "تجاوز\nالمؤشر",
    "Health Override": "تجاوز مؤشر الحالة", "Notes / Next Step": "ملاحظات / الخطوة التالية", "Notes": "ملاحظات",
    "Duration\n(days)": "المدة\n(أيام)", "Planned %\n(to date)": "النسبة المخططة\n(حتى الآن)",
    "Schedule\nVariance": "انحراف\nالجدول", "SPI": "SPI", "Slip\n(days)": "الانزلاق\n(أيام)",
    "Deadline": "الموعد النهائي", "Work Days\nLeft": "أيام العمل\nالمتبقية", "Health": "مؤشر الحالة",
    "Data Check": "فحص البيانات", "Planned": "المخطط", "Actual": "الفعلي", "Progress": "الإنجاز",
    "Var.\n(pts)": "الانحراف\n(نقاط)", "Milestone / Deliverable *": "المعلم / المُخرَج *",
    "Planned Date *": "التاريخ المخطط *", "Actual Date": "التاريخ الفعلي", "Owner": "المالك",
    "Variance\n(days)": "الانحراف\n(أيام)", "Type": "النوع", "Description": "الوصف",
    "Probability\n(1-5)": "الاحتمالية\n(1-5)", "Impact\n(1-5)": "الأثر\n(1-5)",
    "Response / Mitigation": "الاستجابة / التخفيف", "Due Date": "تاريخ الاستحقاق", "Raised": "تاريخ الرفع",
    "Score": "الدرجة", "Rating": "التصنيف", "Name": "الاسم", "Role": "الدور",
    "Capacity\n(max active projects)": "الطاقة\n(أقصى عدد مشاريع نشطة)", "Active Projects": "المشاريع النشطة",
    "Critical / High": "حرجة / عالية", "At Risk / Delayed": "معرّضة للخطر / متأخرة", "Load": "التحميل",
    "Load Status": "حالة التحميل", "Date": "التاريخ", "Change Type": "نوع التغيير",
    "Description of Change": "وصف التغيير", "Reason": "السبب", "Schedule\nImpact (days)": "الأثر على الجدول\n(أيام)",
    "Requested By": "مقدّم الطلب", "Approved By": "المعتمِد", "Decision": "القرار", "Decision Date": "تاريخ القرار",
    "Event": "الحدث", "Detail": "التفاصيل", "Holiday": "الإجازة",
    "Deliverable Types": "أنواع المُخرَجات", "Production Phases": "مراحل الإنتاج", "Programs / Books": "البرامج / الكتب",
    "P1": "احتمال 1", "P2": "احتمال 2", "P3": "احتمال 3", "P4": "احتمال 4", "P5": "احتمال 5",
    "Impact 1": "الأثر 1", "Impact 2": "الأثر 2", "Impact 3": "الأثر 3", "Impact 4": "الأثر 4", "Impact 5": "الأثر 5",
    "Probability →": "الاحتمالية ←",
    "Count of open risks & issues by probability (across) and impact (down)":
        "عدد المخاطر والمشكلات المفتوحة حسب الاحتمالية (أفقيًا) والأثر (رأسيًا)",
    # timeline
    "Legend:": "مفتاح الألوان:", "Light part of a bar = remaining work": "الجزء الفاتح من الشريط = العمل المتبقي",
    "Past baseline end": "بعد نهاية خط الأساس", "Status date week": "أسبوع تاريخ الحالة",
    "Week starting:": "بداية الأسبوع:",
    "Weekly Gantt view, sorted by start date. Bar colour = health; dark part = work done; hatched = running past the baseline end. Fully automatic.":
        "مخطط جانت أسبوعي مرتب حسب تاريخ البدء. لون الشريط = مؤشر الحالة، الجزء الداكن = العمل المنجز، "
        "المخطط = تجاوز نهاية خط الأساس. يتحدث تلقائيًا بالكامل.",
    # dashboard notes
    "Var. = % complete minus % of time elapsed (percentage points). Deadline counts from the status date to the baseline end.":
        "الانحراف = نسبة الإنجاز ناقص نسبة الوقت المنقضي (بالنقاط المئوية). الموعد النهائي يُحسب من تاريخ الحالة "
        "حتى نهاية خط الأساس.",
    "Health is calculated automatically from the schedule at the status date (rules: Guide sheet).   Source: Projects, Milestones and Risks & Issues sheets.":
        "يُحسب مؤشر الحالة تلقائيًا من الجدول الزمني في تاريخ الحالة (القواعد في ورقة الدليل).   المصدر: أوراق "
        "المشاريع والمعالم والمخاطر والمشكلات.",
    "No open risks or issues.": "لا توجد مخاطر أو مشكلات مفتوحة.",
    "Nothing scheduled in this window.": "لا شيء مجدول في هذه الفترة.",
    # sheet subtitles
    "Add a project by typing in the next empty row: fill the white columns (* = required). Grey columns, the Dashboard and the Timeline update automatically.":
        "أضف مشروعًا بالكتابة في أول صف فارغ: املأ الأعمدة البيضاء (* = إلزامي). الأعمدة الرمادية ولوحة "
        "المعلومات والجدول الزمني تتحدث تلقائيًا.",
    "Key checkpoints inside each project (storyboard approval, SME review, beta, final delivery...). They appear as diamonds on the Timeline and in the Dashboard look-ahead.":
        "نقاط التحقق الرئيسية داخل كل مشروع (اعتماد القصة المصورة، مراجعة الخبير، النسخة التجريبية، التسليم "
        "النهائي...). تظهر كمعيّنات في الجدول الزمني وفي النظرة المستقبلية بلوحة المعلومات.",
    "Risks = might happen. Issues = happening now (probability 5). Assumptions & Dependencies are logged here too. Score = Probability x Impact.":
        "المخاطر = قد تحدث. المشكلات = تحدث الآن (احتمالية 5). تُسجَّل الافتراضات والاعتماديات هنا أيضًا. "
        "الدرجة = الاحتمالية × الأثر.",
    "List your team once: names appear in the 'Project Lead' dropdowns. Workload is counted automatically from active projects.":
        "أدخل فريقك مرة واحدة: تظهر الأسماء في قوائم 'مسؤول المشروع'. يُحسب عبء العمل تلقائيًا من المشاريع النشطة.",
    "Record every approved change to scope, dates or resources. When a new end date is approved, update the project's baseline End Date and log it here.":
        "سجّل كل تغيير معتمد في النطاق أو التواريخ أو الموارد. عند اعتماد تاريخ انتهاء جديد، حدّث تاريخ الانتهاء "
        "(خط الأساس) للمشروع وسجّله هنا.",
    "Report settings, health thresholds and the dropdown lists used across the workbook. White cells are editable; grey cells calculate automatically.":
        "إعدادات التقرير وحدود مؤشر الحالة والقوائم المنسدلة المستخدمة في المصنف. الخلايا البيضاء قابلة للتعديل، "
        "والرمادية تُحسب تلقائيًا.",
    # settings
    "Department / team name": "اسم الإدارة / الفريق", "Shown in every report header.": "يظهر في ترويسة كل تقرير.",
    "Plan title": "عنوان الخطة", "Reporting period": "فترة التقرير",
    "Free text shown on the Dashboard (e.g. 'January 2027', 'Q1 2027').":
        "نص حر يظهر في لوحة المعلومات (مثل 'يناير 2027' أو 'الربع الأول 2027').",
    "Status date (data date)": "تاريخ الحالة (تاريخ البيانات)",
    "Date your progress figures are valid for. Leave BLANK to always use today's date.":
        "التاريخ الذي تصح فيه أرقام الإنجاز. اتركه فارغًا لاستخدام تاريخ اليوم دائمًا.",
    "Effective status date": "تاريخ الحالة المعتمد", "Automatic - used by every calculation.": "تلقائي - تستخدمه جميع الحسابات.",
    "Look-ahead window (days)": "فترة النظرة المستقبلية (أيام)",
    "How far ahead the Dashboard looks for deliveries, kick-offs and milestones.":
        "المدى الذي تنظر إليه لوحة المعلومات مستقبلًا للتسليمات والانطلاقات والمعالم.",
    "Timeline start (optional)": "بداية الجدول الزمني (اختياري)",
    "Blank = earliest project start (at most 26 weeks before the status date).":
        "فارغ = أقدم تاريخ بدء مشروع (بحد أقصى 26 أسبوعًا قبل تاريخ الحالة).",
    "Effective timeline start": "بداية الجدول الزمني المعتمدة",
    "Automatic - first day of the work week.": "تلقائي - أول يوم في أسبوع العمل.",
    "Weekend": "عطلة نهاية الأسبوع",
    "Used for working-day counts and to align Timeline weeks.": "تُستخدم لحساب أيام العمل ومحاذاة أسابيع الجدول الزمني.",
    "Weekend shift (helper)": "إزاحة العطلة (مساعد)", "Automatic.": "تلقائي.",
    "Prepared by": "إعداد", "Optional - shown in the Dashboard footer.": "اختياري - يظهر في تذييل لوحة المعلومات.",
    "At Risk when behind plan by at least": "معرّض للخطر عند التأخر عن الخطة بما لا يقل عن",
    "Delayed when behind plan by at least": "متأخر عند التأخر عن الخطة بما لا يقل عن",
    "Variance = % complete minus % of time elapsed. 10 points behind or more turns amber.":
        "الانحراف = نسبة الإنجاز ناقص نسبة الوقت المنقضي. التأخر 10 نقاط أو أكثر يحوّل المؤشر إلى الأصفر.",
    "20 points behind or more turns red. Past the planned end (not completed) is always Delayed.":
        "التأخر 20 نقطة أو أكثر يحوّله إلى الأحمر. تجاوز تاريخ الانتهاء المخطط دون اكتمال = متأخر دائمًا.",
    "Also: Rework, On Hold or a forecast end later than the baseline = at least At Risk. Full rules: Guide.":
        "كذلك: إعادة العمل أو التعليق أو انتهاء متوقع بعد خط الأساس = معرّض للخطر على الأقل. القواعد كاملة: الدليل.",
    "Add new items in the empty cells below each list. Blank cells are skipped in the dropdowns. Keep the starting phase first and the closing phase last: the Data Check uses them.":
        "أضف بنودًا جديدة في الخلايا الفارغة أسفل كل قائمة. تُتجاهل الخلايا الفارغة في القوائم المنسدلة. "
        "أبقِ مرحلة البدء أولًا ومرحلة الإغلاق أخيرًا، فهما تُستخدمان في فحص البيانات.",
    "Excluded from working-day counts.": "تُستثنى من حساب أيام العمل.",
    # team sheet
    "Active projects without a lead": "مشاريع نشطة بلا مسؤول",
    "Capacity = how many active projects (In Progress, In Review, Rework, On Hold) a person can run at once. Load above 100% means over-allocated.":
        "الطاقة = عدد المشاريع النشطة (قيد التنفيذ، قيد المراجعة، إعادة عمل، معلّق) التي يستطيع الشخص قيادتها في "
        "وقت واحد. التحميل فوق 100% يعني تحميلًا زائدًا.",
    # cell notes (column help)
    "Pre-numbered and stable. Keep it with the project when sorting.": "مرقّم مسبقًا وثابت. أبقه مع المشروع عند الفرز.",
    "Short, unique name. Used to link milestones and risks.": "اسم قصير وفريد. يُستخدم لربط المعالم والمخاطر.",
    "Optional grouping (e.g. a program, book or client). Pick from the list or type a new one.":
        "تجميع اختياري (مثل برنامج أو كتاب أو عميل). اختر من القائمة أو اكتب جديدًا.",
    "What is being produced. Edit the list in Settings.": "ما يجري إنتاجه. عدّل القائمة في الإعدادات.",
    "One accountable person. Names come from the Team sheet (you can also type).":
        "شخص واحد مسؤول. الأسماء من ورقة الفريق (ويمكنك الكتابة أيضًا).",
    "Critical / High / Medium / Low. Definitions are in the Guide.": "حرجة / عالية / متوسطة / منخفضة. التعريفات في الدليل.",
    "Where the work is in the production lifecycle (see the Guide). Descriptive only: it does not change Health. A finished project is Closed.":
        "موقع العمل في دورة حياة الإنتاج (انظر الدليل). للوصف فقط ولا تغيّر مؤشر الحالة. المشروع المنتهي مرحلته مغلق.",
    "Lifecycle status. Fixed list: the health rules depend on it.": "حالة دورة الحياة. قائمة ثابتة لأن قواعد المؤشر تعتمد عليها.",
    "Planned start (baseline).": "البدء المخطط (خط الأساس).",
    "Approved planned end date. Do not overwrite when it slips: put the new date in 'Forecast / Actual End' and log approved re-baselines in the Change Log.":
        "تاريخ الانتهاء المخطط المعتمد. لا تستبدله عند التأخر: ضع التاريخ الجديد في 'الانتهاء المتوقع / الفعلي' "
        "وسجّل إعادة خط الأساس المعتمدة في سجل التغييرات.",
    "Optional. While running: when you now expect to finish (if different). When completed: the actual finish date.":
        "اختياري. أثناء التنفيذ: متى تتوقع الانتهاء الآن (إن اختلف). عند الاكتمال: تاريخ الانتهاء الفعلي.",
    "Physical progress of the deliverable (0-100%). Update at every status date.":
        "التقدم الفعلي للمُخرَج (0-100%). حدّثه في كل تاريخ حالة.",
    "Optional. Only if your judgement differs from the automatic health. Leave blank to use the calculation.":
        "اختياري. فقط إذا اختلف تقديرك عن المؤشر التلقائي. اتركه فارغًا لاستخدام الحساب.",
    "One line: the next action, blocker or decision needed.": "سطر واحد: الإجراء التالي أو العائق أو القرار المطلوب.",
    "Calendar days from start to baseline end.": "الأيام التقويمية من البدء حتى نهاية خط الأساس.",
    "Share of the baseline duration elapsed at the status date - where the project should be if progress were linear.":
        "نسبة ما انقضى من مدة خط الأساس في تاريخ الحالة - أين يجب أن يكون المشروع لو كان التقدم منتظمًا.",
    "% complete minus planned %. Negative = behind plan.": "نسبة الإنجاز ناقص النسبة المخططة. السالب = متأخر عن الخطة.",
    "Schedule Performance Index = % complete / planned %. 1.00 = on plan, below 1 = behind.":
        "مؤشر أداء الجدول = نسبة الإنجاز / النسبة المخططة. 1.00 = حسب الخطة، أقل من 1 = متأخر.",
    "Forecast/actual end minus baseline end. Positive = late.": "الانتهاء المتوقع/الفعلي ناقص نهاية خط الأساس. الموجب = متأخر.",
    "Calendar days until (or past) the baseline end date, from the status date.":
        "الأيام التقويمية حتى (أو بعد) تاريخ انتهاء خط الأساس، من تاريخ الحالة.",
    "Working days from the status date to the forecast (or baseline) end, excluding the weekend and holidays set in Settings.":
        "أيام العمل من تاريخ الحالة حتى الانتهاء المتوقع (أو خط الأساس)، باستثناء العطلة والإجازات المحددة في الإعدادات.",
    "Automatic RAG status (or your override). Rules are in Settings and the Guide.":
        "مؤشر الحالة التلقائي (أو تجاوزك). القواعد في الإعدادات والدليل.",
    "Flags missing or contradictory data, e.g. a Closed phase with an open status. The rules are in the Guide.":
        "ينبّه إلى البيانات الناقصة أو المتعارضة، مثل مرحلة مغلقة مع حالة مفتوحة. القواعد في الدليل.",
    "1 = rare, 2 = unlikely, 3 = possible, 4 = likely, 5 = almost certain / already happening (issues).":
        "1 = نادر، 2 = غير مرجح، 3 = ممكن، 4 = مرجح، 5 = شبه مؤكد / يحدث بالفعل (المشكلات).",
    "1 = negligible, 2 = minor, 3 = moderate (some slip), 4 = major (deadline missed), 5 = severe (deliverable fails / management escalation).":
        "1 = ضئيل، 2 = طفيف، 3 = متوسط (بعض التأخير)، 4 = كبير (تفويت الموعد)، 5 = جسيم (فشل المُخرَج / تصعيد للإدارة).",
    "Risk, Issue, Assumption or Dependency.": "خطر أو مشكلة أو افتراض أو اعتمادية.",
    # validation prompts and messages
    "Date expected": "يلزم إدخال تاريخ",
    "Enter a date, e.g. 15/12/2026": "أدخل تاريخًا، مثل 15/12/2026", "Enter a date, e.g. 15/12/2026.": "أدخل تاريخًا، مثل 15/12/2026.",
    "Enter a date, or leave blank.": "أدخل تاريخًا أو اتركه فارغًا.",
    "Enter a number of days between 0 and 365.": "أدخل عدد أيام بين 0 و365.",
    "Enter a percentage between 0% and 100%, e.g. 10%.": "أدخل نسبة بين 0% و100%، مثل 10%.",
    "Enter a percentage between 0% and 100%, e.g. 75%.": "أدخل نسبة بين 0% و100%، مثل 75%.",
    "Enter a whole number between 1 and 20.": "أدخل عددًا صحيحًا بين 1 و20.",
    "Enter a whole number from 1 to 5.": "أدخل عددًا صحيحًا من 1 إلى 5.",
    "Percentage": "نسبة مئوية", "Please pick from the list": "يرجى الاختيار من القائمة",
    "Choose Critical, High, Medium or Low.": "اختر: حرجة أو عالية أو متوسطة أو منخفضة.",
    "Choose On Track, At Risk or Delayed.": "اختر: ضمن المسار أو معرّض للخطر أو متأخر.",
    "Choose Open, In Progress, Monitoring or Closed.": "اختر: مفتوح أو قيد التنفيذ أو تحت المراقبة أو مغلق.",
    "Choose Pending, Approved or Rejected.": "اختر: قيد الانتظار أو معتمد أو مرفوض.",
    "Choose Risk, Issue, Assumption or Dependency.": "اختر: خطر أو مشكلة أو افتراض أو اعتمادية.",
    "Choose a status from the list.": "اختر حالة من القائمة.",
    "Critical / High / Medium / Low": "حرجة / عالية / متوسطة / منخفضة",
    "Open / In Progress / Monitoring / Closed": "مفتوح / قيد التنفيذ / تحت المراقبة / مغلق",
    "Pending / Approved / Rejected": "قيد الانتظار / معتمد / مرفوض",
    "Risk, Issue, Assumption or Dependency": "خطر أو مشكلة أو افتراض أو اعتمادية",
    "Scope / Schedule / Resource / Quality / Baseline / Other": "النطاق / الجدول الزمني / الموارد / الجودة / خط الأساس / أخرى",
    "Pick a change type from the list.": "اختر نوع التغيير من القائمة.",
    "Pick a project name from the list (it must exist on the Projects sheet).":
        "اختر اسم مشروع من القائمة (يجب أن يكون موجودًا في ورقة المشاريع).",
    "Pick a project, or type 'Portfolio'.": "اختر مشروعًا أو اكتب 'المحفظة'.",
    "Pick a type (edit the list in Settings).": "اختر نوعًا (عدّل القائمة في الإعدادات).",
    "Pick from the Team sheet, or type a name.": "اختر من ورقة الفريق أو اكتب اسمًا.",
    "Pick from the list. To add a new type, add it on the Settings sheet first.":
        "اختر من القائمة. لإضافة نوع جديد أضفه أولًا في ورقة الإعدادات.",
    "Pick from the list. To add a phase, add it on the Settings sheet first.":
        "اختر من القائمة. لإضافة مرحلة أضفها أولًا في ورقة الإعدادات.",
    "Pick the project (from the Projects sheet).": "اختر المشروع (من ورقة المشاريع).",
    "Pick your organisation's weekend.": "اختر عطلة نهاية الأسبوع في جهتك.",
    "Optional. Pick or type a new group (add it to Settings to keep the list tidy).":
        "اختياري. اختر أو اكتب مجموعة جديدة (أضفها إلى الإعدادات لتبقى القائمة مرتبة).",
    "Production lifecycle phase (see the Guide). A finished project is Closed.":
        "مرحلة دورة حياة الإنتاج (انظر الدليل). المشروع المنتهي مرحلته مغلق.", "Holiday date (excluded from working-day counts).":
        "تاريخ الإجازة (يُستثنى من حساب أيام العمل).",
    "Leave blank unless you need to override the automatic health.": "اتركه فارغًا ما لم تحتج إلى تجاوز المؤشر التلقائي.",
    "Who manages this item.": "من يتولى إدارة هذا البند.", "Type the % sign.": "اكتب علامة %.",
    "Type dates as day/month/year.": "اكتب التواريخ بصيغة يوم/شهر/سنة.",
    "Type e.g. 75% (with the % sign).": "اكتب مثلًا 75% (مع علامة %).",
    # guide
    "1.  Your routine (about 10 minutes, weekly or monthly)": "1.  روتينك (نحو 10 دقائق، أسبوعيًا أو شهريًا)",
    "2.  Adding a new project": "2.  إضافة مشروع جديد",
    "3.  How Health (RAG) is calculated - checked in this order": "3.  كيف يُحسب مؤشر الحالة (RAG) - يُفحص بهذا الترتيب",
    "4.  Status, phase, priority and key terms": "4.  الحالة والمرحلة والأولوية والمصطلحات الرئيسية",
    "5.  Data Check - keeping the register complete and consistent": "5.  فحص البيانات - إبقاء السجل مكتملًا ومتسقًا",
    "6.  Reading the Dashboard and the Timeline": "6.  قراءة لوحة المعلومات والجدول الزمني",
    "7.  Milestones, risks, team load and change requests": "7.  المعالم والمخاطر وأعباء الفريق وطلبات التغيير",
    "8.  Common questions": "8.  أسئلة شائعة",
    "9.  Project-management practices built into this workbook": "9.  ممارسات إدارة المشاريع المضمّنة في هذا المصنف",
    "10.  Sample data - starting your own plan": "10.  البيانات النموذجية - بدء خطتك الخاصة",
    "Everything visual is automatic. You only maintain the white cells on Projects (plus Milestones, Risks & Issues, Team and Change Log when needed).":
        "كل ما هو مرئي يتحدث تلقائيًا. أنت تحدّث فقط الخلايا البيضاء في ورقة المشاريع (ومعها المعالم والمخاطر "
        "والمشكلات والفريق وسجل التغييرات عند الحاجة).",
    "Set the status date": "حدّد تاريخ الحالة",
    "Settings > Status date: the date your figures are valid for (e.g. the last day of the month). Leave it blank to always use today. Also update 'Reporting period'.":
        "الإعدادات > تاريخ الحالة: التاريخ الذي تصح فيه أرقامك (مثل آخر يوم في الشهر). اتركه فارغًا لاستخدام "
        "تاريخ اليوم دائمًا. وحدّث أيضًا 'فترة التقرير'.",
    "Update each project": "حدّث كل مشروع",
    "Projects sheet: update % Complete, Status, Phase and the Notes / Next Step line. If a project will finish late, enter the new date in 'Forecast / Actual End' (keep the baseline End Date as approved).":
        "ورقة المشاريع: حدّث نسبة الإنجاز والحالة والمرحلة وسطر الملاحظات / الخطوة التالية. إذا كان المشروع "
        "سينتهي متأخرًا فأدخل التاريخ الجديد في 'الانتهاء المتوقع / الفعلي' (وأبقِ تاريخ الانتهاء المعتمد في خط الأساس).",
    "Log milestones, risks and issues": "سجّل المعالم والمخاطر والمشكلات",
    "Add or close items on the Milestones and Risks & Issues sheets. Every Delayed project should have an issue with an owner and an action.":
        "أضف البنود أو أغلقها في ورقتي المعالم والمخاطر والمشكلات. يجب أن تكون لكل مشروع متأخر مشكلة مسجلة لها "
        "مالك وإجراء.",
    "Record approved changes": "سجّل التغييرات المعتمدة",
    "When management approves a new date or scope, change the project's baseline End Date and add a line to the Change Log.":
        "عندما تعتمد الإدارة تاريخًا أو نطاقًا جديدًا، غيّر تاريخ الانتهاء (خط الأساس) للمشروع وأضف سطرًا في سجل التغييرات.",
    "Check the Data Check column": "راجع عمود فحص البيانات",
    "Projects > Data Check (last column) flags missing data and contradictions, e.g. a Closed phase with an open status (rules in section 5). The Dashboard's yellow bar shows how many projects need fixing until every row is OK.":
        "المشاريع > فحص البيانات (العمود الأخير) ينبّه إلى البيانات الناقصة والمتعارضة، مثل مرحلة مغلقة مع حالة "
        "مفتوحة (القواعد في القسم 5). ويعرض الشريط الأصفر في لوحة المعلومات عدد المشاريع التي تحتاج إلى تصحيح "
        "حتى تصبح كل الصفوف سليمة.",
    "Present": "اعرض التقرير",
    "Open the Dashboard (and Timeline). File > Print or Export to PDF: the Dashboard is set to one landscape page.":
        "افتح لوحة المعلومات (والجدول الزمني). ملف > طباعة أو تصدير إلى PDF: لوحة المعلومات مهيأة لصفحة أفقية واحدة.",
    "Go to the first empty row on the Projects sheet (IDs are pre-numbered) and fill the white cells. Required: Project Name, Project Lead, Priority, Status, Start Date, End Date and % Complete. Everything else is optional. Dropdowns appear when you click a cell. Example row:":
        "انتقل إلى أول صف فارغ في ورقة المشاريع (الأرقام معبأة مسبقًا) واملأ الخلايا البيضاء. الإلزامي: اسم "
        "المشروع ومسؤول المشروع والأولوية والحالة وتاريخ البدء وتاريخ الانتهاء ونسبة الإنجاز. وما عدا ذلك "
        "اختياري. تظهر القوائم المنسدلة عند النقر على الخلية. مثال:",
    "Column": "العمود", "Example": "مثال", "Tip": "تلميح",
    "Already filled in - just use the next empty row.": "معبأ مسبقًا - استخدم أول صف فارغ فقط.",
    "Short and unique.": "قصير وفريد.", "Optional grouping; type a new one if needed.": "تجميع اختياري، واكتب جديدًا عند الحاجة.",
    "Dropdown (edit the list in Settings).": "قائمة منسدلة (عدّلها في الإعدادات).",
    "One accountable person (from the Team sheet).": "شخص واحد مسؤول (من ورقة الفريق).",
    "Critical / High / Medium / Low.": "حرجة / عالية / متوسطة / منخفضة.", "Lifecycle status (fixed list).": "حالة دورة الحياة (قائمة ثابتة).",
    "Start Date *  /  End Date *": "تاريخ البدء *  /  تاريخ الانتهاء *",
    "Optional.": "اختياري.", "One line: next action or blocker.": "سطر واحد: الإجراء التالي أو العائق.",
    "Rules of thumb: do not insert or delete rows inside the tables - use the next empty row. To drop a project set its Status to Cancelled (keeps the history), or clear the row's white cells. Capacity: 60 projects, 100 milestones, 50 risks/issues, 25 team members.":
        "قواعد عامة: لا تُدرج صفوفًا أو تحذفها داخل الجداول - استخدم أول صف فارغ. لاستبعاد مشروع اجعل حالته "
        "'ملغى' (يحفظ السجل) أو امسح خلاياه البيضاء. السعة: 60 مشروعًا، 100 معلم، 50 خطرًا/مشكلة، 25 عضوًا في الفريق.",
    "Rule": "القاعدة", "Result": "النتيجة", "Then": "ثم",
    "Status is Completed or Cancelled.": "الحالة مكتمل أو ملغى.",
    "If 'Health Override' is filled, it wins (use sparingly, explain in Notes).":
        "إذا عُبّئ 'تجاوز مؤشر الحالة' فهو المعتمد (استخدمه باعتدال ووضّح السبب في الملاحظات).",
    "Override": "التجاوز",
    "Status date is after the baseline End Date and the project is not completed.":
        "تاريخ الحالة بعد تاريخ الانتهاء (خط الأساس) والمشروع غير مكتمل.",
    "Status is Not Started and the start date is still in the future.": "الحالة لم يبدأ وتاريخ البدء ما زال في المستقبل.",
    "Schedule variance is 20 points or more behind plan (threshold in Settings).":
        "انحراف الجدول متأخر 20 نقطة أو أكثر عن الخطة (الحد في الإعدادات).",
    "10 points or more behind plan, OR status is Rework / On Hold, OR the forecast end is later than the baseline.":
        "متأخر 10 نقاط أو أكثر عن الخطة، أو الحالة إعادة عمل / معلّق، أو الانتهاء المتوقع بعد خط الأساس.",
    "Everything else. Projects without an end date can only be On Track or At Risk - set an end date.":
        "كل ما عدا ذلك. المشاريع بلا تاريخ انتهاء تكون ضمن المسار أو معرّضة للخطر فقط - حدّد تاريخ انتهاء.",
    "Term": "المصطلح", "Meaning": "المعنى", "Definition": "التعريف",
    "Approved and scheduled, work has not begun.": "معتمد ومجدول ولم يبدأ العمل.",
    "Being produced.": "قيد الإنتاج.", "With SME / quality review or client approval.": "لدى الخبير المختص / مراجعة الجودة أو اعتماد العميل.",
    "Returned from review; changes being made.": "أُعيد من المراجعة وتُجرى التعديلات.",
    "Paused by decision or blocked by a dependency.": "متوقف بقرار أو معطّل بسبب اعتمادية.",
    "Delivered and accepted (set % Complete to 100%).": "سُلِّم وقُبل (اجعل نسبة الإنجاز 100%).",
    "Stopped; kept for the record.": "أُوقف، ويُحتفظ به للسجل.",
    "Management commitment or hard external deadline; protected resources.":
        "التزام إداري أو موعد خارجي صارم، وموارده محمية.",
    "Important deadline linked to a book/program release.": "موعد مهم مرتبط بإصدار كتاب/برنامج.",
    "Planned work with some flexibility in timing.": "عمل مخطط مع بعض المرونة في التوقيت.",
    "Nice to have; can move if capacity is needed elsewhere.": "مرغوب فيه، ويمكن تأجيله إذا احتيجت الطاقة في مكان آخر.",
    "Baseline vs. forecast": "خط الأساس مقابل المتوقع",
    "The approved Start and End dates. Changed only through the Change Log.":
        "تاريخا البدء والانتهاء المعتمدان. لا يتغيران إلا عبر سجل التغييرات.",
    "Your current expectation (or the real finish date). The gap to the baseline is Slip.":
        "توقعك الحالي (أو تاريخ الانتهاء الفعلي). الفرق عن خط الأساس هو الانزلاق.",
    "Planned %": "النسبة المخططة",
    "Share of the baseline duration elapsed at the status date: where the project should be.":
        "نسبة ما انقضى من مدة خط الأساس في تاريخ الحالة: أين يجب أن يكون المشروع.",
    "Schedule Variance": "انحراف الجدول",
    "% Complete minus Planned %. -14 means 14 percentage points behind plan.":
        "نسبة الإنجاز ناقص النسبة المخططة. -14 تعني التأخر 14 نقطة مئوية عن الخطة.",
    "Schedule Performance Index = % Complete / Planned %. The Dashboard figure is weighted by project duration (earned value / planned value).":
        "مؤشر أداء الجدول = نسبة الإنجاز / النسبة المخططة. رقم لوحة المعلومات مرجّح بمدة المشروع (القيمة المكتسبة / القيمة المخططة).",
    "Kick-offs, deliveries and milestones due in the next N days (Settings).":
        "الانطلاقات والتسليمات والمعالم المستحقة خلال الأيام القادمة (العدد في الإعدادات).",
    "RAID": "RAID", "Risks, Assumptions, Issues, Dependencies - the Risks & Issues sheet.":
        "المخاطر والافتراضات والمشكلات والاعتماديات - ورقة المخاطر والمشكلات.",
    "Practice": "الممارسة", "Where": "أين",
    "Single source of truth": "مصدر واحد للحقيقة",
    "One register (Projects) feeds every view; no copy-pasting between reports.":
        "سجل واحد (المشاريع) يغذي كل العروض، دون نسخ ولصق بين التقارير.",
    "Objective, documented RAG": "مؤشر حالة موضوعي وموثق",
    "Health is calculated from the schedule with thresholds in Settings.": "يُحسب المؤشر من الجدول الزمني وفق حدود في الإعدادات.",
    "Change control": "ضبط التغيير", "Change Log records every approved change and re-baseline.":
        "سجل التغييرات يوثق كل تغيير معتمد وإعادة لخط الأساس.",
    "Baseline End Date is kept; slips are shown separately (Slip, hatched bars).":
        "يُحتفظ بتاريخ الانتهاء في خط الأساس، ويظهر الانزلاق منفصلًا (عمود الانزلاق والأشرطة المخططة).",
    "Earned-value schedule metrics": "مقاييس الجدول بالقيمة المكتسبة",
    "Planned %, Schedule Variance and SPI per project and for the portfolio.":
        "النسبة المخططة وانحراف الجدول وSPI لكل مشروع وللمحفظة.",
    "Look-ahead planning": "التخطيط الاستباقي",
    "Dashboard lists what is starting, due or reaching a milestone soon.":
        "تعرض لوحة المعلومات ما سيبدأ أو يُستحق أو يبلغ معلمًا قريبًا.",
    "Risk & issue management": "إدارة المخاطر والمشكلات",
    "RAID log with probability x impact scoring and a risk matrix.": "سجل RAID بتقييم الاحتمالية × الأثر ومصفوفة مخاطر.",
    "Resource management": "إدارة الموارد",
    "Team sheet compares active projects with each person's capacity.": "ورقة الفريق تقارن المشاريع النشطة بطاقة كل شخص.",
    "Prioritisation": "تحديد الأولويات",
    "Defined priority levels; Dashboard sorts by health, then priority, then deadline.":
        "مستويات أولوية محددة، وتفرز لوحة المعلومات حسب المؤشر ثم الأولوية ثم الموعد النهائي.",
    "Accountability": "المساءلة", "One lead per project; Data Check flags gaps and contradictions.":
        "مسؤول واحد لكل مشروع، وفحص البيانات ينبّه للنواقص والتعارضات.",
    "Working calendar": "تقويم العمل",
    "Weekend and public holidays drive working-days-left.": "العطلة الأسبوعية والإجازات الرسمية تحدد أيام العمل المتبقية.",
    "The template is filled with fictional sample data (Project Alpha to Project Mike, Team Member 1 to 5, and 'Sample:' milestones, risks and change requests) so you can see how every view looks. To start your own plan, select these ranges and press Delete (do not delete rows or columns):":
        "القالب معبأ ببيانات نموذجية وهمية (من المشروع (أ) إلى المشروع (م)، وعضو الفريق 1 إلى 5، ومعالم ومخاطر "
        "وطلبات تغيير تبدأ بكلمة 'مثال:') لترى شكل كل عرض. لبدء خطتك الخاصة حدد هذه النطاقات واضغط Delete "
        "(لا تحذف صفوفًا أو أعمدة):",
    "Sheet": "الورقة", "Clear these cells": "امسح هذه الخلايا",
    "Enter your department, period, status date and programs.": "أدخل الإدارة والفترة وتاريخ الحالة والبرامج.",
    "Add your team first so names appear in the Lead dropdowns.": "أضف فريقك أولًا لتظهر الأسماء في قوائم المسؤول.",
    "Type your projects from row 7 down.": "اكتب مشاريعك بدءًا من الصف 7 فما دون.",
    "Optional, but log an issue for every Delayed project.": "اختياري، لكن سجّل مشكلة لكل مشروع متأخر.",
    "Look-ahead": "النظرة المستقبلية", "Sponsor": "الراعي",
    "Completed / Cancelled": "مكتمل / ملغى", "Fixed list.": "قائمة ثابتة.",
    "Storyboard approved; modelling started.": "اعتُمدت القصة المصورة وبدأت النمذجة.",
    # guide: phases
    "What happens - examples": "ما يحدث - أمثلة", "Usual status": "الحالة المعتادة",
    "Request received; goals, scope and lead agreed; approval to start.":
        "استلام الطلب، والاتفاق على الأهداف والنطاق والمسؤول، والموافقة على البدء.",
    "Not Started, then In Progress": "لم يبدأ، ثم قيد التنفيذ",
    "Planning and design: script, storyboard, style frames, asset list, technical design.":
        "التخطيط والتصميم: النص، والقصة المصورة، والإطارات المرجعية للأسلوب، وقائمة الأصول، والتصميم التقني.",
    "Building the content: filming, 3D modelling, animation, AR/VR development, voice-over.":
        "بناء المحتوى: التصوير، والنمذجة ثلاثية الأبعاد، والتحريك، وتطوير الواقع المعزز/الافتراضي، والتعليق الصوتي.",
    "In Progress (On Hold if paused)": "قيد التنفيذ (معلّق إذا توقف)",
    "Finishing what was produced. Video: editing, colour, sound mix, subtitles, motion graphics. Apps and 3D: integration, polishing, optimisation, bug fixing.":
        "إنهاء ما أُنتج. الفيديو: المونتاج، وتصحيح الألوان، ومزج الصوت، والترجمة النصية، والرسوم المتحركة. "
        "التطبيقات والمحتوى ثلاثي الأبعاد: الدمج، والتحسين، ورفع الأداء، وإصلاح الأخطاء.",
    "Checking against the requirements: SME / client review, device testing.":
        "التحقق من المطابقة للمتطلبات: مراجعة الخبير المختص / العميل، والاختبار على الأجهزة.",
    "In Review (Rework if sent back)": "قيد المراجعة (إعادة عمل إذا أُعيد)",
    "Handing over the final version: files exported, uploaded or published; awaiting sign-off.":
        "تسليم النسخة النهائية: تصدير الملفات أو رفعها أو نشرها، وانتظار الاعتماد.",
    "In Progress or In Review": "قيد التنفيذ أو قيد المراجعة",
    "Accepted and formally closed: sign-off received, files archived, lessons learned.":
        "قُبل وأُغلق رسميًا: استُلم الاعتماد، وأُرشفت الملفات، ووُثّقت الدروس المستفادة.",
    "Completed (or Cancelled)": "مكتمل (أو ملغى)",
    "Phase only describes where the work is - it does not change Health, which comes from Status, the dates and % Complete. A finished project is Phase = Closed and Status = Completed. A cancelled project can keep the phase it stopped in. The Data Check (section 5) flags a Phase and Status that contradict each other.":
        "المرحلة تصف موقع العمل فقط - ولا تغيّر مؤشر الحالة الذي يُحسب من الحالة والتواريخ ونسبة الإنجاز. "
        "المشروع المنتهي تكون مرحلته = مغلق وحالته = مكتمل. ويمكن للمشروع الملغى أن يبقى في المرحلة التي توقف "
        "فيها. وينبّه فحص البيانات (القسم 5) إلى أي تعارض بين المرحلة والحالة.",
    # guide: data check rules
    "The Data Check column (last column on Projects) shows OK when a row is complete and consistent; otherwise it lists every problem found. The Dashboard's yellow bar shows how many projects need fixing. The phase rules use the first and last phase of the list in Settings (Initiation and Closed), so if you edit that list keep the starting phase first and the closing phase last.":
        "يعرض عمود فحص البيانات (العمود الأخير في ورقة المشاريع) كلمة 'سليم' عندما يكون الصف مكتملًا ومتسقًا، "
        "وإلا فإنه يسرد كل مشكلة يجدها. ويعرض الشريط الأصفر في لوحة المعلومات عدد المشاريع التي تحتاج إلى "
        "تصحيح. تعتمد قواعد المراحل على أول مرحلة وآخر مرحلة في القائمة بالإعدادات ('البدء' و'مغلق')، فإذا "
        "عدّلت القائمة فأبقِ مرحلة البدء أولًا ومرحلة الإغلاق أخيرًا.",
    "Data Check message": "رسالة فحص البيانات", "What to do": "ما يجب فعله",
    "No lead / No priority / No status / No start date / No end date":
        "بلا مسؤول / بلا أولوية / بلا حالة / بلا تاريخ بدء / بلا تاريخ انتهاء",
    "Fill in the missing required field.": "املأ الحقل الإلزامي الناقص.",
    "End before start": "الانتهاء قبل البدء",
    "Correct the Start Date or the baseline End Date.": "صحّح تاريخ البدء أو تاريخ الانتهاء (خط الأساس).",
    "Forecast/actual end before start": "الانتهاء المتوقع/الفعلي قبل البدء",
    "Correct the Forecast / Actual End date.": "صحّح تاريخ الانتهاء المتوقع / الفعلي.",
    "100% but not Completed": "100% وغير مكتمل",
    "If the work has been accepted, set Status to Completed and Phase to Closed. Otherwise lower % Complete.":
        "إذا قُبل العمل فاجعل الحالة مكتمل والمرحلة مغلق، وإلا فخفّض نسبة الإنجاز.",
    "Completed below 100%": "مكتمل بأقل من 100%",
    "Set % Complete to 100% - or, if work remains, choose the status that fits.":
        "اجعل نسبة الإنجاز 100% - أو اختر الحالة المناسبة إن بقي عمل.",
    "Not Started but progress above 0%": "لم يبدأ مع إنجاز أكبر من 0%",
    "Work has begun: set Status to In Progress - or reset % Complete to 0%.":
        "بدأ العمل: اجعل الحالة قيد التنفيذ - أو أعد نسبة الإنجاز إلى 0%.",
    "Completed without actual end date": "مكتمل بلا تاريخ انتهاء فعلي",
    "Enter the real finish date in Forecast / Actual End.": "أدخل تاريخ الانتهاء الحقيقي في الانتهاء المتوقع / الفعلي.",
    "Actual end after status date": "الانتهاء الفعلي بعد تاريخ الحالة",
    "A finished project cannot end in the future: correct the actual end date (or the status date in Settings).":
        "لا يمكن أن ينتهي مشروع منجز في المستقبل: صحّح تاريخ الانتهاء الفعلي (أو تاريخ الحالة في الإعدادات).",
    "Closed phase but status open": "المرحلة مغلقة والحالة مفتوحة",
    "Closed means accepted and archived: set Status to Completed (or Cancelled) - or move Phase back to where the work really is.":
        "مغلق تعني أن العمل قُبل وأُرشف: اجعل الحالة مكتمل (أو ملغى) - أو أعد المرحلة إلى حيث يقف العمل فعلًا.",
    "Completed but phase not Closed": "مكتمل والمرحلة غير مغلقة",
    "Set Phase to Closed.": "اجعل المرحلة مغلق.",
    "Not Started but phase under way": "لم يبدأ والمرحلة متقدمة",
    "If work has begun, set Status to In Progress; otherwise set Phase back to Initiation.":
        "إذا بدأ العمل فاجعل الحالة قيد التنفيذ، وإلا فأعد المرحلة إلى البدء.",
    # guide: reading the dashboard
    "Everything on the Dashboard is calculated from the Projects, Milestones and Risks & Issues sheets at the status date (Settings). Top row of cards, left to right, then the charts and lists below:":
        "كل ما في لوحة المعلومات يُحسب من أوراق المشاريع والمعالم والمخاطر والمشكلات في تاريخ الحالة (الإعدادات). "
        "البطاقات العلوية بالترتيب، ثم الرسوم والقوائم أسفلها:",
    "Item": "البند", "What it shows - how to read it": "ما يعرضه - وكيف تقرؤه",
    "Total / Active / Completed / Not Started": "الإجمالي / النشطة / المكتملة / لم تبدأ",
    "Number of projects by status. Active = In Progress, In Review, Rework or On Hold.":
        "عدد المشاريع حسب الحالة. النشطة = قيد التنفيذ أو قيد المراجعة أو إعادة عمل أو معلّق.",
    "Avg. progress (active)": "متوسط الإنجاز (النشطة)",
    "Average % Complete of the active projects that have dates, compared with their average Planned % - where they should be today if work ran evenly from start to end.":
        "متوسط نسبة الإنجاز للمشاريع النشطة التي لها تواريخ، مقارنةً بمتوسط النسبة المخططة لها - أي أين يجب أن "
        "تكون اليوم لو سار العمل بانتظام من البداية إلى النهاية.",
    "SPI (schedule index)": "مؤشر أداء الجدول (SPI)",
    "Work done / work planned to date for the active projects, weighted by duration. 1.00 = on plan; 0.88 = about 12% less done than planned. Red below 0.90, amber below 1.00.":
        "العمل المنجز ÷ العمل المخطط حتى الآن للمشاريع النشطة، مرجّحًا بالمدة. 1.00 = وفق الخطة، و0.88 = أُنجز نحو "
        "12% أقل من المخطط. أحمر تحت 0.90، وبرتقالي تحت 1.00.",
    "On Track / At Risk / Delayed": "ضمن المسار / معرّض للخطر / متأخر",
    "Number of projects with each health (section 3) and their share of the open projects.":
        "عدد المشاريع في كل مؤشر حالة (القسم 3) ونسبتها من المشاريع المفتوحة.",
    "Due in next N days": "مستحق خلال N يومًا",
    "Open projects whose baseline End Date falls within the look-ahead window (Settings).":
        "المشاريع المفتوحة التي يقع تاريخ انتهائها (خط الأساس) ضمن فترة النظرة المستقبلية (الإعدادات).",
    "Open issues / Open risks": "المشكلات المفتوحة / المخاطر المفتوحة",
    "Items on Risks & Issues that are not Closed. 'Rated High' = score 15 or more.":
        "بنود ورقة المخاطر والمشكلات غير المغلقة. 'بخطورة عالية' = درجة 15 أو أكثر.",
    "Schedule health (doughnut)": "مؤشر حالة الجدول (الرسم الدائري)",
    "Health of all projects except Cancelled.": "مؤشر حالة جميع المشاريع عدا الملغاة.",
    "Projects by status (bars)": "المشاريع حسب الحالة (أعمدة)",
    "Number of projects in each status.": "عدد المشاريع في كل حالة.",
    "Delivery pipeline (bars)": "خط التسليم (أعمدة)",
    "Open projects by baseline End Date: Overdue (end date passed, not completed), this month, the next four months, Later and No date. A tall Overdue or single-month bar shows where the pressure is.":
        "المشاريع المفتوحة حسب تاريخ الانتهاء (خط الأساس): متجاوز الموعد (انقضى تاريخ الانتهاء ولم يكتمل)، والشهر "
        "الحالي، والأشهر الأربعة التالية، ولاحقًا، وبلا تاريخ. العمود المرتفع في متجاوز الموعد أو في شهر واحد "
        "يبيّن موضع الضغط.",
    "Project status table": "جدول حالة المشاريع",
    "The 15 most critical projects: Delayed first, then At Risk, On Track, Not Started and Completed, each sorted by priority and deadline. Planned = where it should be, Actual = % Complete, Var. = Actual minus Planned in percentage points (negative = behind), Deadline = days to the baseline end.":
        "أهم 15 مشروعًا: المتأخرة أولًا، ثم المعرّضة للخطر، فضمن المسار، فلم تبدأ، فالمكتملة، وكلٌّ مرتب حسب الأولوية "
        "والموعد النهائي. المخطط = أين يجب أن يكون، والفعلي = نسبة الإنجاز، والانحراف = الفعلي ناقص المخطط بالنقاط "
        "المئوية (السالب = متأخر)، والموعد النهائي = الأيام المتبقية حتى نهاية خط الأساس.",
    "Kick-offs, deliveries and milestones due in the look-ahead window, soonest first.":
        "الانطلاقات والتسليمات والمعالم المستحقة ضمن فترة النظرة المستقبلية، الأقرب أولًا.",
    "Top open risks & issues": "أهم المخاطر والمشكلات المفتوحة",
    "The open risks and issues with the highest scores: rating, type, project and description.":
        "المخاطر والمشكلات المفتوحة ذات الدرجات الأعلى: التصنيف والنوع والمشروع والوصف.",
    "Yellow bar at the top": "الشريط الأصفر في الأعلى",
    "Number of projects whose Data Check is not OK (section 5). Shown in green when all are OK.":
        "عدد المشاريع التي فحص بياناتها ليس سليمًا (القسم 5). ويظهر باللون الأخضر عندما تكون كلها سليمة.",
    "Timeline sheet": "ورقة الجدول الزمني",
    "One bar per project from start to end, coloured by health. Dark part = work done (% Complete); hatched = running past the baseline end; diamond = milestone; the week of the status date is marked in red.":
        "شريط لكل مشروع من البداية إلى النهاية بلون مؤشر حالته. الجزء الداكن = العمل المنجز (نسبة الإنجاز)، "
        "والمخطط = تجاوز نهاية خط الأساس، والمعيّن = معلم، وأسبوع تاريخ الحالة مميّز باللون الأحمر.",
    # guide: milestones, risks, team, change log
    "Milestone status": "حالة المعلم",
    "Actual date entered, on or before the planned date.": "أُدخل التاريخ الفعلي، في التاريخ المخطط أو قبله.",
    "Actual date entered, after the planned date.": "أُدخل التاريخ الفعلي، بعد التاريخ المخطط.",
    "Planned date has passed and no actual date is entered.": "انقضى التاريخ المخطط ولم يُدخل تاريخ فعلي.",
    "Due within the look-ahead window (Settings).": "مستحق ضمن فترة النظرة المستقبلية (الإعدادات).",
    "Due later than the look-ahead window.": "مستحق بعد فترة النظرة المستقبلية.",
    "No planned date entered yet.": "لم يُدخل تاريخ مخطط بعد.",
    "Something that might happen and would hurt the project, e.g. a key animator may leave.":
        "أمر قد يحدث فيضر بالمشروع، مثل احتمال مغادرة رسّام تحريك رئيسي.",
    "A problem happening now, e.g. the client has not sent the content. Use probability 5.":
        "مشكلة تحدث الآن، مثل عدم إرسال العميل للمحتوى. استخدم الاحتمالية 5.",
    "Something the plan takes as true that is not confirmed, e.g. the venue is available for filming.":
        "أمر تفترض الخطة صحته ولم يتأكد بعد، مثل توفر موقع التصوير.",
    "Something the project needs from others, e.g. approved text from the curriculum team.":
        "أمر يحتاجه المشروع من جهة أخرى، مثل النص المعتمد من فريق المناهج.",
    "Score and rating": "الدرجة والتصنيف",
    "Score = Probability x Impact (1-25). High = 15-25, Medium = 8-14, Low = 1-7. The scale for each is in the column notes on the Risks & Issues sheet.":
        "الدرجة = الاحتمالية × الأثر (1-25). عالية = 15-25، ومتوسطة = 8-14، ومنخفضة = 1-7. مقياس كلٍّ منهما في "
        "ملاحظات الأعمدة بورقة المخاطر والمشكلات.",
    "Open = no action yet; In Progress = response under way; Monitoring = response done, still watching; Closed = no longer a concern (drops off the Dashboard).":
        "مفتوح = لم يُتخذ إجراء بعد، وقيد التنفيذ = الاستجابة جارية، وتحت المراقبة = نُفذت الاستجابة وما زالت المتابعة "
        "قائمة، ومغلق = لم يعد مصدر قلق (يختفي من لوحة المعلومات).",
    "Team load status": "حالة تحميل الفريق",
    "Leads fewer active projects than their capacity (load below 100%).":
        "يقود مشاريع نشطة أقل من طاقته (التحميل أقل من 100%).",
    "Leads exactly as many active projects as their capacity (100%).":
        "يقود عددًا من المشاريع النشطة يساوي طاقته تمامًا (100%).",
    "Leads more active projects than their capacity: rebalance or re-plan.":
        "يقود مشاريع نشطة أكثر من طاقته: أعد توزيع العمل أو التخطيط.",
    "Change Log: log a change when it is requested (Decision = Pending) and record the decision later. Only an approved change updates the Projects sheet. Schedule Impact = days the end date moves (+ later, - earlier).":
        "سجل التغييرات: سجّل التغيير عند طلبه (القرار = قيد الانتظار) ثم دوّن القرار لاحقًا. التغيير المعتمد وحده "
        "يُحدَّث في ورقة المشاريع. الأثر على الجدول = عدد الأيام التي يتحرك بها تاريخ الانتهاء (+ تأخير، - تقديم).",
    "Use it when": "استخدمه عندما",
    "What will be delivered changes: content added, removed or changed.": "يتغير ما سيُسلَّم: إضافة محتوى أو حذفه أو تعديله.",
    "Two extra scenes added; the Arabic voice-over dropped.": "إضافة مشهدين، أو إلغاء التعليق الصوتي العربي.",
    "A start, end or milestone date moves, with the same deliverable.": "يتحرك تاريخ بدء أو انتهاء أو معلم مع بقاء المُخرَج نفسه.",
    "End date moved from 31 Jan to 28 Feb because the reviewer is away.": "نقل تاريخ الانتهاء من 31 يناير إلى 28 فبراير لغياب المراجع.",
    "People, budget, equipment or suppliers change.": "يتغير الأشخاص أو الميزانية أو المعدات أو الموردون.",
    "Project paused until the budget is approved; an external studio hired.":
        "إيقاف المشروع حتى اعتماد الميزانية، أو التعاقد مع استوديو خارجي.",
    "The required standard or acceptance criteria change.": "يتغير المستوى المطلوب أو معايير القبول.",
    "Video required in 4K instead of HD; captions added for accessibility.":
        "طلب الفيديو بدقة 4K بدل HD، أو إضافة ترجمة نصية لتيسير الوصول.",
    "The whole plan is reset: management approves new baseline Start and End dates.":
        "تُعاد الخطة كلها: تعتمد الإدارة تاريخي بدء وانتهاء جديدين لخط الأساس.",
    "Project re-planned after a three-month hold. Update Start and End Date on Projects.":
        "إعادة تخطيط المشروع بعد توقف ثلاثة أشهر. حدّث تاريخي البدء والانتهاء في ورقة المشاريع.",
    "Anything that fits none of the above.": "أي تغيير لا يندرج تحت ما سبق.",
    "Project moved to another program; project lead changed; project cancelled.":
        "نقل المشروع إلى برنامج آخر، أو تغيير مسؤول المشروع، أو إلغاء المشروع.",
    # guide: common questions
    "Question": "السؤال", "Answer": "الإجابة",
    "A name or item is missing from a dropdown.": "اسم أو بند غير موجود في القائمة المنسدلة.",
    "Add it first: people on the Team sheet; deliverable types, phases and programs on Settings. Lead and Program also accept typed values.":
        "أضفه أولًا: الأشخاص في ورقة الفريق، وأنواع المُخرَجات والمراحل والبرامج في الإعدادات. ويقبل حقلا المسؤول "
        "والبرنامج الكتابة المباشرة أيضًا.",
    "Excel rejects a date, or a date shows as a number.": "يرفض Excel التاريخ، أو يظهر التاريخ رقمًا.",
    "Type the date in your computer's date format, e.g. 15/12/2026. If it shows as a number, format the cell as a date (Home > Number format > Short Date).":
        "اكتب التاريخ بصيغة التاريخ في جهازك، مثل 15/12/2026. وإذا ظهر رقمًا فنسّق الخلية كتاريخ (الصفحة الرئيسية > "
        "تنسيق الأرقام > تاريخ قصير).",
    "Excel rejects my % Complete.": "يرفض Excel نسبة الإنجاز.",
    "Type it with the % sign (75%) or as a decimal (0.75).": "اكتبها مع علامة % (75%) أو كعدد عشري (0.75).",
    "How do I remove a project?": "كيف أحذف مشروعًا؟",
    "Set Status to Cancelled to keep the history, or clear its white cells. Never delete the row.":
        "اجعل حالته ملغى ليبقى في السجل، أو امسح خلاياه البيضاء. لا تحذف الصف أبدًا.",
    "Can I insert rows or columns?": "هل أستطيع إدراج صفوف أو أعمدة؟",
    "No - use the next empty row. Capacity: 60 projects, 100 milestones, 50 risks and issues, 25 team members, 50 change requests.":
        "لا - استخدم أول صف فارغ. السعة: 60 مشروعًا، و100 معلم، و50 خطرًا ومشكلة، و25 عضوًا في الفريق، و50 طلب تغيير.",
    "A project finished. What do I change?": "انتهى مشروع. ماذا أغيّر؟",
    "Status = Completed, % Complete = 100%, Phase = Closed, and the real finish date in Forecast / Actual End. Keep the baseline End Date: the difference is shown as Slip.":
        "الحالة = مكتمل، ونسبة الإنجاز = 100%، والمرحلة = مغلق، وتاريخ الانتهاء الحقيقي في الانتهاء المتوقع / الفعلي. "
        "أبقِ تاريخ الانتهاء (خط الأساس) كما هو: يظهر الفرق في عمود الانزلاق.",
    "Management approved a new end date.": "اعتمدت الإدارة تاريخ انتهاء جديدًا.",
    "Log it in the Change Log as Approved, then update the baseline End Date on Projects (and clear Forecast / Actual End if it is now the same).":
        "سجّله في سجل التغييرات بقرار معتمد، ثم حدّث تاريخ الانتهاء (خط الأساس) في ورقة المشاريع (وامسح الانتهاء "
        "المتوقع / الفعلي إن أصبح مطابقًا له).",
    "Health looks wrong for a project.": "مؤشر حالة مشروع يبدو غير صحيح.",
    "Check its dates, % Complete and Status against the rules in section 3. If your judgement still differs, use Health Override and explain why in Notes.":
        "راجع تواريخه ونسبة إنجازه وحالته وفق القواعد في القسم 3. وإن ظل تقديرك مختلفًا فاستخدم تجاوز مؤشر الحالة "
        "ووضّح السبب في الملاحظات.",
    "The Dashboard does not change.": "لوحة المعلومات لا تتغير.",
    "Check Settings > Status date (blank = today). In Excel set Formulas > Calculation Options > Automatic; if the file opened in Protected View, click Enable Editing.":
        "راجع الإعدادات > تاريخ الحالة (فارغ = اليوم). وفي Excel اختر الصيغ > خيارات الحساب > تلقائي، وإذا فُتح الملف "
        "في طريقة العرض المحمية فانقر تمكين التحرير.",
    "Can I filter or sort?": "هل أستطيع التصفية أو الفرز؟",
    "Use the filter buttons in the header rows to look at a subset, then clear the filter. No need to sort: the Dashboard and Timeline sort automatically.":
        "استخدم أزرار التصفية في صفوف العناوين لعرض جزء من البيانات ثم امسح التصفية. ولا حاجة إلى الفرز: لوحة "
        "المعلومات والجدول الزمني يُرتَّبان تلقائيًا.",
    "What is the hidden Calc sheet?": "ما ورقة حسابات المخفية؟",
    "Helper calculations for the Dashboard and Timeline. Do not unhide or edit it.":
        "حسابات مساعدة للوحة المعلومات والجدول الزمني. لا تُظهرها ولا تعدّلها.",
}

TRANSLATIONS = {}
for _d in (VALUES, SAMPLE, UI):
    for _k, _v in _d.items():
        assert "," not in _v or _d is not VALUES, f"list values must not contain commas: {_v}"
        TRANSLATIONS[_k] = _v
