import { useState, useCallback } from "react";
import * as XLSX from "xlsx";


const enrichment = {
  "علم": { tashkeel: "عِلْم", pos: "noun", gender: "Masculine", meaning: "knowledge, science", plural: "عُلُوم" },
  "كتب": { tashkeel: "كَتَبَ", pos: "verb", meaning: "to write, prescribe", past: "كَتَبَ", present: "يَكْتُبُ", masdar: "كِتَابَة", masdarEn: "writing", prep: "" },
  "قرأ": { tashkeel: "قَرَأَ", pos: "verb", meaning: "to read, recite", past: "قَرَأَ", present: "يَقْرَأُ", masdar: "قِرَاءَة", masdarEn: "reading, recitation", prep: "" },
  "كتاب": { tashkeel: "كِتَاب", pos: "noun", gender: "Masculine", meaning: "book", plural: "كُتُب" },
  "قلم": { tashkeel: "قَلَم", pos: "noun", gender: "Masculine", meaning: "pen", plural: "أَقْلَام" },
  "مدرسة": { tashkeel: "مَدْرَسَة", pos: "noun", gender: "Feminine", meaning: "school", plural: "مَدَارِس" },
  "معلم": { tashkeel: "مُعَلِّم", pos: "noun", gender: "Masculine", meaning: "teacher (male)", plural: "مُعَلِّمُون" },
  "طالب": { tashkeel: "طَالِب", pos: "noun", gender: "Masculine", meaning: "student (male)", plural: "طُلَّاب" },
  "بيت": { tashkeel: "بَيْت", pos: "noun", gender: "Masculine", meaning: "house, home", plural: "بُيُوت" },
  "ولد": { tashkeel: "وَلَد", pos: "noun", gender: "Masculine", meaning: "child, son", plural: "أَوْلَاد" },
  "بنت": { tashkeel: "بِنْت", pos: "noun", gender: "Feminine", meaning: "girl, daughter", plural: "بَنَات" },
  "رجل": { tashkeel: "رَجُل", pos: "noun", gender: "Masculine", meaning: "man", plural: "رِجَال" },
  "امرأة": { tashkeel: "اِمْرَأَة", pos: "noun", gender: "Feminine", meaning: "woman", plural: "نِسَاء" },
  "أب": { tashkeel: "أَب", pos: "noun", gender: "Masculine", meaning: "father", plural: "آبَاء" },
  "أم": { tashkeel: "أُمّ", pos: "noun", gender: "Feminine", meaning: "mother", plural: "أُمَّهَات" },
  "أخ": { tashkeel: "أَخ", pos: "noun", gender: "Masculine", meaning: "brother", plural: "إِخْوَة" },
  "أخت": { tashkeel: "أُخْت", pos: "noun", gender: "Feminine", meaning: "sister", plural: "أَخَوَات" },
  "ابن": { tashkeel: "اِبْن", pos: "noun", gender: "Masculine", meaning: "son", plural: "أَبْنَاء" },
  "ماء": { tashkeel: "مَاء", pos: "noun", gender: "Masculine", meaning: "water", plural: "مِيَاه" },
  "أرض": { tashkeel: "أَرْض", pos: "noun", gender: "Feminine", meaning: "earth, land", plural: "أَرَضُون" },
  "سماء": { tashkeel: "سَمَاء", pos: "noun", gender: "Feminine", meaning: "sky, heaven", plural: "سَمَاوَات" },
  "شمس": { tashkeel: "شَمْس", pos: "noun", gender: "Feminine", meaning: "sun", plural: "شُمُوس" },
  "قمر": { tashkeel: "قَمَر", pos: "noun", gender: "Masculine", meaning: "moon", plural: "أَقْمَار" },
  "نجم": { tashkeel: "نَجْم", pos: "noun", gender: "Masculine", meaning: "star", plural: "نُجُوم" },
  "يوم": { tashkeel: "يَوْم", pos: "noun", gender: "Masculine", meaning: "day", plural: "أَيَّام" },
  "ليل": { tashkeel: "لَيْل", pos: "noun", gender: "Masculine", meaning: "night", plural: "لَيَالٍ" },
  "ليلة": { tashkeel: "لَيْلَة", pos: "noun", gender: "Feminine", meaning: "night", plural: "لَيَالٍ" },
  "وقت": { tashkeel: "وَقْت", pos: "noun", gender: "Masculine", meaning: "time", plural: "أَوْقَات" },
  "ساعة": { tashkeel: "سَاعَة", pos: "noun", gender: "Feminine", meaning: "hour, clock", plural: "سَاعَات" },
  "سنة": { tashkeel: "سَنَة", pos: "noun", gender: "Feminine", meaning: "year", plural: "سَنَوَات / سِنِين" },
  "شهر": { tashkeel: "شَهْر", pos: "noun", gender: "Masculine", meaning: "month", plural: "شُهُور / أَشْهُر" },
  "عام": { tashkeel: "عَام", pos: "noun", gender: "Masculine", meaning: "year", plural: "أَعْوَام" },
  "أسبوع": { tashkeel: "أُسْبُوع", pos: "noun", gender: "Masculine", meaning: "week", plural: "أَسَابِيع" },
  "باب": { tashkeel: "بَاب", pos: "noun", gender: "Masculine", meaning: "door, chapter", plural: "أَبْوَاب" },
  "نار": { tashkeel: "نَار", pos: "noun", gender: "Feminine", meaning: "fire", plural: "نِيرَان" },
  "جنة": { tashkeel: "جَنَّة", pos: "noun", gender: "Feminine", meaning: "garden, paradise", plural: "جَنَّات" },
  "نفس": { tashkeel: "نَفْس", pos: "noun", gender: "Feminine", meaning: "soul, self", plural: "أَنْفُس / نُفُوس" },
  "قلب": { tashkeel: "قَلْب", pos: "noun", gender: "Masculine", meaning: "heart", plural: "قُلُوب" },
  "عين": { tashkeel: "عَيْن", pos: "noun", gender: "Feminine", meaning: "eye, spring", plural: "أَعْيُن / عُيُون" },
  "يد": { tashkeel: "يَد", pos: "noun", gender: "Feminine", meaning: "hand", plural: "أَيْدٍ / أَيَادٍ" },
  "رأس": { tashkeel: "رَأْس", pos: "noun", gender: "Masculine", meaning: "head", plural: "رُؤُوس" },
  "وجه": { tashkeel: "وَجْه", pos: "noun", gender: "Masculine", meaning: "face", plural: "وُجُوه" },
  "رب": { tashkeel: "رَبّ", pos: "noun", gender: "Masculine", meaning: "lord, nourisher", plural: "أَرْبَاب" },
  "الله": { tashkeel: "اللّٰه", pos: "noun", gender: "Masculine", meaning: "God, Allah", plural: "—" },
  "نبي": { tashkeel: "نَبِيّ", pos: "noun", gender: "Masculine", meaning: "prophet", plural: "أَنْبِيَاء" },
  "رسول": { tashkeel: "رَسُول", pos: "noun", gender: "Masculine", meaning: "messenger", plural: "رُسُل" },
  "دين": { tashkeel: "دِين", pos: "noun", gender: "Masculine", meaning: "religion, faith", plural: "أَدْيَان" },
  "صلاة": { tashkeel: "صَلَاة", pos: "noun", gender: "Feminine", meaning: "prayer", plural: "صَلَوَات" },
  "إيمان": { tashkeel: "إِيمَان", pos: "noun", gender: "Masculine", meaning: "faith, belief", plural: "—" },
  "إسلام": { tashkeel: "إِسْلَام", pos: "noun", gender: "Masculine", meaning: "Islam, submission", plural: "—" },
  "آية": { tashkeel: "آيَة", pos: "noun", gender: "Feminine", meaning: "verse, sign", plural: "آيَات" },
  "سورة": { tashkeel: "سُورَة", pos: "noun", gender: "Feminine", meaning: "chapter (of Quran)", plural: "سُوَر" },
  "حق": { tashkeel: "حَقّ", pos: "noun", gender: "Masculine", meaning: "truth, right", plural: "حُقُوق" },
  "باطل": { tashkeel: "بَاطِل", pos: "adj", meaning: "false, void", forms: "بَاطِلَة (f.)" },
  "ناس": { tashkeel: "نَاس", pos: "noun", gender: "Masculine", meaning: "people", plural: "أُنَاس" },
  "قوم": { tashkeel: "قَوْم", pos: "noun", gender: "Masculine", meaning: "people, nation", plural: "أَقْوَام" },
  "أمة": { tashkeel: "أُمَّة", pos: "noun", gender: "Feminine", meaning: "nation, community", plural: "أُمَم" },
  "عبد": { tashkeel: "عَبْد", pos: "noun", gender: "Masculine", meaning: "servant, slave", plural: "عِبَاد / عَبِيد" },
  "ملك": { tashkeel: "مَلِك", pos: "noun", gender: "Masculine", meaning: "king", plural: "مُلُوك" },
  "أمر": { tashkeel: "أَمْر", pos: "noun", gender: "Masculine", meaning: "command, matter, affair", plural: "أُمُور" },
  "شيء": { tashkeel: "شَيْء", pos: "noun", gender: "Masculine", meaning: "thing", plural: "أَشْيَاء" },
  "عمل": { tashkeel: "عَمَل", pos: "noun", gender: "Masculine", meaning: "deed, work, action", plural: "أَعْمَال" },
  "طريق": { tashkeel: "طَرِيق", pos: "noun", gender: "Masc./Fem.", meaning: "road, path, way", plural: "طُرُق" },
  "مال": { tashkeel: "مَال", pos: "noun", gender: "Masculine", meaning: "wealth, property", plural: "أَمْوَال" },
  "كلمة": { tashkeel: "كَلِمَة", pos: "noun", gender: "Feminine", meaning: "word", plural: "كَلِمَات" },
  "حياة": { tashkeel: "حَيَاة", pos: "noun", gender: "Feminine", meaning: "life", plural: "حَيَوَات" },
  "موت": { tashkeel: "مَوْت", pos: "noun", gender: "Masculine", meaning: "death", plural: "—" },
  "ذنب": { tashkeel: "ذَنْب", pos: "noun", gender: "Masculine", meaning: "sin, fault", plural: "ذُنُوب" },
  "خير": { tashkeel: "خَيْر", pos: "noun", gender: "Masculine", meaning: "good, goodness", plural: "خُيُور" },
  "شر": { tashkeel: "شَرّ", pos: "noun", gender: "Masculine", meaning: "evil", plural: "شُرُور" },
  "عذاب": { tashkeel: "عَذَاب", pos: "noun", gender: "Masculine", meaning: "punishment, torment", plural: "—" },
  "رحمة": { tashkeel: "رَحْمَة", pos: "noun", gender: "Feminine", meaning: "mercy", plural: "—" },
  "نعمة": { tashkeel: "نِعْمَة", pos: "noun", gender: "Feminine", meaning: "blessing, favour", plural: "نِعَم" },
  "جبل": { tashkeel: "جَبَل", pos: "noun", gender: "Masculine", meaning: "mountain", plural: "جِبَال" },
  "بحر": { tashkeel: "بَحْر", pos: "noun", gender: "Masculine", meaning: "sea", plural: "بِحَار" },
  "نهر": { tashkeel: "نَهْر", pos: "noun", gender: "Masculine", meaning: "river", plural: "أَنْهَار" },
  "شجرة": { tashkeel: "شَجَرَة", pos: "noun", gender: "Feminine", meaning: "tree", plural: "أَشْجَار" },
  "حجر": { tashkeel: "حَجَر", pos: "noun", gender: "Masculine", meaning: "stone", plural: "أَحْجَار / حِجَارَة" },
  "سبيل": { tashkeel: "سَبِيل", pos: "noun", gender: "Masc./Fem.", meaning: "way, path", plural: "سُبُل" },
  "مكان": { tashkeel: "مَكَان", pos: "noun", gender: "Masculine", meaning: "place", plural: "أَمَاكِن / أَمْكِنَة" },
  "مدينة": { tashkeel: "مَدِينَة", pos: "noun", gender: "Feminine", meaning: "city", plural: "مُدُن" },
  "قرية": { tashkeel: "قَرْيَة", pos: "noun", gender: "Feminine", meaning: "village", plural: "قُرًى" },
  "دار": { tashkeel: "دَار", pos: "noun", gender: "Feminine", meaning: "house, abode", plural: "دُور / دِيَار" },
  "مسجد": { tashkeel: "مَسْجِد", pos: "noun", gender: "Masculine", meaning: "mosque", plural: "مَسَاجِد" },
  "جهنم": { tashkeel: "جَهَنَّم", pos: "noun", gender: "Feminine", meaning: "Hell", plural: "—" },
  "فتنة": { tashkeel: "فِتْنَة", pos: "noun", gender: "Feminine", meaning: "trial, temptation, strife", plural: "فِتَن" },
  "ظلم": { tashkeel: "ظُلْم", pos: "noun", gender: "Masculine", meaning: "injustice, oppression", plural: "—" },
  "نور": { tashkeel: "نُور", pos: "noun", gender: "Masculine", meaning: "light", plural: "أَنْوَار" },
  "ظلمة": { tashkeel: "ظُلْمَة", pos: "noun", gender: "Feminine", meaning: "darkness", plural: "ظُلُمَات" },
  "كفر": { tashkeel: "كُفْر", pos: "noun", gender: "Masculine", meaning: "disbelief", plural: "—" },
  "هدى": { tashkeel: "هُدًى", pos: "noun", gender: "Masculine", meaning: "guidance", plural: "—" },
  "ضلالة": { tashkeel: "ضَلَالَة", pos: "noun", gender: "Feminine", meaning: "misguidance", plural: "—" },
  "حكم": { tashkeel: "حُكْم", pos: "noun", gender: "Masculine", meaning: "judgment, ruling", plural: "أَحْكَام" },
  "ملائكة": { tashkeel: "مَلَائِكَة", pos: "noun", gender: "Masculine", meaning: "angels", plural: "(already plural, sg. مَلَك)" },
  "شيطان": { tashkeel: "شَيْطَان", pos: "noun", gender: "Masculine", meaning: "devil, Satan", plural: "شَيَاطِين" },
  "جن": { tashkeel: "جِنّ", pos: "noun", gender: "Masculine", meaning: "jinn", plural: "—" },
  "إنس": { tashkeel: "إِنْس", pos: "noun", gender: "Masculine", meaning: "humankind", plural: "—" },
  "إنسان": { tashkeel: "إِنْسَان", pos: "noun", gender: "Masculine", meaning: "human being", plural: "أُنَاس / نَاس" },
  "صدر": { tashkeel: "صَدْر", pos: "noun", gender: "Masculine", meaning: "chest, breast", plural: "صُدُور" },
  "بطن": { tashkeel: "بَطْن", pos: "noun", gender: "Masculine", meaning: "belly, stomach", plural: "بُطُون" },
  "لسان": { tashkeel: "لِسَان", pos: "noun", gender: "Masculine", meaning: "tongue, language", plural: "أَلْسِنَة" },
  "أذن": { tashkeel: "أُذُن", pos: "noun", gender: "Feminine", meaning: "ear", plural: "آذَان" },
  "رجل2": { tashkeel: "رِجْل", pos: "noun", gender: "Feminine", meaning: "foot, leg", plural: "أَرْجُل" },
  "دم": { tashkeel: "دَم", pos: "noun", gender: "Masculine", meaning: "blood", plural: "دِمَاء" },
  "روح": { tashkeel: "رُوح", pos: "noun", gender: "Feminine", meaning: "spirit, soul", plural: "أَرْوَاح" },
  "عقل": { tashkeel: "عَقْل", pos: "noun", gender: "Masculine", meaning: "mind, intellect", plural: "عُقُول" },
  "صوت": { tashkeel: "صَوْت", pos: "noun", gender: "Masculine", meaning: "voice, sound", plural: "أَصْوَات" },
  // Verbs
  "قال": { tashkeel: "قَالَ", pos: "verb", meaning: "to say", past: "قَالَ", present: "يَقُولُ", masdar: "قَوْل", masdarEn: "saying, speech", prep: "" },
  "جعل": { tashkeel: "جَعَلَ", pos: "verb", meaning: "to make, place, put", past: "جَعَلَ", present: "يَجْعَلُ", masdar: "جَعْل", masdarEn: "making, placing", prep: "" },
  "ذهب": { tashkeel: "ذَهَبَ", pos: "verb", meaning: "to go", past: "ذَهَبَ", present: "يَذْهَبُ", masdar: "ذَهَاب", masdarEn: "going", prep: "" },
  "جاء": { tashkeel: "جَاءَ", pos: "verb", meaning: "to come", past: "جَاءَ", present: "يَجِيءُ", masdar: "مَجِيء", masdarEn: "coming", prep: "" },
  "آمن": { tashkeel: "آمَنَ", pos: "verb", meaning: "to believe", past: "آمَنَ", present: "يُؤْمِنُ", masdar: "إِيمَان", masdarEn: "faith, belief", prep: "بِـ (in)" },
  "عمل2": { tashkeel: "عَمِلَ", pos: "verb", meaning: "to do, work", past: "عَمِلَ", present: "يَعْمَلُ", masdar: "عَمَل", masdarEn: "deed, action", prep: "" },
  "أنزل": { tashkeel: "أَنْزَلَ", pos: "verb", meaning: "to send down, reveal", past: "أَنْزَلَ", present: "يُنْزِلُ", masdar: "إِنْزَال", masdarEn: "sending down, revelation", prep: "" },
  "رأى": { tashkeel: "رَأَى", pos: "verb", meaning: "to see", past: "رَأَى", present: "يَرَى", masdar: "رُؤْيَة", masdarEn: "seeing, vision", prep: "" },
  "أتى": { tashkeel: "أَتَى", pos: "verb", meaning: "to come, bring", past: "أَتَى", present: "يَأْتِي", masdar: "إِتْيَان", masdarEn: "coming", prep: "" },
  "دعا": { tashkeel: "دَعَا", pos: "verb", meaning: "to call, invite, supplicate", past: "دَعَا", present: "يَدْعُو", masdar: "دُعَاء / دَعْوَة", masdarEn: "supplication, calling", prep: "" },
  "أخذ": { tashkeel: "أَخَذَ", pos: "verb", meaning: "to take", past: "أَخَذَ", present: "يَأْخُذُ", masdar: "أَخْذ", masdarEn: "taking", prep: "" },
  "شاء": { tashkeel: "شَاءَ", pos: "verb", meaning: "to wish, will", past: "شَاءَ", present: "يَشَاءُ", masdar: "مَشِيئَة", masdarEn: "will, desire", prep: "" },
  "خلق": { tashkeel: "خَلَقَ", pos: "verb", meaning: "to create", past: "خَلَقَ", present: "يَخْلُقُ", masdar: "خَلْق", masdarEn: "creation", prep: "" },
  "أرسل": { tashkeel: "أَرْسَلَ", pos: "verb", meaning: "to send", past: "أَرْسَلَ", present: "يُرْسِلُ", masdar: "إِرْسَال", masdarEn: "sending", prep: "" },
  "أراد": { tashkeel: "أَرَادَ", pos: "verb", meaning: "to want, intend", past: "أَرَادَ", present: "يُرِيدُ", masdar: "إِرَادَة", masdarEn: "will, desire", prep: "" },
  "هدى2": { tashkeel: "هَدَى", pos: "verb", meaning: "to guide", past: "هَدَى", present: "يَهْدِي", masdar: "هِدَايَة / هُدًى", masdarEn: "guidance", prep: "" },
  "ضرب": { tashkeel: "ضَرَبَ", pos: "verb", meaning: "to strike, give (an example)", past: "ضَرَبَ", present: "يَضْرِبُ", masdar: "ضَرْب", masdarEn: "striking", prep: "" },
  "نصر": { tashkeel: "نَصَرَ", pos: "verb", meaning: "to help, give victory", past: "نَصَرَ", present: "يَنْصُرُ", masdar: "نَصْر", masdarEn: "help, victory", prep: "" },
  "خرج": { tashkeel: "خَرَجَ", pos: "verb", meaning: "to go out, exit", past: "خَرَجَ", present: "يَخْرُجُ", masdar: "خُرُوج", masdarEn: "going out, exit", prep: "" },
  "دخل": { tashkeel: "دَخَلَ", pos: "verb", meaning: "to enter", past: "دَخَلَ", present: "يَدْخُلُ", masdar: "دُخُول", masdarEn: "entering, entry", prep: "" },
  "سمع": { tashkeel: "سَمِعَ", pos: "verb", meaning: "to hear, listen", past: "سَمِعَ", present: "يَسْمَعُ", masdar: "سَمْع / سَمَاع", masdarEn: "hearing, listening", prep: "" },
  "فعل": { tashkeel: "فَعَلَ", pos: "verb", meaning: "to do", past: "فَعَلَ", present: "يَفْعَلُ", masdar: "فِعْل", masdarEn: "doing, action", prep: "" },
  "وجد": { tashkeel: "وَجَدَ", pos: "verb", meaning: "to find", past: "وَجَدَ", present: "يَجِدُ", masdar: "وُجُود / وِجْدَان", masdarEn: "finding, existence", prep: "" },
  "نزل": { tashkeel: "نَزَلَ", pos: "verb", meaning: "to descend, come down", past: "نَزَلَ", present: "يَنْزِلُ", masdar: "نُزُول", masdarEn: "descending", prep: "" },
  "ترك": { tashkeel: "تَرَكَ", pos: "verb", meaning: "to leave, abandon", past: "تَرَكَ", present: "يَتْرُكُ", masdar: "تَرْك", masdarEn: "leaving, abandonment", prep: "" },
  "أكل": { tashkeel: "أَكَلَ", pos: "verb", meaning: "to eat", past: "أَكَلَ", present: "يَأْكُلُ", masdar: "أَكْل", masdarEn: "eating", prep: "" },
  "حمل": { tashkeel: "حَمَلَ", pos: "verb", meaning: "to carry, bear", past: "حَمَلَ", present: "يَحْمِلُ", masdar: "حَمْل", masdarEn: "carrying", prep: "" },
  "وضع": { tashkeel: "وَضَعَ", pos: "verb", meaning: "to put, place", past: "وَضَعَ", present: "يَضَعُ", masdar: "وَضْع", masdarEn: "placing, putting", prep: "" },
  "فتح": { tashkeel: "فَتَحَ", pos: "verb", meaning: "to open, conquer", past: "فَتَحَ", present: "يَفْتَحُ", masdar: "فَتْح", masdarEn: "opening, conquest", prep: "" },
  "قتل": { tashkeel: "قَتَلَ", pos: "verb", meaning: "to kill", past: "قَتَلَ", present: "يَقْتُلُ", masdar: "قَتْل", masdarEn: "killing", prep: "" },
  "رجع": { tashkeel: "رَجَعَ", pos: "verb", meaning: "to return", past: "رَجَعَ", present: "يَرْجِعُ", masdar: "رُجُوع", masdarEn: "returning", prep: "" },
  "عبد2": { tashkeel: "عَبَدَ", pos: "verb", meaning: "to worship", past: "عَبَدَ", present: "يَعْبُدُ", masdar: "عِبَادَة", masdarEn: "worship", prep: "" },
  "ظلم2": { tashkeel: "ظَلَمَ", pos: "verb", meaning: "to oppress, wrong", past: "ظَلَمَ", present: "يَظْلِمُ", masdar: "ظُلْم", masdarEn: "oppression, injustice", prep: "" },
  "كفر2": { tashkeel: "كَفَرَ", pos: "verb", meaning: "to disbelieve, be ungrateful", past: "كَفَرَ", present: "يَكْفُرُ", masdar: "كُفْر", masdarEn: "disbelief", prep: "بِـ (in)" },
  "غفر": { tashkeel: "غَفَرَ", pos: "verb", meaning: "to forgive", past: "غَفَرَ", present: "يَغْفِرُ", masdar: "غُفْرَان / مَغْفِرَة", masdarEn: "forgiveness", prep: "لِـ (for someone)" },
  "أنفق": { tashkeel: "أَنْفَقَ", pos: "verb", meaning: "to spend", past: "أَنْفَقَ", present: "يُنْفِقُ", masdar: "إِنْفَاق", masdarEn: "spending", prep: "" },
  "صلى": { tashkeel: "صَلَّى", pos: "verb", meaning: "to pray", past: "صَلَّى", present: "يُصَلِّي", masdar: "صَلَاة", masdarEn: "prayer", prep: "" },
  "حسب": { tashkeel: "حَسِبَ", pos: "verb", meaning: "to reckon, think", past: "حَسِبَ", present: "يَحْسَبُ", masdar: "حِسْبَان", masdarEn: "reckoning", prep: "" },
  "تاب": { tashkeel: "تَابَ", pos: "verb", meaning: "to repent", past: "تَابَ", present: "يَتُوبُ", masdar: "تَوْبَة", masdarEn: "repentance", prep: "عَلَى (upon) / إِلَى (to)" },
  "صبر": { tashkeel: "صَبَرَ", pos: "verb", meaning: "to be patient", past: "صَبَرَ", present: "يَصْبِرُ", masdar: "صَبْر", masdarEn: "patience", prep: "عَلَى (upon)" },
  "مات": { tashkeel: "مَاتَ", pos: "verb", meaning: "to die", past: "مَاتَ", present: "يَمُوتُ", masdar: "مَوْت", masdarEn: "death", prep: "" },
  "أحب": { tashkeel: "أَحَبَّ", pos: "verb", meaning: "to love", past: "أَحَبَّ", present: "يُحِبُّ", masdar: "حُبّ / مَحَبَّة", masdarEn: "love", prep: "" },
  "خاف": { tashkeel: "خَافَ", pos: "verb", meaning: "to fear", past: "خَافَ", present: "يَخَافُ", masdar: "خَوْف", masdarEn: "fear", prep: "مِنْ (of)" },
  "بعث": { tashkeel: "بَعَثَ", pos: "verb", meaning: "to send, resurrect", past: "بَعَثَ", present: "يَبْعَثُ", masdar: "بَعْث", masdarEn: "sending, resurrection", prep: "" },
  "أشرك": { tashkeel: "أَشْرَكَ", pos: "verb", meaning: "to associate partners (with God)", past: "أَشْرَكَ", present: "يُشْرِكُ", masdar: "إِشْرَاك", masdarEn: "associating partners", prep: "بِـ (with)" },
  "صدق": { tashkeel: "صَدَقَ", pos: "verb", meaning: "to be truthful", past: "صَدَقَ", present: "يَصْدُقُ", masdar: "صِدْق", masdarEn: "truthfulness", prep: "" },
  "كذب": { tashkeel: "كَذَبَ", pos: "verb", meaning: "to lie, deny", past: "كَذَبَ", present: "يَكْذِبُ", masdar: "كِذْب / كَذِب", masdarEn: "lying, denial", prep: "" },
  "شكر": { tashkeel: "شَكَرَ", pos: "verb", meaning: "to thank, be grateful", past: "شَكَرَ", present: "يَشْكُرُ", masdar: "شُكْر", masdarEn: "gratitude", prep: "لِـ (to)" },
  "أمر2": { tashkeel: "أَمَرَ", pos: "verb", meaning: "to command, order", past: "أَمَرَ", present: "يَأْمُرُ", masdar: "أَمْر", masdarEn: "commanding", prep: "بِـ (with/to do)" },
  "نهى": { tashkeel: "نَهَى", pos: "verb", meaning: "to forbid, prohibit", past: "نَهَى", present: "يَنْهَى", masdar: "نَهْي", masdarEn: "prohibition", prep: "عَنْ (from)" },
  "سأل": { tashkeel: "سَأَلَ", pos: "verb", meaning: "to ask", past: "سَأَلَ", present: "يَسْأَلُ", masdar: "سُؤَال", masdarEn: "question, asking", prep: "عَنْ (about)" },
  "أعطى": { tashkeel: "أَعْطَى", pos: "verb", meaning: "to give", past: "أَعْطَى", present: "يُعْطِي", masdar: "إِعْطَاء", masdarEn: "giving", prep: "" },
  "بدل": { tashkeel: "بَدَّلَ", pos: "verb", meaning: "to change, replace", past: "بَدَّلَ", present: "يُبَدِّلُ", masdar: "تَبْدِيل", masdarEn: "changing, replacement", prep: "" },
  "حرم": { tashkeel: "حَرَّمَ", pos: "verb", meaning: "to forbid, make unlawful", past: "حَرَّمَ", present: "يُحَرِّمُ", masdar: "تَحْرِيم", masdarEn: "prohibition", prep: "" },
  "أحل": { tashkeel: "أَحَلَّ", pos: "verb", meaning: "to make lawful", past: "أَحَلَّ", present: "يُحِلُّ", masdar: "إِحْلَال", masdarEn: "making lawful", prep: "" },
  "وعد": { tashkeel: "وَعَدَ", pos: "verb", meaning: "to promise", past: "وَعَدَ", present: "يَعِدُ", masdar: "وَعْد", masdarEn: "promise", prep: "" },
  "ذكر": { tashkeel: "ذَكَرَ", pos: "verb", meaning: "to remember, mention", past: "ذَكَرَ", present: "يَذْكُرُ", masdar: "ذِكْر", masdarEn: "remembrance, mention", prep: "" },
  "تبع": { tashkeel: "تَبِعَ", pos: "verb", meaning: "to follow", past: "تَبِعَ", present: "يَتْبَعُ", masdar: "تَبَع / اتِّبَاع", masdarEn: "following", prep: "" },
  "بلغ": { tashkeel: "بَلَغَ", pos: "verb", meaning: "to reach", past: "بَلَغَ", present: "يَبْلُغُ", masdar: "بُلُوغ", masdarEn: "reaching, attainment", prep: "" },
  "حكم2": { tashkeel: "حَكَمَ", pos: "verb", meaning: "to judge, rule", past: "حَكَمَ", present: "يَحْكُمُ", masdar: "حُكْم", masdarEn: "judgment, ruling", prep: "بِـ / عَلَى" },
  "وقع": { tashkeel: "وَقَعَ", pos: "verb", meaning: "to fall, happen", past: "وَقَعَ", present: "يَقَعُ", masdar: "وُقُوع", masdarEn: "falling, happening", prep: "" },
  "طلب": { tashkeel: "طَلَبَ", pos: "verb", meaning: "to seek, request", past: "طَلَبَ", present: "يَطْلُبُ", masdar: "طَلَب", masdarEn: "seeking, request", prep: "" },
  "جمع": { tashkeel: "جَمَعَ", pos: "verb", meaning: "to gather, collect", past: "جَمَعَ", present: "يَجْمَعُ", masdar: "جَمْع", masdarEn: "gathering", prep: "" },
  "مشى": { tashkeel: "مَشَى", pos: "verb", meaning: "to walk", past: "مَشَى", present: "يَمْشِي", masdar: "مَشْي", masdarEn: "walking", prep: "" },
  "قام": { tashkeel: "قَامَ", pos: "verb", meaning: "to stand, rise", past: "قَامَ", present: "يَقُومُ", masdar: "قِيَام", masdarEn: "standing, rising", prep: "" },
  "جلس": { tashkeel: "جَلَسَ", pos: "verb", meaning: "to sit", past: "جَلَسَ", present: "يَجْلِسُ", masdar: "جُلُوس", masdarEn: "sitting", prep: "" },
  "نام": { tashkeel: "نَامَ", pos: "verb", meaning: "to sleep", past: "نَامَ", present: "يَنَامُ", masdar: "نَوْم", masdarEn: "sleep", prep: "" },
  "وصل": { tashkeel: "وَصَلَ", pos: "verb", meaning: "to arrive, connect", past: "وَصَلَ", present: "يَصِلُ", masdar: "وُصُول", masdarEn: "arrival, reaching", prep: "إِلَى (to)" },
  "لعب": { tashkeel: "لَعِبَ", pos: "verb", meaning: "to play", past: "لَعِبَ", present: "يَلْعَبُ", masdar: "لَعِب / لُعْب", masdarEn: "playing", prep: "" },
  "بكى": { tashkeel: "بَكَى", pos: "verb", meaning: "to cry, weep", past: "بَكَى", present: "يَبْكِي", masdar: "بُكَاء", masdarEn: "crying, weeping", prep: "" },
  "ضحك": { tashkeel: "ضَحِكَ", pos: "verb", meaning: "to laugh", past: "ضَحِكَ", present: "يَضْحَكُ", masdar: "ضَحِك / ضِحْك", masdarEn: "laughing", prep: "" },
  "نظر": { tashkeel: "نَظَرَ", pos: "verb", meaning: "to look", past: "نَظَرَ", present: "يَنْظُرُ", masdar: "نَظَر", masdarEn: "looking, sight", prep: "إِلَى (at)" },
  "بنى": { tashkeel: "بَنَى", pos: "verb", meaning: "to build", past: "بَنَى", present: "يَبْنِي", masdar: "بِنَاء", masdarEn: "building, construction", prep: "" },
  "سكن": { tashkeel: "سَكَنَ", pos: "verb", meaning: "to reside, dwell", past: "سَكَنَ", present: "يَسْكُنُ", masdar: "سُكُون / سَكَن", masdarEn: "dwelling, stillness", prep: "" },
  "حفظ": { tashkeel: "حَفِظَ", pos: "verb", meaning: "to memorize, protect", past: "حَفِظَ", present: "يَحْفَظُ", masdar: "حِفْظ", masdarEn: "memorization, protection", prep: "" },
  "منع": { tashkeel: "مَنَعَ", pos: "verb", meaning: "to prevent, forbid", past: "مَنَعَ", present: "يَمْنَعُ", masdar: "مَنْع", masdarEn: "prevention", prep: "مِنْ (from)" },
  "بيع": { tashkeel: "بَاعَ", pos: "verb", meaning: "to sell", past: "بَاعَ", present: "يَبِيعُ", masdar: "بَيْع", masdarEn: "selling, sale", prep: "" },
  "شرب": { tashkeel: "شَرِبَ", pos: "verb", meaning: "to drink", past: "شَرِبَ", present: "يَشْرَبُ", masdar: "شُرْب", masdarEn: "drinking", prep: "" },
  "كسب": { tashkeel: "كَسَبَ", pos: "verb", meaning: "to earn, gain", past: "كَسَبَ", present: "يَكْسِبُ", masdar: "كَسْب", masdarEn: "earning, gain", prep: "" },
  "علم2": { tashkeel: "عَلِمَ", pos: "verb", meaning: "to know", past: "عَلِمَ", present: "يَعْلَمُ", masdar: "عِلْم", masdarEn: "knowledge", prep: "" },
  "فهم": { tashkeel: "فَهِمَ", pos: "verb", meaning: "to understand", past: "فَهِمَ", present: "يَفْهَمُ", masdar: "فَهْم", masdarEn: "understanding", prep: "" },
  // Adjectives
  "كبير": { tashkeel: "كَبِير", pos: "adj", meaning: "big, great, old", forms: "كَبِيرَة (f.) · كِبَار (pl.) · أَكْبَر (comp.)" },
  "صغير": { tashkeel: "صَغِير", pos: "adj", meaning: "small, young", forms: "صَغِيرَة (f.) · صِغَار (pl.) · أَصْغَر (comp.)" },
  "جديد": { tashkeel: "جَدِيد", pos: "adj", meaning: "new", forms: "جَدِيدَة (f.) · جُدُد (pl.)" },
  "قديم": { tashkeel: "قَدِيم", pos: "adj", meaning: "old, ancient", forms: "قَدِيمَة (f.) · قُدَمَاء (pl.)" },
  "جميل": { tashkeel: "جَمِيل", pos: "adj", meaning: "beautiful", forms: "جَمِيلَة (f.) · جِمَال (pl.)" },
  "طويل": { tashkeel: "طَوِيل", pos: "adj", meaning: "long, tall", forms: "طَوِيلَة (f.) · طِوَال (pl.) · أَطْوَل (comp.)" },
  "قصير": { tashkeel: "قَصِير", pos: "adj", meaning: "short", forms: "قَصِيرَة (f.) · قِصَار (pl.) · أَقْصَر (comp.)" },
  "كريم": { tashkeel: "كَرِيم", pos: "adj", meaning: "noble, generous", forms: "كَرِيمَة (f.) · كِرَام (pl.)" },
  "عظيم": { tashkeel: "عَظِيم", pos: "adj", meaning: "great, mighty", forms: "عَظِيمَة (f.) · عِظَام (pl.) · أَعْظَم (comp.)" },
  "حكيم": { tashkeel: "حَكِيم", pos: "adj", meaning: "wise", forms: "حَكِيمَة (f.) · حُكَمَاء (pl.)" },
  "عليم": { tashkeel: "عَلِيم", pos: "adj", meaning: "all-knowing", forms: "عَلِيمَة (f.) · عُلَمَاء (pl.)" },
  "رحيم": { tashkeel: "رَحِيم", pos: "adj", meaning: "most merciful", forms: "رَحِيمَة (f.) · رُحَمَاء (pl.)" },
  "قوي": { tashkeel: "قَوِيّ", pos: "adj", meaning: "strong, powerful", forms: "قَوِيَّة (f.) · أَقْوِيَاء (pl.) · أَقْوَى (comp.)" },
  "ضعيف": { tashkeel: "ضَعِيف", pos: "adj", meaning: "weak", forms: "ضَعِيفَة (f.) · ضُعَفَاء / ضِعَاف (pl.) · أَضْعَف (comp.)" },
  "غني": { tashkeel: "غَنِيّ", pos: "adj", meaning: "rich, self-sufficient", forms: "غَنِيَّة (f.) · أَغْنِيَاء (pl.)" },
  "فقير": { tashkeel: "فَقِير", pos: "adj", meaning: "poor", forms: "فَقِيرَة (f.) · فُقَرَاء (pl.)" },
  "صالح": { tashkeel: "صَالِح", pos: "adj", meaning: "righteous, good", forms: "صَالِحَة (f.) · صَالِحُون (pl.)" },
  "مؤمن": { tashkeel: "مُؤْمِن", pos: "adj", meaning: "believing, faithful", forms: "مُؤْمِنَة (f.) · مُؤْمِنُون (pl.)" },
  "كافر": { tashkeel: "كَافِر", pos: "adj", meaning: "disbelieving, ungrateful", forms: "كَافِرَة (f.) · كُفَّار / كَافِرُون (pl.)" },
  "ظالم": { tashkeel: "ظَالِم", pos: "adj", meaning: "unjust, oppressive", forms: "ظَالِمَة (f.) · ظَالِمُون (pl.)" },
  "صادق": { tashkeel: "صَادِق", pos: "adj", meaning: "truthful", forms: "صَادِقَة (f.) · صَادِقُون (pl.) · أَصْدَق (comp.)" },
  "حسن": { tashkeel: "حَسَن", pos: "adj", meaning: "good, beautiful", forms: "حَسَنَة (f.) · حِسَان (pl.) · أَحْسَن (comp.)" },
  "سيئ": { tashkeel: "سَيِّئ", pos: "adj", meaning: "bad, evil", forms: "سَيِّئَة (f.) · أَسْوَأ (comp.)" },
  "أبيض": { tashkeel: "أَبْيَض", pos: "adj", meaning: "white", forms: "بَيْضَاء (f.) · بِيض (pl.)" },
  "أسود": { tashkeel: "أَسْوَد", pos: "adj", meaning: "black", forms: "سَوْدَاء (f.) · سُود (pl.)" },
  "أحمر": { tashkeel: "أَحْمَر", pos: "adj", meaning: "red", forms: "حَمْرَاء (f.) · حُمْر (pl.)" },
  "أخضر": { tashkeel: "أَخْضَر", pos: "adj", meaning: "green", forms: "خَضْرَاء (f.) · خُضْر (pl.)" },
  "مبين": { tashkeel: "مُبِين", pos: "adj", meaning: "clear, evident", forms: "مُبِينَة (f.) · مُبِينُون (pl.)" },
  "شديد": { tashkeel: "شَدِيد", pos: "adj", meaning: "severe, intense", forms: "شَدِيدَة (f.) · شِدَاد (pl.) · أَشَدّ (comp.)" },
  "قليل": { tashkeel: "قَلِيل", pos: "adj", meaning: "few, little", forms: "قَلِيلَة (f.) · أَقَلّ (comp.)" },
  "كثير": { tashkeel: "كَثِير", pos: "adj", meaning: "many, much, abundant", forms: "كَثِيرَة (f.) · أَكْثَر (comp.)" },
};

function lookupLemma(lemma) {
  // Direct exact match first
  if (enrichment[lemma]) return enrichment[lemma];
  // Try trimmed
  const trimmed = lemma.trim();
  if (enrichment[trimmed]) return enrichment[trimmed];
  // Try matching against each key character by character
  for (const [key, val] of Object.entries(enrichment)) {
    if (key.trim() === trimmed) return val;
  }
  return null;
}

function buildBack(info) {
  if (!info) return "(data not available)";
  if (info.pos === "noun") {
    return `[Noun] Gender: ${info.gender}\nMeaning: ${info.meaning}\nPlural: ${info.plural}`;
  }
  if (info.pos === "adj") {
    return `[Adjective] Meaning: ${info.meaning}\nForms: ${info.forms || "—"}`;
  }
  if (info.pos === "verb") {
    let s = `[Verb] Meaning: ${info.meaning}\nPast: ${info.past}  |  Present: ${info.present}\nMasdar: ${info.masdar} (${info.masdarEn})`;
    if (info.prep) s += `\nPreposition: ${info.prep}`;
    return s;
  }
  return info.meaning || "";
}

function buildBackHtml(info) {
  if (!info) return "<i>(data not available)</i>";
  if (info.pos === "noun") {
    return `<b>Noun</b> · ${info.gender}<br><b>Meaning:</b> ${info.meaning}<br><b>Plural:</b> ${info.plural}`;
  }
  if (info.pos === "adj") {
    return `<b>Adjective</b><br><b>Meaning:</b> ${info.meaning}<br><b>Forms:</b> ${info.forms || "—"}`;
  }
  if (info.pos === "verb") {
    let s = `<b>Verb</b><br><b>Meaning:</b> ${info.meaning}<br><b>Past:</b> ${info.past} · <b>Present:</b> ${info.present}<br><b>Masdar:</b> ${info.masdar} <i>(${info.masdarEn})</i>`;
    if (info.prep) s += `<br><b>Prep:</b> ${info.prep}`;
    return s;
  }
  return info.meaning || "";
}

export default function App() {
  const [data, setData] = useState(null);
  const [error, setError] = useState(null);
  const [headers, setHeaders] = useState([]);
  const [tab, setTab] = useState("preview");

  const handleFile = (e) => {
    const file = e.target.files?.[0];
    if (!file) return;
    const reader = new FileReader();
    reader.onload = (evt) => {
      try {
        const raw = new Uint8Array(evt.target.result);
        const wb = XLSX.read(raw, { type: "array" });
        const ws = wb.Sheets[wb.SheetNames[0]];
        const json = XLSX.utils.sheet_to_json(ws, { defval: "" });
        const hdrs = json.length > 0 ? Object.keys(json[0]) : [];
        setHeaders(hdrs);
        setData(json);
        setError(null);
      } catch (err) {
        setError(err.message);
      }
    };
    reader.onerror = () => setError("Failed to read file");
    reader.readAsArrayBuffer(file);
  };

  const lemmaCol = headers.length > 1 ? headers[1] : null;
  const lemmas = data && lemmaCol
    ? [...new Set(data.map(r => String(r[lemmaCol]).trim()).filter(Boolean))]
    : [];

  const cards = lemmas.map(l => {
    const info = lookupLemma(l);
    return {
      lemma: l,
      front: info ? info.tashkeel : l,
      back: buildBack(info),
      backHtml: buildBackHtml(info),
      info,
      matched: !!info,
    };
  });

  const matched = cards.filter(c => c.matched).length;
  const unmatched = cards.filter(c => !c.matched).length;

  const ankiTsv = cards.filter(c => c.matched).map(c => `${c.front}\t${c.back.replace(/\n/g, "<br>")}`).join("\n");
  const quizletTsv = cards.filter(c => c.matched).map(c => `${c.front}\t${c.back.replace(/\n/g, " | ")}`).join("\n");

  const downloadFile = useCallback((content, filename, type) => {
    const bom = "\uFEFF";
    const blob = new Blob([bom + content], { type: type + ";charset=utf-8" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = filename;
    a.click();
    URL.revokeObjectURL(url);
  }, []);

  const tabStyle = (t) => ({
    padding: "10px 24px", border: "none", borderBottom: tab === t ? "3px solid #6366f1" : "3px solid transparent",
    background: "transparent", cursor: "pointer", fontWeight: 600, fontSize: 15,
    color: tab === t ? "#6366f1" : "#64748b",
  });

  return (
    <div style={{ fontFamily: "system-ui, sans-serif", minHeight: "100vh", background: "#f8fafc" }}>
      <style>{`@import url('https://fonts.googleapis.com/css2?family=Amiri&display=swap');`}</style>

      <div style={{ background: "#fff", borderBottom: "1px solid #e2e8f0", padding: "20px 20px 0" }}>
        <h1 style={{ fontSize: 22, margin: "0 0 4px", color: "#1e293b" }}>Arabic Flashcard Generator</h1>

        {!data && (
          <div style={{ padding: "24px 0 20px" }}>
            <p style={{ color: "#64748b", fontSize: 14, margin: "0 0 12px" }}>
              Upload your Excel file (.xlsx) to generate Anki and Quizlet flashcards.
            </p>
            <label style={{
              display: "inline-block", padding: "12px 28px", borderRadius: 10, cursor: "pointer",
              background: "#6366f1", color: "#fff", fontSize: 15, fontWeight: 600
            }}>
              Choose Excel File
              <input type="file" accept=".xlsx,.xls" onChange={handleFile} style={{ display: "none" }} />
            </label>
          </div>
        )}

        {error && <p style={{ color: "#dc2626", fontSize: 14, padding: "8px 0" }}>Error: {error}</p>}

        {data && (
          <>
            <p style={{ color: "#64748b", fontSize: 14, margin: "0 0 4px" }}>
              {lemmas.length} unique lemmas · {matched} enriched · {unmatched} unmatched
              {lemmaCol && <span style={{ color: "#94a3b8" }}> · Column: "{lemmaCol}"</span>}
            </p>
            <p style={{ color: "#94a3b8", fontSize: 12, margin: "0 0 12px" }}>
              <label style={{ cursor: "pointer", textDecoration: "underline" }}>
                Load a different file
                <input type="file" accept=".xlsx,.xls" onChange={handleFile} style={{ display: "none" }} />
              </label>
            </p>
            <div style={{ display: "flex", gap: 0, flexWrap: "wrap" }}>
              <button style={tabStyle("preview")} onClick={() => setTab("preview")}>Preview ({matched})</button>
              <button style={tabStyle("anki")} onClick={() => setTab("anki")}>Anki Export</button>
              <button style={tabStyle("quizlet")} onClick={() => setTab("quizlet")}>Quizlet Export</button>
              {unmatched > 0 && <button style={tabStyle("unmatched")} onClick={() => setTab("unmatched")}>Unmatched ({unmatched})</button>}
              <button style={tabStyle("debug")} onClick={() => setTab("debug")}>Debug</button>
            </div>
          </>
        )}
      </div>

      {data && (
        <div style={{ padding: 20, maxWidth: 900, margin: "0 auto" }}>
          {tab === "preview" && (
            <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fill, minmax(280px, 1fr))", gap: 16 }}>
              {cards.filter(c => c.matched).map((c, i) => (
                <div key={i} style={{
                  background: "#fff", borderRadius: 14, padding: 20, boxShadow: "0 2px 12px rgba(0,0,0,0.06)",
                  borderLeft: "4px solid #34d399"
                }}>
                  <div style={{ fontSize: 32, fontFamily: "'Amiri', serif", textAlign: "center", marginBottom: 8, color: "#1e293b", lineHeight: 1.5 }}>{c.front}</div>
                  <div style={{ fontSize: 13, color: "#475569", lineHeight: 1.7 }} dangerouslySetInnerHTML={{ __html: c.backHtml }} />
                </div>
              ))}
              {matched === 0 && (
                <div style={{ gridColumn: "1/-1", textAlign: "center", padding: 40, color: "#94a3b8" }}>
                  No matches found. Check the Debug tab to compare file lemmas vs dictionary keys.
                </div>
              )}
            </div>
          )}

          {tab === "unmatched" && (
            <div>
              <p style={{ color: "#64748b", fontSize: 14, marginBottom: 16 }}>
                These {unmatched} lemmas were not matched. Copy them to me and I can add them.
              </p>
              <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fill, minmax(180px, 1fr))", gap: 8 }}>
                {cards.filter(c => !c.matched).map((c, i) => (
                  <div key={i} style={{
                    background: "#fff", borderRadius: 10, padding: "12px 16px", boxShadow: "0 1px 6px rgba(0,0,0,0.05)",
                    borderLeft: "4px solid #f59e0b", fontSize: 20, fontFamily: "'Amiri', serif", textAlign: "center", color: "#1e293b"
                  }}>
                    {c.lemma}
                  </div>
                ))}
              </div>
            </div>
          )}

          {tab === "debug" && (
            <div>
              <p style={{ color: "#64748b", fontSize: 14, marginBottom: 12 }}>
                Comparing raw lemma strings from your file against dictionary keys.
              </p>
              <div style={{ overflow: "auto", border: "1px solid #e2e8f0", borderRadius: 8 }}>
                <table style={{ borderCollapse: "collapse", fontSize: 13, width: "100%" }}>
                  <thead>
                    <tr style={{ background: "#f8f8f8" }}>
                      <th style={{ padding: 8, textAlign: "left", borderBottom: "2px solid #ddd" }}>#</th>
                      <th style={{ padding: 8, textAlign: "right", borderBottom: "2px solid #ddd", fontSize: 16 }}>Lemma from file</th>
                      <th style={{ padding: 8, textAlign: "left", borderBottom: "2px solid #ddd" }}>Length</th>
                      <th style={{ padding: 8, textAlign: "left", borderBottom: "2px solid #ddd" }}>Codepoints</th>
                      <th style={{ padding: 8, textAlign: "left", borderBottom: "2px solid #ddd" }}>Match?</th>
                    </tr>
                  </thead>
                  <tbody>
                    {lemmas.map((l, i) => {
                      const info = lookupLemma(l);
                      return (
                        <tr key={i} style={{ borderBottom: "1px solid #eee", background: info ? "#f0fdf4" : "#fefce8" }}>
                          <td style={{ padding: 6 }}>{i + 1}</td>
                          <td style={{ padding: 6, textAlign: "right", fontSize: 18, fontFamily: "'Amiri', serif" }}>{l}</td>
                          <td style={{ padding: 6 }}>{l.length}</td>
                          <td style={{ padding: 6, fontSize: 10, fontFamily: "monospace", maxWidth: 300, wordBreak: "break-all" }}>
                            {[...l].map(c => `U+${c.codePointAt(0).toString(16).toUpperCase().padStart(4,'0')}`).join(' ')}
                          </td>
                          <td style={{ padding: 6, fontWeight: 600, color: info ? "#16a34a" : "#d97706" }}>
                            {info ? "✓ " + info.meaning.substring(0, 30) : "✗ No match"}
                          </td>
                        </tr>
                      );
                    })}
                  </tbody>
                </table>
              </div>

              <h4 style={{ marginTop: 20 }}>Dictionary keys and their codepoints:</h4>
              <div style={{ overflow: "auto", border: "1px solid #e2e8f0", borderRadius: 8, maxHeight: 400 }}>
                <table style={{ borderCollapse: "collapse", fontSize: 12, width: "100%" }}>
                  <thead>
                    <tr style={{ background: "#f8f8f8" }}>
                      <th style={{ padding: 6, textAlign: "right", borderBottom: "2px solid #ddd" }}>Key</th>
                      <th style={{ padding: 6, textAlign: "left", borderBottom: "2px solid #ddd" }}>Length</th>
                      <th style={{ padding: 6, textAlign: "left", borderBottom: "2px solid #ddd" }}>Codepoints</th>
                      <th style={{ padding: 6, textAlign: "left", borderBottom: "2px solid #ddd" }}>Meaning</th>
                    </tr>
                  </thead>
                  <tbody>
                    {Object.entries(enrichment).map(([k, v], i) => (
                      <tr key={i} style={{ borderBottom: "1px solid #eee" }}>
                        <td style={{ padding: 4, textAlign: "right", fontSize: 16, fontFamily: "'Amiri', serif" }}>{k}</td>
                        <td style={{ padding: 4 }}>{k.length}</td>
                        <td style={{ padding: 4, fontSize: 10, fontFamily: "monospace", maxWidth: 300, wordBreak: "break-all" }}>
                          {[...k].map(c => `U+${c.codePointAt(0).toString(16).toUpperCase().padStart(4,'0')}`).join(' ')}
                        </td>
                        <td style={{ padding: 4, fontSize: 11 }}>{v.meaning.substring(0, 40)}</td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </div>
          )}

          {tab === "anki" && (
            <div>
              <p style={{ color: "#475569", fontSize: 14, marginBottom: 12 }}>
                Tab-separated for Anki. {matched} cards.
              </p>
              <button onClick={() => downloadFile(ankiTsv, "arabic_anki_cards.txt", "text/plain")} style={{
                padding: "12px 28px", borderRadius: 10, border: "none", cursor: "pointer",
                background: "#6366f1", color: "#fff", fontSize: 15, fontWeight: 600, marginBottom: 20
              }}>Download Anki File (.txt)</button>
              <div style={{ background: "#1e293b", borderRadius: 10, padding: 16, maxHeight: 500, overflow: "auto" }}>
                <pre style={{ color: "#e2e8f0", fontSize: 12, whiteSpace: "pre-wrap", margin: 0 }}>{ankiTsv || "(no matched cards)"}</pre>
              </div>
              <p style={{ color: "#94a3b8", fontSize: 12, marginTop: 12 }}>
                Import: File → Import → Tab separator → check "Allow HTML in fields"
              </p>
            </div>
          )}

          {tab === "quizlet" && (
            <div>
              <p style={{ color: "#475569", fontSize: 14, marginBottom: 12 }}>
                Tab-separated for Quizlet. {matched} cards.
              </p>
              <button onClick={() => downloadFile(quizletTsv, "arabic_quizlet_cards.txt", "text/plain")} style={{
                padding: "12px 28px", borderRadius: 10, border: "none", cursor: "pointer",
                background: "#8b5cf6", color: "#fff", fontSize: 15, fontWeight: 600, marginBottom: 20
              }}>Download Quizlet File (.txt)</button>
              <div style={{ background: "#1e293b", borderRadius: 10, padding: 16, maxHeight: 500, overflow: "auto" }}>
                <pre style={{ color: "#e2e8f0", fontSize: 12, whiteSpace: "pre-wrap", margin: 0 }}>{quizletTsv || "(no matched cards)"}</pre>
              </div>
              <p style={{ color: "#94a3b8", fontSize: 12, marginTop: 12 }}>
                Import: Create set → Import → Tab / New line separators
              </p>
            </div>
          )}
        </div>
      )}
    </div>
  );
}