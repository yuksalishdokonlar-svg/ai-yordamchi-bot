def build_creative_tech_guidance(user_text: str) -> str:
    t = (user_text or "").lower()

    is_dev = any(
        k in t
        for k in (
            "kod",
            "dastur",
            "python",
            "payton",
            "javascript",
            "js",
            "html",
            "css",
            "sql",
            "api",
            "webhook",
            "xato",
            "bug",
            "server",
            "render",
            "git",
            "bot",
        )
    )
    is_ai = any(
        k in t
        for k in (
            "ai",
            "sun'iy intellekt",
            "suniy intellekt",
            "prompt",
            "promt",
            "agent",
            "workflow",
            "avtomatlashtir",
            "gemini",
            "llm",
        )
    )
    is_mkt = any(
        k in t
        for k in (
            "marketing",
            "kontent",
            "reklama",
            "savdo",
            "sotuv",
            "auditoriya",
            "post",
            "reels",
            "shorts",
            "kanal",
            "brend",
            "offer",
            "konversiya",
            "smm",
            "target",
        )
    )

    sections: list[str] = []

    if is_dev:
        sections.append(
            "[Dasturlash va IT yondashuvi]\n"
            "- Muammo/vazifani kirish ma'lumotlari, kutilgan natija va cheklovlar bo'yicha ajrat;\n"
            "- Xavfsizlik (env kalitlar, validatsiya, SQL parametrlash), xatolarni ushlash va qayta urinish logikasini ko'zda tut;\n"
            "- Agar kod yoki fayl kerak bo'lsa, ishga tushirish buyrug'i (`pip install ...`, `python ...`) va test ssenariysini birga ber."
        )

    if is_ai:
        sections.append(
            "[AI va prompt/workflow yondashuvi]\n"
            "- Rol, vazifa, kontekst, chiqish formati va taqiq/qoidalarni aniq ajratib prompt tuz;\n"
            "- Murakkab vazifani bitta ulkan so'rov o'rniga ketma-ket bosqichlarga (tahlil -> loyiha -> tekshiruv -> yakuniy format) bo'l;\n"
            "- Natijani tekshirish mezonini (aniqlik, struktura, manba/formula) oldindan belgilab qo'y."
        )

    if is_mkt:
        sections.append(
            "[Marketing, kontent va savdo yondashuvi]\n"
            "- Avval maqsadli auditoriyaning og'riqli nuqtasi, ehtiyoji va qaror qabul qilish omilini aniqla;\n"
            "- Qisqa va aniq qiymat taklifi (OFFER), ishonch dalili (fakt/natija/namuna) va aniq chaqiruv (CTA) tuz;\n"
            "- Kontent-reja yoki reklama matnida kamida 2-3 xil yondashuv/variant va o'lchanadigan ko'rsatkich (CTR, lid, konversiya) ber."
        )

    if not sections:
        sections.append(
            "[Universal tahlil va ijro yondashuvi]\n"
            "- Vazifani maqsad, bosqichlar, kutiladigan natija va amaliy tavsiya ko'rinishida tuzilgan holda hal qil."
        )

    return "\n\n".join(sections)