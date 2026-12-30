"""Localized release summaries used by update manifests."""

RELEASE_SUMMARIES = {
    "3.10.4": {
        "uk": "Додано обов’язковий підпис Ed25519 для маніфестів автооновлень",
        "en": "Added mandatory Ed25519 signatures for automatic-update manifests",
    },
    "3.10.3": {
        "uk": "Додано Apache-2.0 ліцензію проєкту та повідомлення про ліцензії розв’язувачів",
        "en": "Added the Apache-2.0 project license and solver license notices",
    },
    "3.10.2": {
        "uk": "Автооновлення через GitHub Releases із перевіркою SHA-256; приватні шляхи вилучено з налаштувань за замовчуванням",
        "en": "Automatic updates via GitHub Releases with SHA-256 verification; private paths removed from default settings",
    },
    "3.10.1": {
        "uk": "Джерело автооновлень тепер налаштовується через settings.json; порожній шлях вимикає оновлення",
        "en": "The auto-update source is now configured in settings.json; an empty path disables updates",
    },
    "3.10.0": {
        "uk": "Ліміт кліше конгреву («К-сть кліше конгреву») і перемикач «Закуповувати додаткові кліше конгреву»; колонки «Докупити кліше конгреву»",
        "en": "Embossing die limit (Embossing die positions) and the Allow purchase of additional embossing dies switch; Embossing dies to purchase columns",
        "de": "Grenze für Prägeklischees (Prägeklischee-Positionen) und Schalter „Kauf zusätzlicher Prägeklischees zulassen“; Spalten „Prägeklischees nachkaufen“",
        "zh": "凸压模版数量限制（凸压模版位置数）及“购买额外凸压模版”开关；“需追加购买的凸压模版”列",
        "zh-Hant": "凸壓模版數量限制（凸壓模版位置數）及「購買額外凸壓模版」開關；「需追加購買的凸壓模版」欄",
    },
    "3.9.8": {
        "uk": "Повні переклади fil, vi",
        "en": "Full translations for fil, vi",
        "de": "Vollständige Übersetzungen für fil, vi",
        "zh": "菲律宾语、越南语的完整翻译",
        "zh-Hant": "菲律賓語、越南語的完整翻譯",
    },
    "3.9.7": {
        "uk": "Повні переклади ko, id, ms",
        "en": "Full translations for ko, id, ms",
        "de": "Vollständige Übersetzungen für ko, id, ms",
        "zh": "韩语、印度尼西亚语、马来语的完整翻译",
        "zh-Hant": "韓語、印尼語、馬來語的完整翻譯",
    },
    "3.9.6": {
        "uk": "Повні переклади mr, bn, te, ta, th; PDF-схеми власною мовою (hi, mr, bn, te, ta, th — шейпінг HarfBuzz; ur — шрифт Naskh); російські слова прибрано",
        "en": "Full translations for mr, bn, te, ta, th; PDF schemes in their own language (hi, mr, bn, te, ta, th via HarfBuzz shaping; ur with a Naskh font); Russian keywords removed",
        "de": "Vollständige Übersetzungen für mr, bn, te, ta, th; PDF-Schemata in der eigenen Sprache (HarfBuzz-Shaping bzw. Naskh-Schrift für ur); russische Schlüsselwörter entfernt",
        "zh": "马拉地语、孟加拉语、泰卢固语、泰米尔语、泰语的完整翻译；PDF 图纸使用本语言（HarfBuzz 字形整形；乌尔都语使用 Naskh 字体）；移除俄语关键词",
        "zh-Hant": "馬拉地語、孟加拉語、泰盧固語、坦米爾語、泰語的完整翻譯；PDF 圖紙使用本語言（HarfBuzz 字形整形；烏爾都語使用 Naskh 字型）；移除俄語關鍵字",
    },
    "3.9.5": {
        "uk": "Повні переклади sw, pcm, he, fa, ur; Babel зафіксовано <2.18",
        "en": "Full translations for sw, pcm, he, fa, ur; Babel pinned below 2.18",
        "de": "Vollständige Übersetzungen für sw, pcm, he, fa, ur; Babel unter 2.18 festgelegt",
        "zh": "斯瓦希里语、尼日利亚皮钦语、希伯来语、波斯语、乌尔都语的完整翻译；Babel 版本固定为低于 2.18",
        "zh-Hant": "斯瓦希里語、奈及利亞皮欽語、希伯來語、波斯語、烏爾都語的完整翻譯；Babel 版本固定為低於 2.18",
    },
    "3.9.4": {
        "uk": "Повні переклади bg, el, sv, da, nb, fi, tr",
        "en": "Full translations for bg, el, sv, da, nb, fi, tr",
        "de": "Vollständige Übersetzungen für bg, el, sv, da, nb, fi, tr",
        "zh": "保加利亚语、希腊语、瑞典语、丹麦语、挪威语、芬兰语、土耳其语的完整翻译",
        "zh-Hant": "保加利亞語、希臘語、瑞典語、丹麥語、挪威語、芬蘭語、土耳其語的完整翻譯",
    },
    "3.9.3": {
        "uk": "Повні переклади it, nl, sk, ro; мову ru прибрано",
        "en": "Full translations for it, nl, sk, ro; the ru language removed",
        "de": "Vollständige Übersetzungen für it, nl, sk, ro; Sprache ru entfernt",
        "zh": "意大利语、荷兰语、斯洛伐克语、罗马尼亚语的完整翻译；已移除俄语",
        "zh-Hant": "義大利語、荷蘭語、斯洛伐克語、羅馬尼亞語的完整翻譯；已移除俄語",
    },
    "3.9.2": {
        "uk": "Службові тексти Excel і повідомлення для pl, ja, hi, ar, hu, fr, cs, es, pt",
        "en": "Excel service texts and messages for pl, ja, hi, ar, hu, fr, cs, es, pt",
        "de": "Excel-Servicetexte und Meldungen für pl, ja, hi, ar, hu, fr, cs, es, pt",
        "zh": "波兰语、日语、印地语、阿拉伯语、匈牙利语、法语、捷克语、西班牙语、葡萄牙语的Excel服务文本和消息",
        "zh-Hant": "波蘭語、日語、印地語、阿拉伯語、匈牙利語、法語、捷克語、西班牙語、葡萄牙語的Excel服務文字和訊息",
    },
    "3.9.1": {
        "uk": "Довгі тексти й підказки для pl, ja, hi, ar, hu, fr, cs, es, pt",
        "en": "Long texts and tooltips for pl, ja, hi, ar, hu, fr, cs, es, pt",
        "de": "Lange Texte und Tooltips für pl, ja, hi, ar, hu, fr, cs, es, pt",
        "zh": "波兰语、日语、印地语、阿拉伯语、匈牙利语、法语、捷克语、西班牙语、葡萄牙语的长文本和提示",
        "zh-Hant": "波蘭語、日語、印地語、阿拉伯語、匈牙利語、法語、捷克語、西班牙語、葡萄牙語的長文字和提示",
    },
    "3.9.0": {
        "uk": "43 мови інтерфейсу, результатів і PDF (RTL, CJK), успадкування мовних пакетів",
        "en": "43 interface, result and PDF languages (RTL, CJK), locale package inheritance",
        "de": "43 Sprachen für Oberfläche, Ergebnisse und PDF (RTL, CJK), Vererbung von Sprachpaketen",
        "zh": "43种界面、结果和PDF语言（RTL、CJK），语言包继承",
        "zh-Hant": "43種介面、結果和PDF語言（RTL、CJK），語言包繼承",
    },
    "3.8.1": {
        "uk": "Китайський PDF, однорідний переклад інтерфейсу і результатів",
        "en": "Chinese PDF, consistent translation of the interface and results",
        "de": "Chinesisches PDF, einheitliche Übersetzung von Oberfläche und Ergebnissen",
        "zh": "中文PDF，界面与结果的统一翻译",
    },
    "3.8.0": {
        "uk": "Мультимовність, PDF і автооновлення",
        "en": "Localization, PDF, and automatic updates",
    },
}


def release_summary(version, locale="uk"):
    """Короткий опис релізу; v3.9.0: для мови без власного опису — англійський (мов багато, опис пишеться вручну)."""
    release = RELEASE_SUMMARIES.get(str(version), {})
    return release.get(locale) or release.get(str(locale).split("-")[0]) or release.get("en", "")
