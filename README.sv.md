# Resolve Whisper för DaVinci Resolve Studio

Markera ett avsnitt på tidslinjen och välj hur du vill dela upp texten. Du får ett redigerbart undertextspår och en SRT-fil. Ljudet stannar på datorn.

[**Lyssna på exemplet**](https://delarc0.github.io/resolve-whisper/sv/) · [Installera på Mac](README.md#mac-apple-silicon) · [Installera på Windows](README.md#windows-1011) · [English](README.md)

[![Stockholm i solnedgången med samma replik uppdelad i två respektive fyra undertexter](docs/timeline.png)](https://delarc0.github.io/resolve-whisper/sv/)

[**Jämför med Resolves inbyggda textning**](https://delarc0.github.io/resolve-whisper/compare.mp4) · [Hämta ljudet och båda SRT-filerna](examples/comparison/)

Efter fem sekunder börjar nästa person prata. Båda texterna dyker upp på samma bildruta. Lägg märke till var ”på” hamnar i ”Vi satt ute på balkongen”.

## Texta på svenska

1. Använd DaVinci Resolve **Studio** på en Mac med Apple Silicon eller en Windows-dator. Följ installationsanvisningarna ovan.
2. Välj **Preferences > System > General > External scripting using > Local**. Spara och starta om Resolve.
3. Öppna tidslinjen och markera början med **I** och slutet med **O**.
4. Öppna **Workspace > Scripts**. I vissa versioner finns skripten under **Edit**. Kör **LAB37 Check** första gången.
5. Välj **LAB37 Podcast** för längre fraser eller **LAB37 Reels** för ett till tre ord åt gången. Båda använder KB-Whisper. **LAB37 Auto** använder Whisper large-v3 och känner av språket.

Finns det redan undertexter på tidslinjen lämnar skriptet dem orörda. Högerklicka då på SRT-filen i **Media Pool** och välj **Insert Selected Subtitles to Timeline**.

När du väljer svenska jämför VoxRex orden med ljudet på din dator. Modellen hämtas en gång (356 MB). Om du uppdaterar utan internet kan programmet använda den tidigare modellen om den finns kvar på datorn. Annars används tiderna från Whisper. Välj ett ord i taget i Custom om du vill se när varje ord börjar. Sätt `"align_swedish": false` i `caption_config.json` för att hoppa över steget.

Kontrollera tajmningen före export. I [Reels-exemplet](https://delarc0.github.io/resolve-whisper/sv/?preset=reels) visas ”ANDRA PLANER” tillsammans i en sekund. Reels och Podcast kan flytta en textväxling upp till 80 ms för att ge tittaren mer lästid. Vid snabbt tal kan vissa texter fortfarande bli korta. Dra i kanterna på textklippet för att ändra tiden.

[Hämta Podcast som SRT](examples/podcast.srt) · [Hämta Reels som SRT](examples/reels.srt) · [Hämta filmen](https://delarc0.github.io/resolve-whisper/resolve-whisper.mp4)

## Test med 100 svenska inspelningar

På 1 030 referensord gjorde KB-Whisper 25 ordfel och Whisper large-v3 101. Testet gäller uppläst svenska på Apple Silicon. Det mäter ordval och stavning. Tajmningen ingår inte. [Så här gjordes testet](benchmarks/README.md).

Ljud och exempeltext kommer från [Klang Dialects](https://huggingface.co/datasets/KlangAI/klang-dialects) av Klang, 2026 ([CC BY 4.0](https://creativecommons.org/licenses/by/4.0/)).
