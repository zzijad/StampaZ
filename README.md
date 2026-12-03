# StampaZ

Štampa setove dokumenata (Istraživanje, Narudžbenica, Zapisnik) **redom**, bez ručnog traženja po folderu.

- Izaberi folder (pretražuju se i podfolderi, npr. `0_Istrazivanja`, `1_Zapisnici`, `2_Narudzbenice`).
- Upiši set: `73`, opseg `73-80` ili listu `73, 75, 90-95`. ◀ ▶ (ili strelice gore/dole) prelaze na prethodni/sledeći set, Enter štampa.
- Redosled u okviru seta se podešava strelicama ▲ ▼.
- Fajlovi se prepoznaju po nazivu: `Istrazivanje_073_...docx`, `Narudzbenica_073_...docx`, `Zapisnik_073_...docx`.

Štampa ide preko Microsoft Word-a: svaki dokument se šalje tek kada je prethodni potpuno prosleđen štampaču,
pa izlaze tačno redom. Izabrani štampač važi samo za StampaZ i ne menja podrazumevani štampač u Windows-u.

Zahtevi: Windows 10/11, Microsoft Word.
