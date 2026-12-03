# StampaZ

Šalje više dokumenata na štampač **tačno redom** – Word, Excel, PDF i slike.

## Red za štampu
- **+ Fajlovi / + Folder**, ili prevuci fajlove i foldere iz Explorer-a u listu.
- **Pošalji u**: *Liste ▾ → Dodaj StampaZ u meni „Pošalji u“*; posle toga u Explorer-u
  desni klik na fajlove → *Pošalji u → StampaZ* (dodaje se i u već otvoren prozor).
- Redosled: ▲ ▼ (ili Ctrl+↑/↓), *Sortiraj* po nazivu, *Ukloni* (Delete), *Očisti*.
- **Liste**: sačuvaj red kao listu (.txt) i učitaj je kasnije za ponovnu štampu.

## Iz foldera: pretraga po nazivu
Upiši jednu ili više reči (npr. `Zmaga`, `Telekom 298`, `Zapisnik -Winsoft`) – program **izlista sve fajlove**
iz foldera čiji naziv sadrži sve reči. Mala/velika slova, kvačice i ćirilica nisu bitni; reč sa `-` isključuje,
`"fraza u navodnicima"` traži tačan niz. Štikliraj šta ti treba → **Štampaj označene** (Enter) ili **Dodaj u red**.
Pretraga se može kombinovati sa setovima (npr. setovi `100-200` + `Zmaga`).

## Setovi po broju u nazivu
Izaberi folder; fajlovi se grupišu po **prvom broju u nazivu**, a tekst ispred broja je *vrsta*:

| Fajl | Vrsta | Set |
|---|---|---|
| `Istrazivanje_073_MTC.docx` | Istrazivanje | 73 |
| `Zapisnik_073_MTC.docx` | Zapisnik | 73 |
| `Ucenik 12 - Petar.pdf` | Ucenik | 12 |

Upiši `73`, `73-80` ili `73, 75, 90-95` → **Enter** štampa (◀ ▶ ili ↑/↓ za sledeći/prethodni set).
Redosled vrsta u setu se podešava ▲ ▼, a štikliranjem biraš koje se vrste štampaju.

## Štampa
- **Word** (doc, docx, rtf, odt, txt) i **Excel** (xls, xlsx, csv, ods) preko Microsoft Office-a.
- **PDF** i **slike** (jpg, png, bmp, gif, tif) štampa sam program, bez Adobe Reader-a
  (uklapa stranu u papir, položene strane rotira).
- Svaki dokument se šalje tek kada je prethodni u celosti predat štampaču → izlaze redom.
- **Kopije**: *složeno* = ceo red pa ponovo (1,2,3, 1,2,3); bez toga = 1,1, 2,2, 3,3.
- Izabrani štampač važi samo za StampaZ; podrazumevani štampač u Windows-u se ne menja.

Zahtevi: Windows 10/11; za Word/Excel fajlove Microsoft Office.
