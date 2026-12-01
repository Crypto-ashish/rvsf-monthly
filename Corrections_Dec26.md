# Master Data correction – 01-Dec-2026

Source: `RVSF_01-Apr-2026_to_30-Nov-2026_nostate (3).csv` (portal cumulative Apr–Nov'26).
Missing month rows were filled as: portal Apr–Nov total − sum of the other months in Master Data. CD, Signed CD, CVS, Signed CVS, Govt and Defence are exact; Applications/Approved are set to the approved residual and Pending to 0 (pending is a snapshot and can't be split by month).

New rows are appended at rows 2786–2803; row 1600 (Dosnextgen, Jun'26) was blank and is now filled.

| Row | Month | State | RVSF | CD | Signed CD | CVS | Signed CVS | Govt | Defence |
|---|---|---|---|---|---|---|---|---|---|
| 2786 | May'26 | Andhra Pradesh | Duggis Vehicle Scrapping (P) Ltd | 5 | 10 | 2 | 0 | 16 | 1 |
| 2787 | May'26 | Andhra Pradesh | Hindustan Recycling Hub | 31 | 31 | 13 | 12 | 19 | 1557 |
| 2788 | May'26 | Andhra Pradesh | Antikythera Dynamics Pvt Ltd | 0 | 0 | 0 | 0 | 0 | 0 |
| 2789 | May'26 | Andhra Pradesh | B-ARC INDIA INFRA PRIVATE LIMITED | 0 | 0 | 0 | 0 | 0 | 0 |
| 2790 | May'26 | Andhra Pradesh | CYRYBRAL SOFT TECH PRIVATE LIMITED | 0 | 0 | 0 | 0 | 0 | 0 |
| 2791 | Jul'26 | Bihar | SRI NEELAYUM PRECOATED STEEL | 85 | 85 | 51 | 51 | 15 | 6 |
| 2792 | Jul'26 | Bihar | S K ENTERPRISES | 21 | 20 | 13 | 2 | 5 | 8 |
| 2793 | Jul'26 | Bihar | B.K Construction & Co | 0 | 0 | 0 | 0 | 0 | 0 |
| 2794 | Jul'26 | Bihar | DHIRAJ KUMAR SINGH | 0 | 0 | 0 | 0 | 0 | 0 |
| 2795 | Jul'26 | Bihar | FROLIC INFRAPROJECTS PRIVATE LIMITED | 0 | 0 | 0 | 0 | 0 | 0 |
| 2796 | Jul'26 | Bihar | KALAHANU BOTHRA MANUFACTURES PRIVATE LIMITED | 3 | 2 | 0 | 0 | 0 | 0 |
| 2797 | Jul'26 | Bihar | KNOVEL VENTURES PVT LTD | 0 | 0 | 0 | 0 | 0 | 0 |
| 2798 | Jun'26 | Karnataka | Mahindra MSTC Recycling Pvt Ltd | 390 | 392 | 77 | 146 | 14 | 0 |
| 2799 | Jun'26 | Karnataka | SUHAS AUTOMOTIVE PRIVATE LIMITED | 8 | 3 | 24 | 70 | 141 | 0 |
| 2800 | Jun'26 | Karnataka | TVS MOTOR COMPANY LIMITED | 57 | 57 | 21 | 21 | 0 | 0 |
| 2801 | May'26 | Tamil Nadu | MAHINDRA MSTC RECYCLING PRIVATE LIMITED | 95 | 112 | 59 | 27 | 8 | 2 |
| 2802 | May'26 | Tamil Nadu | NST HITECH RECYCLING PVT LTD | 0 | 0 | 0 | 0 | 0 | 0 |
| 2803 | May'26 | Tamil Nadu | SS TRADERS RVSF FACILITY | 0 | 0 | 0 | 0 | 0 | 0 |
| 1600 | Jun'26 | Uttar Pradesh | DOSNEXTGEN INDIA PRIVATE LIMITED | 90 | 90 | 191 | 2 | 0 | 0 |

**Result:** FY 26-27 Apr–Nov CD 232,676 → 233,461 (portal 233,458). Remaining +3 = one CD each at RAG Engines, Selladale Synergies and Seven Star Auto Scraping that the portal no longer counts (cancelled after the month was exported).
