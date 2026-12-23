# Validare pe calculator curat — PatruFoi `0.6.2`

> Măsurat pe versiunea 0.6.2; verificarea nu a fost încă refăcută pe versiunile mai noi.

## 1. Mediu testat (`ia32` — ținta minimă)
- **Mașină virtuală**: Hyper-V Generation 1 (`PatruFoi-W10-ia32`)
- **Sistem de operare**: Windows 10 (32-bit / `ia32`), instalare curată din `Windows.iso`, fără `Microsoft Visual C++ Redistributable`
- **Hardware virtual**: `2048 MB` RAM fix (`DynamicMemoryEnabled = false`), `2 vCPU`
- **Rețea**: deconectată (adaptor de rețea eliminat)
- **Kit testat**: `PatruFoi-0.6.2-ia32-instalare.exe` (98,8 MB)

## 2. Rezultate verificate manual (2026-11-28)
| Verificare | Rezultat | Observații |
| --- | --- | --- |
| Instalare fără drepturi de admin | **Trecut** | — |
| Motor Rust fără `VCRUNTIME140.dll` | **Trecut** | Rotire PDF și salvare/redeschidere `.xlsx` fără eroare DLL |
| Scriitor (`.docx` + `Ortografie: RO` offline + auto-save) | **Trecut** | Ortografia RO subliniază erorile după focus/tastare, fără rețea |
| PDF (export din Scriitor, deschidere, rotire pagină) | **Trecut** | — |
| Tabel (`.xlsx` cu `=SUM(A1:A2)`, salvare și redeschidere) | **Trecut** | — |
| Responsivitate pe 2 GB RAM | **Normală** | Pornire și tranziții normale, fără blocaje (timpi exacti în ms/MB nemăsurați) |

## 3. De completat opțional
- Testare dedicată pe VM `x64` (4 GB RAM) pentru `PatruFoi-0.6.2-x64-instalare.exe`.
- Fixture-uri reale anonimizate de la profesori în `tests/fixtures/real/`.
