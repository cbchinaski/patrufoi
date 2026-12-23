# Licențe dicționare ortografice locale (`resources/dictionaries/`)

Fișierele `.bdic` din acest folder provin din depozitul oficial Chromium `chromium/deps/hunspell_dictionaries` și sunt distribuite ca fișiere externe de date, astfel încât corectura ortografică să funcționeze 100% offline.

---

## 1. Română — `ro-RO-3-0.bdic` (`README_ro_RO.txt`)

- **Sursă:** proiectul `rospell` (via `chromium/deps/hunspell_dictionaries`)
- **Licență:** tri-licență **GPL 2.0 / LGPL 2.1 / MPL 1.1** (utilizat în PatruFoi sub **MPL 1.1 / LGPL 2.1** ca fișier extern de date).

```text
The Romanian dictionary is taken from the rospell project:

Packaging:
  Lucian Constantin (rospell) <struct_bylighting at yahoo dot com>

Original Word List By:
  Lucian Constantin (rospell) <struct_bylighting at yahoo dot com>
  Sorin Sbarnea (http://www.i18n.ro)
  Alexandru Szasz (Mozilla and OpenOffice.org Romanian Translation Team)
  Ionut Paduraru (http://www.archeus.ro)
  Adrian Stoica (OpenOffice.org Romanian Translation Team) <adrian dot stoica at cuvinte dot ro>
  Nicu Buculei (OpenOffice.org Romanian Translation Team) <nicu at apsro dot com>
  Catalin Francu (http://dexonline.ro)
  Ionel Mugurel Ciobica (previous aspell releases) <tgakic at sg10 chem tue nl>
  Mihai Budiu (ispell dictionary) <mihaib at cs cmu edu>

Copyright Terms:

 GPL 2.0/LGPL 2.1/MPL 1.1 tri-license

 The contents of this software may be used under the terms of
 the GNU General Public License Version 2 or later (see COPYING.GPL), or
 the GNU Lesser General Public License Version 2.1 or later (the "LGPL",
 see COPYING.LGPL) or (excepting the LGPLed GNU gettext library in the
 intl/ directory) the Mozilla Public License Version 1.1 or later
 (the "MPL", see COPYING.MPL).

 Software distributed under these licenses is distributed on an "AS IS" basis,
 WITHOUT WARRANTY OF ANY KIND, either express or implied. See the licences
 for the specific language governing rights and limitations under the licenses.
```

---

## 2. Franceză — `fr-FR-3-0.bdic` (`README_fr_FR.txt`)

- **Sursă:** Dicollecte v4.8 (`http://www.dicollecte.org/`, via `chromium/deps/hunspell_dictionaries`)
- **Licență:** **Mozilla Public License version 2.0 (MPL-2.0)** (`http://www.mozilla.org/MPL/2.0/`).

```text
DICTIONNAIRES ORTHOGRAPHIQUES FRANÇAIS
version 4.8

Olivier R. - dicollecte<at>free<dot>fr
Dicollecte : http://www.dicollecte.org/

Licence :
* MPL : Mozilla Public License
  version 2.0  --  http://www.mozilla.org/MPL/2.0/
```

---

## 3. Engleză (US & UK) — `en-US-10-2.bdic` și `en-GB-10-2.bdic` (`README_en_US.txt`, `README_en_GB.txt`)

- **Sursă:** SCOWL Version 2020.12.07 (`http://wordlist.sourceforge.net`, via `chromium/deps/hunspell_dictionaries`)
- **Licență:** permisivă (SCOWL MIT-like + Ispell BSD).

```text
The English dictionaries come directly from SCOWL
and is thus under the same copyright of SCOWL. The affix file is
a heavily modified version of the original english.aff file which was
released as part of Geoff Kuenning's Ispell and as such is covered by
his BSD license.

The collective work is Copyright 2000-2018 by Kevin Atkinson:

  Permission to use, copy, modify, distribute and sell these word
  lists, the associated scripts, the output created from the scripts,
  and its documentation for any purpose is hereby granted without fee,
  provided that the above copyright notice appears in all copies and
  that both that copyright notice and this permission notice appear in
  supporting documentation. Kevin Atkinson makes no representations
  about the suitability of this array for any purpose. It is provided
  "as is" without express or implied warranty.
```
