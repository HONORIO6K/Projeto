# -*- coding: utf-8 -*-
"""
DataChem Libbs Alpha - CL30N + MARA + MARC + MBEW + TEXTOS + DCB ANVISA + ZAUSPMAT + RELATORIO CH

Programa com interface grafica para selecionar varias exportacoes SAP de uma vez
ou carregar automaticamente uma pasta SharePoint/OneDrive sincronizada,
pesquisar CAS/DCB na CL30N e cruzar com MARA, MARC, MBEW, TEXTOS, DCB Anvisa,
ZAUSPMAT e Relatorio CH.

Objetivo:
    - Encontrar materiais por CAS ou DCB na CL30N.
    - Trazer tipo e descricao pela MARA.
    - Trazer centros e NCM pela MARC, campo STEUC.
    - Trazer utilizacao e origem pela MBEW, campos MTUSE e MTORG.
    - Nao usa centro de lucro, grupo de compras ou depositos da MARD no resultado.
    - Opcionalmente valida dados mínimos para apoio à análise de NCM conforme tipo/sigla do item.
    - Opcionalmente valida CAS/DCB contra a base oficial DCB Anvisa quando a planilha estiver na pasta.
    - Opcionalmente usa ZAUSPMAT como complemento técnico conservador para lacunas da CL30N.
    - Opcionalmente traz solicitação do Relatório CH por material e centro, com observação quando a solicitação vier de outro centro.
    - Consulta online manual com PubChem, BrasilAPI NCM, ChEBI, NCI/CADD, OPSIN, ChEMBL, RxNorm e DailyMed.

Dependencias:
    pip install pandas openpyxl tksheet customtkinter

Opcional para avaliar NCM:
    - Não precisa rodar API separada.
    - O avaliador NCM está embutido neste arquivo.
    - Em versão beta, usa somente cache local de NCM quando existir.

Gerar executavel:
    pyinstaller --onefile --windowed --name DataChem_Libbs_Alpha --icon datachem_libbs_icon.ico --add-data "datachem_libbs_icon.png;." --add-data "datachem_libbs_header_logo.png;." consultav_alpha.py

Como ler este arquivo:
    1. Primeiro vêm configurações, normalizações e leitura flexível das planilhas.
    2. Depois cada parser transforma planilhas SAP e Relatorio CH em colunas padronizadas.
    3. Em seguida ficam as regras de busca, validação DCB Anvisa, alerta de NCM
       divergente e qualidade cadastral.
    4. A avaliação opcional de NCM é um apoio interno; não substitui decisão fiscal.
    5. As consultas online ficam separadas e só rodam quando o usuário clica nelas.
    6. A classe ConsultaCasDcbApp monta a tela, filtros, exportação e detalhes.

Nota de manutenção:
    O DataChem deve ajudar o analista a enxergar pendências, não decidir por ele.
    Por isso os comentários abaixo explicam a intenção das regras e sempre tratam
    APIs externas como apoio de consulta, nunca como verdade final de cadastro.
"""

from __future__ import annotations

import base64
import csv
import hashlib
import json
import math
import os
import re
import shutil
import sys
import unicodedata
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, Iterable, List, Optional, Tuple
from urllib import error as urllib_error
from urllib import parse as urllib_parse
from urllib import request as urllib_request

import pandas as pd
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

try:
    from tksheet import Sheet
except Exception:
    Sheet = None

try:
    import customtkinter as ctk
    ctk.set_appearance_mode("light")
    ctk.set_default_color_theme("green")
except Exception:
    ctk = None


LIBBS_LOGO_PNG_BASE64 = "iVBORw0KGgoAAAANSUhEUgAAAJgAAAA6CAYAAABMFpDEAAAYwklEQVR42u19fXBc1ZXn73fu6259YwjYfAVjSUCQkQw4YRg2iSRjJ0BIZmYXKZXNbpLdzCzZ2p2qnczAkM1MbGdZslVTk0wmmWFS2ezsTG1lNmqWTAIhcTBIDSxhE8RgywgMlowJLIthjCW3pFb3u+fsH+91qyV16wt/EKNb1WWV3O+9n+793XPOPV8PKI7tENgin7fjsEVxcxXX6lgdp+kgDAJCW/s7vok62WRT3gNwMzuRBkfC67jD9Kef737+DRgIwk6h1CIIa33gynOsVv8Gjo3wZqCx7Due9c7ZpP/xSNfQXcW/84Ti2g7BTui7f3rV+cmE/+9wrK2Iq9E5y1r/SNeeL8G2C7hTT1eCBTN/N64N6mWzmgHC8sUEA8If09xUwOQJX6CNPdHDe9K2GCGYtKQSW4J6SVlomKV0vEHqA4QT+hIAIN1DIH1ydi3DGoBbpV6ISrjqAhSyhaMRruHTWlUGZT9nddJ7zelsCQYYHQlwjJ52wiQSwIhQ6bm/RzVpKSqm0DGd9O8yb4bypTR4BKEjMXnS1UIgCtpRnfRNmIsLCDEZBgAm3gkqspxgAjAmFstUJAwgDepOpLoDYBse7LjUJWSTmg+cuuEX+PSeOd+pcLk5gg4Wf6tc9ILOzE7J4cSAargsml+VdxrBTpkt1dbf1pCT4KsUfBIOdUIHLahvebTj+zLN//AC97xyyu2+1bGicSp3EQGgra8tOW3u74I1we9AUWfTqjatCg9xDcEtmtD71vdvWjNLZa6OVYItOvp6BITl1rlPyBnBzeGRQgEKAyEABAT80TDvmhJXOdjvgjCke2R1yVYJtrTxTNoAgIqPQk1JyGxbBQThNK8qghvR1+PQm9Y5BvPqWCVYlbGjZE+dCV8VBxGamOLs82pGU8Ujx+pYJdjiI118Nl+Fo8XHvrmnAGOCCuKlVz86OLVq6K8SbBmjJ6IQ9bswi3zdBo2JZgDUDMpAxAz3rNpgqwRb3uhNe2yHjHbte8Bn/TeDpkTAJCW2sciAEpyZSIRj4Q/PbEx8B9shsQ22OlYJtgw7zMDRLUO/68fyf2BqLwDwALypHQrHwrvkgsnewfcOFmKbbVU9/oqNU+tonbGnONK17087dnX8VTaplxuNnK55fnTb4FikR1dtr1WCvZVhPdL2zDNu78a9kyCeLP66ra8tec4552gGGT0B0oswMAqCzz+B4BkYdkJP0barjqsHekI3WzEuXPH5iJIQom/Zrw7BmPbDkWqcNYZ7h/PH/VnFjI3etI8mKb3IZPcIkNYTLkFPJa7tEOzoIXaUMlhs0cyTIob0wqQ/5QRr29eWnH49+Lg5NCCkludx0NRAScLbCyNb9u6KDwArm9BzDjN21nogDfTBtbxr03sotkGBC2E00MREx6lyyKV48AXueQVIR8SfcfQeX6JVwNV6VttlGiQvhulFRVwEshAZScAdfI6Drx4XXNsh2AiiFx47I0K19bc15BBczMCfbaGcB3ANhEpTU+P/FbNXHZOHnufgGyUMMzj824dgsV2VfdPVJ4ivBw3uTMvPyZ1SgTQGCN8o/AjALmwHsXMFE2kg0KXgTt3wSMelJD5FxUdMrY01knRSpp1MgNDg8/ZG80DHUyC+Hx6z7710c/rN0qIcL9VZhqul/6pWC/xn4PERBS6XFFIUKcMFIDQUwvzhloGOvUb8r/xU2PfyDekjK7JT++DQG2mNlszGdwPyMVN8OCe8HGrr6YIEA4KluXGgB6ygCK3wcvNAxwHSHlGH3RcVzvpZpjsdvi0lGEMx0MZ1SpusYDrnZOsRqCPfQu4UKSBs87fuD45m2r8E4PNS6xqtYEBeYdOqVr77YxtEAp7NJD8E4YdI/4fNA+1/Nto59Ocg9Phkx5qAsLa+dGI60/4fIf73XK1rsoLBFsDFQNYyya0Qbk0RX2jOtH9t9INDXwdhS8YVk+vihy5fL4nEbTD+c6mTM2EGCw1WAGzaDDCzImlnko5EAl7IBC+EYxem9EuvBEefan64/W8nCvyvr31470S5pnlb2GBxDq2Lgcms/wGcrbTgRAADJtb3b1pz1BX6XEOwTbMePhuGtNjnxjn3jiWohWbmVWEAk3Kx1Lk/a32s/YbcffLbL0fpQysnWfSMybb+toa8C37o6l23TqwAV0Iukhr3tZbHOrYVfpz/7Zf43KuL4orJtWGgvccF8g2pkXU6pdBs6KNnkDGZiHJ9Up7RFppaqGaA0ehQJ1e7QK6uk/BxAL8ol6ans2ec8AYCZwWw77ozgm1+LCyYh0WC3wwwhZmHmQfmLApBgA6ks4KpZsOQtcENqTPwUOtDG1tKkmz5u0ngDTScNQ33P6Up6PbjK8QVRrik1t2UaEjuvuTB9uYFccXkat59xa0uKX0A1oXZMLTQDKRDlCAJwBQwX/pY8edSpEUAOoIBCLMpVZ/TaaH4t52KPHH0ouikAoaPM0HxR0KNFgbGBIVJN7MrLbItIrVQShmaIwspeiwsSL27TM396IrdV3Tuw77Dy7Z9irjImxiQ/s0quOI7LgnXeBhKg2sz0x+u72/beojDr83DFRvhLf0dNzDJuy00hTeQDMrmQZmiMOEinhdFl8RzlFdYwQCzSNoZSxkwdEz4UBtjbwpPf4LNLIFYwQyEMSUOACznD2rBniTsjdi8OJvElayRS0hQc97PShufIUdCsz6UpuCyqXH8NYCbS5p8+e4CRrjMmHIOBHTKH0RenyJxOL7tWSSuZo1bGJcw0KwP5YxgYzCG78Dw0XiRI4ljIJDW1idamzRn36AIkVeNpFaJXCa1Ijqtz2o+fIi0/QZmYVgL43rSLjLFFXS8WOoDBzNozgBVD9AYMKC3xthZhqKb4/QnWGyiSp04n9OnBPaVELL7UNeeo+Vfu+yxyxp1OrVNidukLrhWJ71WNCGEgWbDUJqCG1se2fRvRzr3/AX6etysI/tyLP26wOmU3wvgLg/Zdah7Pq4wn9wC8napD67TrJ+T41+G61gYSlNwU2um/XMHeof+suQ6SPcIetPe+mt7XWPQqsdCP4dcyohc301peOtw93C2EtjmBzefoeIvxYT/gMG2gbzO1bkmeMC8mTgXvnNUZNnkSZ2In/L/Y2oseeurHxucLNkjcUYHkMb+9+8/BuDezU9uvu/oscKdrJHbraAeszxzJeEjllOD2R9v2H3FPQevT0eqcsdycJlKnRPN+b9JafjvS4s6Cxew//3pYwB+0NbX9uPptbiTKd5meatM/hiXAdub/3fHPaPXpV+P7LG0wkDL4J9FdZqz5sfgKDatY4C/Y7h7OIsnNycw2qxlggh4Jm1x6O4X8eerlzza3mw5f4OCn3S1cp1N+Zp3FsHMVGqd+CkdGD38ns+gN+3R3xmgK+NB+Pklcj0yiHQI4g9bBtpV6oI7dDKspJbECuqlMVhnWdwK4suxFFuqmvSsdc5Pama0a++/AmGL4RpGugDi9uaB9tDVB1/QiQVxrfXH/K0g/lNnf6fLdGfC9f2b1hC6yQrG2HYqudgYgJqzNyVXPxY9bzDEewetWhipc6BTMl0Z/wKHRgH8JYC7mx/d9JvOuxeLZCwzEk/ncySpoYZi9oUSubozYUV7iTAw7bEDhPW4kf6hL/qJsF9qnUOFMBZI2rQaDJ9u629rQG/aL0OCiYWmAP6oRK7FcAGA9bjR/qE/8tkiLlsAl/3rtv62hkxXxgNAMtCzQDSZ2jzSWN6MCTnfklOtsUCXKudyA6GZItbtkGhjwUY/sOf7L3TveRoAyh3Rpy/BDMqUEAUbPoCznoSB6M4sbifthCId/Wsid2hBCyido+ZKCzOpYXMeQRcAbB7c7JaMK6/DMjUZ+Yy6loCLsPm4WBlX3kxq3cXTdFuKpM17TQEV1D1BwFSSTCKBL4Iw9EAjVb2EuYrCQ1G4q0LV1+lLMFrssuQv0Z0JZ5n8i404GfJg556fW94ekjph5Buap4KNgUCBG5eFywEAXz1w04HpEnmWisu2y8HOPT9HHrur4qIpEzSU4TK6XEVJHF3gdFJVatw/bX6k45vY0RmFkfp6HLYviSM2E6R/pxBs1g5dwdjRU/Rr3wuyqg42bwDsfZ39ncHgfYPLOEnayirlo14WpOCeqgVWRrHQaIZfKzpd9bW6/wfwlwxoVVSx6JSqq3H/rmXLm7s3DFz5PvSmPXbG0myF0ZTVHPfqKxmFOgL9uZ/weTBuAzDflwUSl7yCI+cuKwjOFfb5iPOxFPYLnQwLsbthHi4UDCDe3bJr4wUA8HLvE1OA/T1TQqhVwyk64b3USKeIPdryyKa71w9svBy98HGEoKoqXCXYCj1olpg+CNjrDDhflRGANwBcY4K1J9WzV0i+FEuk+aqfgEVe+ndpTeLcojEvoXxTs+FhpiSIC2wqSXynk15hlpI6+VxAebJloOOvW/vbrwXLVOESibZKsEXGBVMXTBJ4HUJUOeMZA8Ig550klR/VMWwbHIPZP1YkWBFXQugQrokPIMELW/e8osrPAvBRcMp8FekqUJiPHLJ1Uu8+Y+TjrY9u+knrI+23tD7QmppFtFWCrXAhAWa6MyEMr0cHBrMq3wUMyZOGbUdRcvAoWPXsYiDgVZoAYHC0WdEHd7B77/2a039pgpApcQYLq9muJB08TLOhB0Cm+GEkXNoa6p5oznR87sK+a2uLB6Jq0myVYMtRSwseDpcbi7Tj0AKBuSWcWmee0wsP63Gj1w/9nU3ajeYx4hqDILItq0kzsGjn6aT3llNlQq50de7u1PmTP2t9pP0W7IxTpiscBFYJthQ7DEjMiKrjcMco5SqLld40brtg1Kbop4VuobNJyLRHX48b/dDQQzrt/4nP+m/DEVLnXGSXma8q06OsD7Gcqk6Enk42MenSLZmO77Y+cOU5lVKFVglWnQgEgM1Pbk6AXGseldpHGQhG7Tv9a0tWvdFdooWvVr2zBDsMhqZSIk8lyRMaRHEkPhXP9qf1wR3cuu+10c69/4Zgt03bLqZEpNa5BSVa7NIA6Cynqjn1rsF9Ag3aX8qTK/OdrRJskXHk6PRZMJwbnRbnLGScegdvuUKBry2TJCsTh/HirR9oW0fwfIQVcRkEVG9ZTbg3IvfGHBXeCx+5HeAOfPDpzIEP7LnB8v43LKcDTJFLJxpcOBaGrJGNlgx+1NrffiF2xGGkVYIt5AZDFAegbGSCZ1qUhcC5koQBAeGhhsAfPim4NkYYkuIuZYLr4ly3eZKVgYDAKy47eaiqHUlY5LGHg4EjXUM/PNC5t9uH9lGf036mpEg0XaivEYWBn/AFqZPLzPitVRW5NI9mvFD2QakRqRoqSoiZ2Z7h7uFsZ39ncJJwQRXXMyUAKwW8zZggAAwduOnANLZDFgxHRY7Uksvh4Af33j/auXcL8voxP60DUivCJKu7NaKdmNBj3jPFmy5+eNO2KALQ41YJVs3+6knr+v7OGvPotbwBRlZxT5AmDwFAtjHLk4GrbV9b0oBbovRlSrUzrxkeAgB0dS5tnXvLai0NPNC1977RD+7t1px+2hQvS33xILAAwARNxD61KsEWlhICwpwd+bhrcJfbtNd5+fAGg4jzk/5YSPwUAAY3N+vJwDX9mvym1Lo2y1fB5cT5CZ/14E8AAAOZ5eGa460f6dr7t5gIr9OcPih1IjBb6H6k2foIbtqWJdK9JhysxwGHCVu77Fha58BhZgYyeop6PizdiN6RttYnrmmy6dwXLTSr7AYwlVrn/ITfdah7z4uw6LoTigtpu+yxyxpDzzujbHtWgBbjyoYPHOre++KsN4lEPS9kyZXgRYnW3xmMdGd+uW5Xx2/Vm39UUu4qy6tWFVBlcdZgGeLZwvzhN8Ehv9I5ypwKbbecPvkGYqBT0J0JtWvqq64huESPhQqZp4YMJKP0ZPvzGXdD+sS9qGKgU8BMWBhI/amrd9VwFRMOleK+XtGox0zyInakl9bgpTsT4snNidfeOzix4eGO/8wU7pn3eonZz5leHsGik3BNfc05/6Ll4XVHjSbA8rIBKDAmxMl0+NTz3fuew1vpM7F0VwAAHoudkws/L0qwU3RnwuaBji+5OvmsToQeUqGKx0ylIXD+WPj3B7cMPRo5BeKQyfEes3C13+5q5Xd0wlfD5aUxcDoe3juyZejxyLjfqcUStuaH269nYI0jH9j3g5ksWRADnQ5dcQejaoeB0WZFX7NjYv9rVljEu2t4qrjpgiUsUtyDBI1SE/zVip3ZapBGh8Lr/g4Az3UOdErclulEGcQACcLGo4XvFMx9XlFlII1igl1LZv9dUiO365T6WbnrZZKcgVCn/BgZ3IaVu/dZlZDzcMG1DGy6kyneoTktti6YhwsJoU76MRN3R8n5uhOI7+VBvs81Jr7SnOl4Ahn7HtXfP8LhA0AmLH9250Cny3SttZJvtgcADhPMhHi4fTMbHWwiruecqxunzQy4byUqEjql/i0IHQ8JHcCpk6YfI5kVRkfmtZzl8eZslbEhs+kaYv9/kTrXrRNeYXAVFhEQeNZI4Mf95w9e/w8H0AcXFWosD5cBhbJkvqq4Wvvbr1XHu6RWirikIqUFXmoksHH/+yNbnn6hvLlJ2b0nLa8mSV7LhLtWJ3Bny0DHzwD8xCseE594bpSDY5lywpWN1oErtpnjH0cVVXM3n/nYJn189I33/Ay2l2Bal+u3cSvfsNG7g2An7R09Ubap8KL1/ZsuPjTQ9hJ6Z++ODbuvWOdSco16fpJmt0itOM16D1Ykl4HmpSER+PHCVw9eP/TfYhL6ZdM+NJB2bvODbReNPpZ+eS6u5l0day2Ja0h8yojfcikJFsPlGhNBOJ7/2uiWfd+p1koJZgKCNq0Fy6tAWC8p2QrHrch6Mym80jzQ/jQNowq8SJPJeCbPFMGvm9lHGLVSmO3cjUrfzBQQ051RKCqqFQ3me09+dYaKcoHDstiUgo43Bqb/0Nz1/VF0t79O0gMGU64h0YxAznU1hE566JSfXZA6MzMKAtIUBDpeuHu0e+j3S7bRgnZrRWBOpxR00o2ATzd3dRxEl71BYQgFDLYGwAaXkvOYWAIuAaQhCMJj4bdHu/Z9vlQHuTDFoxefeZhOeY3NCScJXsiEXAhHiC/r7RO3kbIJj4rkignu/zH/JyNbn/lpySbF7PdFBgtO2Ntw0AXTRCEEIgJUsocsNEMgayTBq2eduQywgkVtkqYtFvnzFlHNzCTlHGDQsfDLI91D27EdUrGr3w4YdgL104XxXI3Lk1SrJvK9gQHPZIJnVsSVV7X8Arhg6mpcYGrQ8fDLo0VcCxnqpMbeeCva13GGRCTfCmZWiLvmRNkTxXC+lY5qLOtkYaYUOjYEgT9a+NbI1n23x9kUZXWRcTSfsN1MiERxp7LOKsftg7hTy/w/nlz4Gtq8DjMGgzzfPfiG0TLS6KTUjWYmbjYziaGZTanqpPelz5R6K1ipU0w8cRZtMvMwUyYoQWPgTO1ZzfmbR7qHtscV3Fa1htEgwzcMv0lwQBqcGFCoiCsm/0pxuYYgUG/P6jRuLpF+xyK9U9VqpSFwJIPSOs/gIsq75kQGvCtJu2LnHYPGSYqUxsCZYFKP+T8Y6R76XCWCB+iJyspTA/5PcmO4JliTuCE6hh5njanmpD6An8ynZkmYQAnPM6TOOcvbbBtDzUm9Qzih9fPut6Mo7P1tfpyXSmNwJQyw0AAfNVKLVZtVzvo0zPTRKu5UCAOSyaiOQnP6YjgRfgf55DdGt+0ZW5JBv6MUDvy9cDxsdk3uamg1XFZZt1bClSCjrjeA5vWgTfhvc2LyL0ZuOjBeMuh3VsFUrLQmfxQeCa+EYavUydlwjKRlwRAXgljldWext48wKZQkRSd8aJP+3tDzK4e69zxd6uYzpwNlUMwtGu4ezrb1tf1GTvhZIX9dQ2si7PipTEJVw5SBzwJA5vUoErBmkvlsyu4Nj/lzaBaWlF35NWqPzbvfzqjKZZTDL63b1fH+RvqPq+JaGq4C8G4Y1kqtlJfIYzF7SXMKDe1lhuH/gfAHhXG7/6Wbh94s+aN6sbTCXQMPcOjltv62zvwkes3sOiivBHABDOtWgstCe8m8Pgm1HxSydt+ycMXO1NHuvfsAfOKizHvOC6YS3SSuN8OvAVwvKWmgVMEUyxvN+Zzl9HkrYBdC+96BLUODpdglKzd/4Szfy69iL/q5uA3c8NAVa53jBiXPh9olEFwAYl2lawl4M7wi5LAq99fUFJ4dvm74yIyjs8ehZwXdnCvgan684xydxgY6XEi1ZgIXmuDcarhgOETyeVXu98QzszrvrARXpEZR3gGxs78zOKRHWpxwg9Eug/FSEGthpjATUvIwjEI4BI9nRmTN/lIhc4X7LT4p1hMVWVqsXI73p9KeXdp1i+NepMJlWQuxzPq/hXHh7Yer7y3g6utZciHu6fjuxWhPpyHo6YkzhRfp+V7WLmlF0mq5uMraRp1yXPNevJCujmOZL2EAgP8PyM9BePsTgdUAAAAASUVORK5CYII="




APP_NAME = "DataChem_Libbs"
LEGACY_APP_NAMES = ("Consulta_CAS_DCB_Libbs",)
APP_DISPLAY_NAME = "DataChem Libbs"
APP_VERSION = "Alpha"
APP_BUILD = "2026.05.27.03"
TABLE_CACHE_VERSION = "parsed_tables_v8_zauspmat_complement"
TEXT_SEARCH_MAX_CHARS = 100
SEARCH_HISTORY_LIMIT = 30
PUBLIC_API_TIMEOUT = 12
PUBCHEM_BASE_URL = "https://pubchem.ncbi.nlm.nih.gov/rest/pug"
NCM_PUBLIC_API_URL = "https://brasilapi.com.br/api/ncm/v1/{ncm}"
NCM_SISCOMEX_JSON_URL = "https://portalunico.siscomex.gov.br/classif/api/publico/nomenclatura/download/json"
CHEBI_BASE_URL = "https://www.ebi.ac.uk/chebi/backend/api/public"
NCI_CADD_BASE_URL = "https://cactus.nci.nih.gov/chemical/structure/{query}/{representation}"
OPSIN_BASE_URL = "https://www.ebi.ac.uk/opsin/ws/{query}.json"
CHEMBL_BASE_URL = "https://www.ebi.ac.uk/chembl/api/data"
DAILYMED_BASE_URL = "https://dailymed.nlm.nih.gov/dailymed/services/v2"
RXNORM_BASE_URL = "https://rxnav.nlm.nih.gov/REST"
EPA_CTX_BASE_URL = "https://comptox.epa.gov/ctx-api"

# =========================================================
# CHAVE DA API EPA CTX/CompTox
# =========================================================
# Cole sua chave da EPA entre as aspas abaixo.
# Exemplo:
# EPA_CTX_API_KEY = "b8b85dff-50b1-4c14-9fb0-c0143ff90445"
#
# Se deixar como "COLE A CHAVE AQUI", o programa tenta usar a variável
# de ambiente DATACHEM_EPA_API_KEY. Para uso simples, pode colar aqui.
EPA_CTX_API_KEY = "COLE A CHAVE AQUI"

# =========================================================
# TIPOS DE MATERIAL PERMITIDOS NO DATACHEM
# =========================================================
# O filtro usa a MARA-MTART como referência. Somente materiais com estes tipos
# entram no DataChem depois que a base é carregada. Isso reduz o volume nos
# cruzamentos com CL30N, MARC, MBEW, TEXTOS, ZAUSPMAT, MARD e Relatório CH.
#
# Para liberar todos os tipos temporariamente, deixe o conjunto vazio: set()
MATERIAL_TYPES_ALLOWED = {
    "ZFER",
    "CFER",
    "CROH",
    "FSAU",
    "FERT",
    "BCON",
    "YAMO",
    "HAWA",
    "BROH",
    "YFER",
    "REA1",
    "PAD1",
    "REA3",
    "PAD3",
    "ZROH",
    "ROH",
    "RCOS",
    "YROH",
    "CHAL",
    "HALB",
    "YPR",
    "ZAGU",
    "BFER",
    "BHAL",
    "CHAW",
    "PAD2",
    "PAD4",
    "REA2",
    "REA4",
    "ZHAL",
    "HIBE",
}

GSRS_BASE_URL = "https://gsrs.ncats.nih.gov/ginas/app/api/v1"
OPENFDA_DRUG_LABEL_URL = "https://api.fda.gov/drug/label.json"
APP_ICON_ICO = "datachem_libbs_icon.ico"
APP_ICON_IMAGES = (
    "datachem_libbs_icon.png",
    "ChatGPT Image 21 de mai. de 2026, 14_53_18.png",
)
APP_HEADER_LOGO_IMAGES = (
    "datachem_libbs_header_logo.png",
    "ChatGPT Image 21 de mai. de 2026, 15_30_24.png",
)

# Paleta visual do aplicativo. Mantemos tudo centralizado para ajustar o tema
# sem precisar procurar cores soltas no meio da interface.
UI_BG = "#eef1f4"
UI_PANEL = "#ffffff"
UI_PANEL_SOFT = "#f6f8fa"
UI_BORDER = "#cfd6de"
UI_GRID = "#dfe5ec"
UI_GRID_ALT = "#f6f8fb"
UI_TEXT = "#111827"
UI_MUTED = "#5f6b7a"
UI_PRIMARY = "#0b7a4b"
UI_PRIMARY_DARK = "#075f3a"
UI_BLUE = "#0a73d9"
UI_ALERT = "#b00020"

def get_config_dir() -> Path:
    """Retorna a pasta local onde ficam preferências e caches do usuário.

    A pasta fica no APPDATA do Windows para não misturar histórico/cache de um
    usuário com outro. O caminho legado é mantido só para não perder configurações
    de versões antigas do programa.
    """
    base = os.environ.get("APPDATA")
    if base:
        base_path = Path(base)
        new_path = base_path / APP_NAME
        if new_path.exists():
            return new_path
        for legacy_name in LEGACY_APP_NAMES:
            legacy_path = base_path / legacy_name
            if legacy_path.exists():
                return legacy_path
        return new_path
    return Path.home() / f".{APP_NAME.lower()}"


def get_config_file() -> Path:
    """Arquivo JSON onde ficam preferências locais do DataChem."""
    return get_config_dir() / "config.json"


def load_app_config() -> Dict[str, Any]:
    """Carrega preferências locais, como pasta SharePoint, histórico e lista de análise."""
    cfg = get_config_file()
    try:
        if cfg.exists():
            data = json.loads(cfg.read_text(encoding="utf-8"))
            if isinstance(data, dict):
                return {str(k): v for k, v in data.items() if v is not None}
    except Exception:
        pass
    return {}


def save_app_config(data: Dict[str, Any]) -> None:
    """Salva preferências locais sem interromper o usuário caso o Windows bloqueie o arquivo."""
    try:
        cfg_dir = get_config_dir()
        cfg_dir.mkdir(parents=True, exist_ok=True)
        get_config_file().write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
    except Exception:
        pass


def fetch_url_text(url: str, timeout: int = PUBLIC_API_TIMEOUT, headers: Optional[Dict[str, str]] = None) -> str:
    """Cliente HTTP simples usado apenas nas consultas online manuais.

    A busca principal do DataChem não depende de internet. Esse helper existe
    para a tela "Consulta online", onde o usuário decide consultar fontes públicas.
    """
    req_headers = {
        "User-Agent": f"{APP_NAME}/{APP_VERSION}",
        "Accept": "application/json, text/plain, */*",
    }
    if headers:
        req_headers.update(headers)
    req = urllib_request.Request(url, headers=req_headers)
    with urllib_request.urlopen(req, timeout=timeout) as response:
        data = response.read()
    return data.decode("utf-8", errors="replace")


def fetch_json_url(url: str, timeout: int = PUBLIC_API_TIMEOUT, headers: Optional[Dict[str, str]] = None) -> Any:
    """Busca uma URL e interpreta a resposta como JSON."""
    return json.loads(fetch_url_text(url, timeout=timeout, headers=headers))


def fetch_json_post(url: str, payload: Dict[str, Any], timeout: int = PUBLIC_API_TIMEOUT, headers: Optional[Dict[str, str]] = None) -> Any:
    """POST JSON preparado para APIs futuras que exijam envio de payload."""
    data = json.dumps(payload, ensure_ascii=False).encode("utf-8")
    req_headers = {
        "User-Agent": f"{APP_NAME}/{APP_VERSION}",
        "Accept": "application/json",
        "Content-Type": "application/json",
    }
    if headers:
        req_headers.update(headers)
    req = urllib_request.Request(url, data=data, headers=req_headers, method="POST")
    with urllib_request.urlopen(req, timeout=timeout) as response:
        raw = response.read()
    return json.loads(raw.decode("utf-8", errors="replace"))


def public_api_cache_dir() -> Path:
    """Cache local das APIs públicas, separado do cache das planilhas SAP."""
    return get_config_dir() / "public_api_cache"


def public_api_cache_key(source: str, query: str) -> Path:
    """Cria um nome de arquivo seguro para o cache de uma fonte/consulta."""
    safe = hashlib.sha256(f"{source}|{query}".encode("utf-8", errors="ignore")).hexdigest()
    return public_api_cache_dir() / f"{safe}.json"


def get_cached_api_result(source: str, query: str, max_age_days: int = 30) -> Optional[Any]:
    """Retorna resposta de API em cache quando ainda está dentro da validade."""
    cache_file = public_api_cache_key(source, query)
    try:
        if not cache_file.exists():
            return None
        age_seconds = datetime.now().timestamp() - cache_file.stat().st_mtime
        if age_seconds > max_age_days * 86400:
            return None
        return json.loads(cache_file.read_text(encoding="utf-8"))
    except Exception:
        return None


def set_cached_api_result(source: str, query: str, payload: Any) -> None:
    """Grava resposta de API no cache local sem interromper o usuário se falhar."""
    try:
        cache_dir = public_api_cache_dir()
        cache_dir.mkdir(parents=True, exist_ok=True)
        public_api_cache_key(source, query).write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
    except Exception:
        pass


def cached_api_call(source: str, query: str, func, *, max_age_days: int = 30) -> Any:
    """Executa uma consulta online usando cache para não repetir chamadas desnecessárias.

    Isso deixa a tela de detalhe mais rápida, reduz risco de bloqueio por limite
    de API e evita depender da internet quando o usuário repetir a mesma consulta.
    """
    cached = get_cached_api_result(source, query, max_age_days=max_age_days)
    if cached is not None:
        return cached
    payload = func()
    set_cached_api_result(source, query, payload)
    return payload


# =========================================================
# Normalizacoes
# =========================================================
#
# Normalizar é uma das partes mais importantes do DataChem. As exportações SAP
# podem vir com acento diferente, zeros à esquerda, NCM com ou sem ponto, centro
# como 50 ou 0050, e colunas com nomes variados. Estes helpers deixam os dados
# previsíveis antes de pesquisar, cruzar tabelas ou mostrar na tela.


def is_blank(value: object) -> bool:
    """Trata vazios reais e textos comuns de vazio vindos do pandas/Excel."""
    if value is None:
        return True
    text = str(value).strip()
    return text == "" or text.lower() in {"nan", "none", "null", "nat"}


def strip_accents(text: object) -> str:
    """Remove acentos para comparação, sem mudar o texto exibido ao usuário."""
    if text is None:
        return ""
    return "".join(
        char
        for char in unicodedata.normalize("NFKD", str(text))
        if not unicodedata.combining(char)
    )


def norm_col(text: object) -> str:
    """Padroniza nome de coluna para localizar campos mesmo quando o cabeçalho muda."""
    s = strip_accents(text).lower().strip()
    s = re.sub(r"\s+", " ", s)
    for ch in [":", ".", "(", ")", "[", "]", "{", "}", "º", "°", "/", "\\", "|", "\n", "\r"]:
        s = s.replace(ch, " ")
    s = s.replace("-", " ").replace("_", " ")
    s = re.sub(r"\s+", " ", s).strip()
    return s


def clean_display(value: object) -> str:
    """Converte valores de planilha em texto limpo para tela, exportação e comparação."""
    if is_blank(value):
        return ""
    text = str(value).strip()
    if re.fullmatch(r"\d+\.0", text):
        text = text[:-2]
    return "" if text.lower() in {"nan", "none", "null", "nat"} else text


def normalize_material_type_code(value: object) -> str:
    """Normaliza o tipo de material SAP para comparar com a lista permitida."""
    text = clean_display(value).replace("\u00a0", " ")
    text = strip_accents(text).upper().strip()
    text = re.sub(r"[^A-Z0-9]+", "", text)
    return text


def allowed_material_type_codes() -> set[str]:
    """Retorna os tipos de material permitidos já normalizados."""
    return {
        normalize_material_type_code(value)
        for value in MATERIAL_TYPES_ALLOWED
        if normalize_material_type_code(value)
    }


def has_value(value: object) -> bool:
    """Atalho legível para saber se um campo tem informação útil."""
    return clean_display(value) != ""


def combine_non_empty(*values: object, sep: str = " / ") -> str:
    """Junta valores não vazios sem repetir a mesma informação."""
    cleaned = [clean_display(v) for v in values if has_value(v)]
    return sep.join(dict.fromkeys(cleaned))


def strip_leading_zeros_text(value: object) -> str:
    """Remove zeros à esquerda quando o campo é puramente numérico."""
    text = clean_display(value)
    return text.lstrip("0") if text.isdigit() else text


def strip_material_key(value: object) -> str:
    """Remove zeros à esquerda do material para leitura humana.

    O SAP exporta MATNR com 18 posições. Na tela, 00000000000441063 atrapalha;
    por isso mostramos 441063. Para cruzamento técnico, matnr18 reconstrói a
    chave quando for necessário.
    """
    if is_blank(value):
        return ""
    s = str(value).strip()
    if re.fullmatch(r"\d+\.0", s):
        s = s[:-2]
    if re.fullmatch(r"\d+", s):
        s = s.lstrip("0")
        return s if s else "0"
    return s


def matnr18(value: object) -> str:
    """Reconstrói MATNR com 18 posições para joins que dependem do padrão SAP."""
    if is_blank(value):
        return ""
    s = str(value).strip()
    if re.fullmatch(r"\d+\.0", s):
        s = s[:-2]
    if re.fullmatch(r"\d+", s):
        return s.zfill(18)
    return s


def center4(value: object) -> str:
    """Padroniza centro/planta SAP com 4 posições, por exemplo 50 vira 0050."""
    if is_blank(value):
        return ""
    s = str(value).strip()
    if re.fullmatch(r"\d+\.0", s):
        s = s[:-2]
    if re.fullmatch(r"\d+", s):
        return s.zfill(4)
    return s


def center4_from_text(value: object) -> str:
    """Extrai o centro de textos do relatório CH, como '0053 - NOVA EMBÚ'."""
    text = clean_display(value)
    if not text:
        return ""
    match = re.search(r"\b(\d{1,4})\b", text)
    return match.group(1).zfill(4) if match else center4(text)


def normalize_ncm(value: object) -> str:
    """Deixa NCM no formato 0000.00.00 quando há 8 dígitos."""
    if is_blank(value):
        return ""
    text = str(value).strip()
    digits = re.sub(r"\D+", "", text)
    if not digits:
        return clean_display(value)
    if len(digits) >= 8:
        digits = digits[:8]
        return f"{digits[:4]}.{digits[4:6]}.{digits[6:8]}"
    return digits


def normalize_cas(value: object) -> str:
    """Remove pontuação do CAS para comparar 64-17-5 e 64175 sem erro."""
    if is_blank(value):
        return ""
    return re.sub(r"\D+", "", str(value))


def extract_cas_tokens(value: object) -> List[str]:
    """Extrai todos os CAS no formato com hífens de um texto livre."""
    if is_blank(value):
        return []
    text = str(value)
    tokens = re.findall(r"\b\d{2,7}-\d{2}-\d\b", text)
    return [normalize_cas(token) for token in tokens if normalize_cas(token)]


def normalize_dcb(value: object) -> str:
    """Normaliza DCB/nome químico para comparação sem acento, caixa ou pontuação."""
    if is_blank(value):
        return ""
    s = strip_accents(value).upper().strip()
    s = re.sub(r"[^A-Z0-9 ]+", " ", s)
    s = re.sub(r"\s+", " ", s).strip()
    return s


def normalize_controlado(material_controlado: object, lista_portaria: object = "") -> str:
    """Traduz sinais de controle da CL30N para uma leitura simples ao analista."""
    raw = clean_display(material_controlado)
    t = normalize_dcb(raw)

    # Regra importante: "Controlado" deve refletir a característica
    # Material Controlado da CL30N. Não herdamos "Não aplicável" da Lista
    # Controle/Portaria, porque isso esconde quando o campo Controlado veio
    # realmente em branco no SAP.
    if t:
        if "NAO APLICAVEL" in t or t in {"NA", "N A", "N/A"}:
            return "Não aplicável"
        if "CONTROLADO" in t:
            if "NAO" in t:
                return "Não controlado"
            return "Controlado"
        if "NAO" in t or t in {"N"}:
            return "Não controlado"
        if t in {"SIM", "S", "YES"}:
            return "Controlado"
        return raw

    return ""


def normalize_fiscalizacao(value: object) -> str:
    """Normaliza fiscalização e preserva múltiplos valores no mesmo campo.

    Alguns exports da classificação podem trazer mais de uma valoração para a
    mesma característica, por exemplo Polícia Civil e Polícia Federal. Quando
    vierem na mesma célula, ou em linhas duplicadas do mesmo material, o
    programa consolida como: Polícia Civil | Polícia Federal.
    """
    raw = clean_display(value)
    t = normalize_dcb(raw)
    if not t:
        return ""
    if "NAO APLICAVEL" in t or t in {"NA", "N A", "N/A"}:
        return "Não aplicável"

    # Detecta órgãos mesmo quando vierem juntos no mesmo texto/célula.
    known = [
        ("POLICIA CIVIL", "Polícia Civil"),
        ("POLICIA FEDERAL", "Polícia Federal"),
        ("EXERCITO BRASILEIRO", "Exército Brasileiro"),
        ("EXERCITO", "Exército Brasileiro"),
        ("MAPA", "MAPA"),
        ("ANVISA", "ANVISA"),
    ]
    found: List[str] = []
    for token, label in known:
        if token in t and label not in found:
            found.append(label)
    if found:
        return " | ".join(found)

    return raw


def normalize_lista_portaria(value: object) -> str:
    """Normaliza Lista Controle/Portaria preservando código e descrição."""
    raw = clean_display(value)
    t = normalize_dcb(raw)
    if not t:
        return ""
    if t in {"NA", "N A", "N/A"} or "NAO APLICAVEL" in t:
        return "Não aplicável"
    if "SEM ENTRADA" in t:
        return "Sem entrada"
    return raw


def split_multi_values(value: object) -> List[str]:
    """Quebra valores múltiplos mantendo textos SAP seguros.

    Não quebra por barra para não destruir N/A, CAS/DCB ou descrições técnicas.
    """
    text = clean_display(value)
    if not text:
        return []
    parts = re.split(r"[\n\r;|]+", text)
    cleaned = [clean_display(part) for part in parts if clean_display(part)]
    return cleaned if cleaned else [text]


def join_unique_values(values: Iterable[object], *, sep: str = " | ") -> str:
    """Consolida uma lista de valores mantendo ordem e removendo duplicados."""
    out: List[str] = []
    seen: set[str] = set()
    for value in values:
        for part in split_multi_values(value):
            norm = normalize_dcb(part)
            if not norm or norm in seen:
                continue
            seen.add(norm)
            out.append(part)
    return sep.join(out)


def join_unique_normalized(values: Iterable[object], normalizer, *, sep: str = " | ") -> str:
    """Consolida valores após aplicar uma normalização de negócio."""
    out: List[str] = []
    seen: set[str] = set()
    for value in values:
        for part in split_multi_values(value):
            normalized = clean_display(normalizer(part))
            key = normalize_dcb(normalized)
            if normalized and key not in seen:
                seen.add(key)
                out.append(normalized)
    return sep.join(out)


def parse_ch_sort_date(value: object) -> Optional[pd.Timestamp]:
    """Converte datas da CH/SAP para comparar histórico sem depender do formato."""
    text = clean_display(value)
    if not text:
        return None
    if re.fullmatch(r"\d{8}(\d{6})?", text):
        fmt = "%Y%m%d%H%M%S" if len(text) > 8 else "%Y%m%d"
        try:
            return pd.Timestamp(datetime.strptime(text, fmt))
        except Exception:
            return None
    parsed = pd.to_datetime(text, errors="coerce", dayfirst=True)
    if pd.isna(parsed):
        return None
    return pd.Timestamp(parsed)


def is_ch_closed_status(value: object) -> bool:
    """A CH só entra no resultado quando a solicitação está encerrada."""
    text = normalize_dcb(value)
    return bool(text) and ("ENCERRAD" in text or "CONCLUID" in text or "FINALIZAD" in text)


def is_ch_cancelled_or_pending(value: object) -> bool:
    """Identifica status que não devem alimentar o cruzamento principal da CH."""
    text = normalize_dcb(value)
    if not text:
        return False
    blocked = ["CANCEL", "PENDENT", "ANDAMENTO", "ABERT", "REPROV", "DEVOLV", "RASCUNH"]
    return any(token in text for token in blocked)


def is_ch_followup_after_creation(record: Dict[str, str]) -> bool:
    """Diferencia criação de uma manutenção/análise posterior no histórico CH."""
    text = normalize_dcb(" ".join(clean_display(record.get(col, "")) for col in [
        "RELATORIO_CH_WORKFLOW",
        "RELATORIO_CH_DESCRICAO",
        "RELATORIO_CH_DADOS_COMPLEMENTARES",
        "RELATORIO_CH_OBSERVACOES",
    ]))
    if not text:
        return True
    followup_tokens = [
        "ALTER", "ANALIS", "NCM", "RECLASS", "REVISA", "CORRE", "ATUAL",
        "MODIF", "MANUT", "FISCAL", "CONTROL", "INCLUSAO", "EXCLUSAO",
    ]
    if any(token in text for token in followup_tokens):
        return True
    creation_tokens = ["CRIACAO", "CRIAR", "NOVO MATERIAL", "CADASTRO MATERIAL"]
    return not any(token in text for token in creation_tokens)


CONCENTRATION_RE = re.compile(
    r"(?<![A-Z0-9])"
    r"(?:[><=]\s*)?"
    r"\d+(?:[.,]\d+)?\s*"
    r"(?:"
    r"MG/ML|MG/G|G/L|MMOL/L|MOL/L|"
    r"MCG|UG|µG|MG|KG|GL|G|UI|UFC|PPM|PPB|%|M|N"
    r")(?![A-Z])"
    r"(?:\s*(?:\+|/)\s*(?:[><=]\s*)?\d+(?:[.,]\d+)?\s*"
    r"(?:MG/ML|MG/G|G/L|MMOL/L|MOL/L|MCG|UG|µG|MG|KG|GL|G|UI|UFC|PPM|PPB|%|M|N)(?![A-Z]))*",
    re.IGNORECASE,
)


def extract_concentration_hints(*values: object) -> str:
    """Extrai pistas de concentração, teor ou dosagem de textos SAP.

    O SAP nem sempre entrega um campo chamado "Concentração". Em muitos casos o
    teor aparece no texto breve, na apresentação, no texto QM ou em compras
    como "96%", "10M", "0,1N" ou "50MG+500MG". Esta função só separa esses
    indícios para facilitar a leitura; ela não tenta decidir cadastro fiscal.
    """
    found: List[str] = []
    seen: set[str] = set()
    for value in values:
        text = clean_display(value)
        if not text:
            continue
        for match in CONCENTRATION_RE.findall(text):
            cleaned = re.sub(r"\s+", "", clean_display(match)).upper()
            if not cleaned:
                continue
            # Evita confundir código de CAS com concentração, caso algum texto
            # venha quebrado de um jeito inesperado.
            if re.fullmatch(r"\d{2,7}-\d{2}-\d", cleaned):
                continue
            key = strip_accents(cleaned)
            if key not in seen:
                seen.add(key)
                found.append(cleaned)
    return " | ".join(found[:12])


# =========================================================
# Busca flexivel de colunas
# =========================================================
#
# O export do SAP muda bastante entre transações, layouts salvos e idioma.
# Por isso o programa procura colunas por uma lista de nomes possíveis e,
# quando necessário, usa posição como plano B.


def find_col(df: pd.DataFrame, candidates: Iterable[str], *, contains_ok: bool = True) -> Optional[str]:
    """Procura uma coluna por nomes candidatos, ignorando acentos e pequenas variações."""
    if df is None or df.empty:
        return None

    norm_map: Dict[str, List[str]] = {}
    for col in df.columns:
        norm_map.setdefault(norm_col(col), []).append(col)

    for candidate in candidates:
        nc = norm_col(candidate)
        if nc in norm_map:
            return norm_map[nc][0]

    if not contains_ok:
        return None

    candidate_norms = [norm_col(candidate) for candidate in candidates]
    for nc_col, original_cols in norm_map.items():
        for nc_candidate in candidate_norms:
            if nc_candidate and (nc_candidate in nc_col or nc_col in nc_candidate):
                return original_cols[0]
    return None


def find_col_or_position(
    df: pd.DataFrame,
    candidates: Iterable[str],
    *,
    fallback_position: Optional[int] = None,
    contains_ok: bool = True,
) -> Optional[str]:
    """Procura por nome e, se não achar, tenta uma posição conhecida do layout SAP."""
    col = find_col(df, candidates, contains_ok=contains_ok)
    if col:
        return col
    if fallback_position is not None and 0 <= fallback_position < len(df.columns):
        return df.columns[fallback_position]
    return None


def has_col(df: pd.DataFrame, candidates: Iterable[str]) -> bool:
    """Verifica se existe coluna com nome exato normalizado."""
    return find_col(df, candidates, contains_ok=False) is not None


def has_any_norm_col(df: pd.DataFrame, candidates: Iterable[str]) -> bool:
    """Verifica se existe coluna parecida com algum candidato."""
    return find_col(df, candidates, contains_ok=True) is not None


# =========================================================
# Leitura dos arquivos
# =========================================================
#
# Esta camada tenta ser tolerante com o jeito que o SAP exporta arquivos:
# Excel com linhas vazias no topo, cabeçalho deslocado, CSV com separador
# diferente e colunas duplicadas. O objetivo é carregar a base sem obrigar o
# usuário a preparar manualmente cada planilha.


def make_unique_columns(columns: Iterable[object]) -> List[str]:
    """Evita erro quando o Excel traz duas colunas com o mesmo nome."""
    seen: Dict[str, int] = {}
    result: List[str] = []
    for col in columns:
        base = str(col).strip() if not is_blank(col) else "COL"
        count = seen.get(base, 0)
        seen[base] = count + 1
        result.append(base if count == 0 else f"{base}.{count}")
    return result


def read_csv_flexible(path: Path) -> pd.DataFrame:
    """Lê CSV tentando descobrir automaticamente se o separador é ;, vírgula ou tab."""
    with open(path, "r", encoding="utf-8-sig", errors="ignore") as file:
        sample = file.read(4096)
        try:
            dialect = csv.Sniffer().sniff(sample, delimiters=";,\t,")
            sep = dialect.delimiter
        except Exception:
            sep = ";"
    df = pd.read_csv(path, dtype=str, keep_default_na=False, sep=sep, encoding="utf-8-sig")
    df.columns = make_unique_columns(df.columns)
    return df.fillna("")


def read_excel_flexible(path: Path) -> pd.DataFrame:
    """Lê Excel SAP em uma única passada e tenta achar a linha real de cabeçalho."""
    df_raw = pd.read_excel(path, sheet_name=0, dtype=str, keep_default_na=False, header=None)
    df_raw = df_raw.dropna(how="all").reset_index(drop=True)

    if df_raw.empty:
        return pd.DataFrame()

    expected = {
        "matnr", "objeto", "numero cas", "número cas", "numero dcb", "número dcb",
        "werks", "bwkey", "mtart", "mtuse", "mtorg", "steuc", "meins", "mstae",
        "material", "codigo material", "descricao material", "descrição material", "texto qm", "texto de sd", "texto pedido compras",
        "nº dcb", "n dcb", "numero dcb", "número dcb", "denominação comum brasileira",
        "denominacao comum brasileira", "nº cas", "n cas", "numero cas", "número cas", "classificação", "classificacao", "histórico", "historico",
        "codigo solicitacao", "código solicitação", "centro planta", "centro (planta)", "ncm ch",
        "mat_nr_cas", "mat_nr_dcb", "mat_contr_lista", "mat_controlado", "mat_tipo_fiscalizacao",
        "mat_ggrem", "mat_nome_generico", "mat_apresentacao", "estadofisico",
        "mat_forma_farmaceutica", "mat_lims", "propagado", "udate", "utime", "ernam", "aenam", "atwrt_old",
    }
    expected_norm = {norm_col(x) for x in expected}
    header_row = None
    scan = min(45, len(df_raw))
    for idx in range(scan):
        tokens = {norm_col(v) for v in df_raw.iloc[idx].tolist() if not is_blank(v)}
        if len(tokens & expected_norm) >= 2 or "matnr" in tokens or "objeto" in tokens:
            header_row = idx
            break

    if header_row is None:
        df_raw.columns = [f"COL_{i:02d}" for i in range(df_raw.shape[1])]
        return df_raw.fillna("")

    header = [clean_display(v) if not is_blank(v) else f"COL_{i:02d}" for i, v in enumerate(df_raw.iloc[header_row].tolist())]
    df = df_raw.iloc[header_row + 1 :].copy().reset_index(drop=True)
    df.columns = make_unique_columns(header)
    return df.fillna("")


def read_table_file(path: Path) -> pd.DataFrame:
    """Escolhe o leitor correto pelo tipo de arquivo."""
    if path.suffix.lower() == ".csv":
        return read_csv_flexible(path)
    return read_excel_flexible(path)


# Tabelas esperadas no processo. CL30N, MARA, MARC e MBEW são a espinha dorsal;
# TEXTOS, DCB_ANVISA e RELATORIO_CH enriquecem a análise; MARD fica como
# diagnóstico para evolução futura, mas não entra no resultado consolidado atual.
TABLE_NAMES = ["CL30N", "MARA", "MARC", "MBEW", "TEXTOS", "DCB_ANVISA", "ZAUSPMAT", "MARD", "RELATORIO_CH"]
REQUIRED_TABLES = ["CL30N", "MARA", "MARC", "MBEW"]
OPTIONAL_TABLES = ["TEXTOS", "DCB_ANVISA", "ZAUSPMAT", "MARD", "RELATORIO_CH"]
TABLE_FILE_PATTERNS = {
    "CL30N": ["CL30N*.xlsx", "CL30N*.xlsm", "CL30N*.xls", "CL30N*.csv"],
    "MARA": ["MARA*.xlsx", "MARA*.xlsm", "MARA*.xls", "MARA*.csv"],
    "MARC": ["MARC*.xlsx", "MARC*.xlsm", "MARC*.xls", "MARC*.csv"],
    "MBEW": ["MBEW*.xlsx", "MBEW*.xlsm", "MBEW*.xls", "MBEW*.csv"],
    "TEXTOS": ["ZSD014*.xlsx", "ZSD014*.xlsm", "ZSD014*.xls", "ZSD014*.csv", "TEXTOS*.xlsx", "TEXTOS*.xlsm", "TEXTOS*.xls", "TEXTOS*.csv"],
    "DCB_ANVISA": [
        "DCB_ANVISA*.xlsx", "DCB ANVISA*.xlsx", "DCB*.xlsx", "DCB*.xlsm", "DCB*.xls", "DCB*.csv",
        "*Lista*DCB*.xlsx", "*Lista*DCB*.xlsm", "*Lista*DCB*.xls", "*Lista*DCB*.csv",
        "*DCB*consolidada*.xlsx", "*DCB*consolidada*.xlsm", "*DCB*consolidada*.xls", "*DCB*consolidada*.csv",
    ],
    "ZAUSPMAT": ["ZAUSPMAT*.xlsx", "ZAUSPMAT*.xlsm", "ZAUSPMAT*.xls", "ZAUSPMAT*.csv", "Z*AUSPMAT*.xlsx", "Z*AUSPMAT*.xlsm", "Z*AUSPMAT*.xls", "Z*AUSPMAT*.csv"],
    "MARD": ["MARD*.xlsx", "MARD*.xlsm", "MARD*.xls", "MARD*.csv"],
    "RELATORIO_CH": [
        "Relatorio_LIBBS*.xlsx", "Relatorio_LIBBS*.xlsm", "Relatorio_LIBBS*.xls", "Relatorio_LIBBS*.csv",
        "Relatório_LIBBS*.xlsx", "Relatório_LIBBS*.xlsm", "Relatório_LIBBS*.xls", "Relatório_LIBBS*.csv",
        "RELATORIO*.xlsx", "RELATORIO*.xlsm", "RELATORIO*.xls", "RELATORIO*.csv",
        "RELATÓRIO*.xlsx", "RELATÓRIO*.xlsm", "RELATÓRIO*.xls", "RELATÓRIO*.csv",
    ],
}


def file_mtime_display(path: Optional[Path]) -> str:
    """Formata a data de atualização do arquivo para mostrar no resumo de carga."""
    if not path:
        return ""
    try:
        return datetime.fromtimestamp(path.stat().st_mtime).strftime("%d/%m/%Y %H:%M")
    except Exception:
        return ""


def find_latest_table_files(folder: Path) -> Tuple[List[Path], List[str]]:
    """Localiza os arquivos mais recentes de cada tabela em uma pasta sincronizada.

    A lógica é simples de propósito: se houver várias versões na pasta, usa a
    mais recente pelo horário do arquivo. Isso combina bem com SharePoint/OneDrive
    sincronizado e evita o usuário escolher quatro arquivos toda vez.
    """
    found: List[Path] = []
    missing: List[str] = []

    for table in REQUIRED_TABLES:
        candidates: List[Path] = []
        for pattern in TABLE_FILE_PATTERNS.get(table, []):
            candidates.extend(folder.glob(pattern))
            candidates.extend(folder.glob(pattern.lower()))
            candidates.extend(folder.glob(pattern.upper()))
        candidates = [
            c for c in candidates
            if c.is_file() and not c.name.startswith("~$") and c.suffix.lower() in {".xlsx", ".xlsm", ".xls", ".csv"}
        ]
        candidates = list({c.resolve(): c for c in candidates}.values())
        if not candidates:
            missing.append(table)
            continue
        candidates.sort(key=lambda c: c.stat().st_mtime, reverse=True)
        found.append(candidates[0])

    # Tabelas opcionais; TEXTOS aprimora a pesquisa livre, DCB_ANVISA valida
    # CAS/DCB, ZAUSPMAT complementa lacunas da CL30N e RELATORIO_CH pode ter vários arquivos trimestrais. Para o
    # relatório CH carregamos todos os arquivos encontrados, inclusive dentro da
    # subpasta RELATORIO, porque a história do material pode estar em outro trimestre.
    for optional_table in OPTIONAL_TABLES:
        candidates: List[Path] = []
        search_folders = [folder]
        if optional_table == "RELATORIO_CH":
            search_folders += [
                folder / "RELATORIO",
                folder / "Relatorios",
                folder / "Relatórios",
                folder / "RELATÓRIO",
            ]
        for search_folder in search_folders:
            if not search_folder.exists() or not search_folder.is_dir():
                continue
            for pattern in TABLE_FILE_PATTERNS.get(optional_table, []):
                candidates.extend(search_folder.glob(pattern))
                candidates.extend(search_folder.glob(pattern.lower()))
                candidates.extend(search_folder.glob(pattern.upper()))
        candidates = [
            c for c in candidates
            if c.is_file() and not c.name.startswith("~$") and c.suffix.lower() in {".xlsx", ".xlsm", ".xls", ".csv"}
        ]
        if candidates:
            candidates = list({c.resolve(): c for c in candidates}.values())
            candidates.sort(key=lambda c: c.stat().st_mtime, reverse=True)
            if optional_table == "RELATORIO_CH":
                found.extend(candidates)
            else:
                found.append(candidates[0])

    return found, missing


def detect_table_kind(path: Path, df: pd.DataFrame) -> Optional[str]:
    """Descobre que tipo de planilha foi carregada pelo nome do arquivo e colunas."""
    name = path.stem.upper()
    if "RELATORIO_LIBBS" in name or "RELATÓRIO_LIBBS" in name:
        return "RELATORIO_CH"
    for table in TABLE_NAMES:
        if table in name:
            return table

    if has_any_norm_col(df, ["Código Solicitação", "Codigo Solicitacao"]) and has_any_norm_col(df, ["CENTRO (PLANTA)", "Centro Planta"]) and has_any_norm_col(df, ["Código Material", "Codigo Material"]):
        return "RELATORIO_CH"

    if "DCB" in name and "CL30N" not in name:
        return "DCB_ANVISA"
    if has_any_norm_col(df, ["Nº DCB", "N DCB", "DENOMINAÇÃO COMUM BRASILEIRA", "Denominacao Comum Brasileira", "Nº CAS", "CLASSIFICAÇÃO"]):
        return "DCB_ANVISA"

    if "ZSD014" in name or has_any_norm_col(df, ["Texto QM", "Texto de SD", "Texto pedido compras", "Texto pedido compra", "Descrição material"]):
        if has_any_norm_col(df, ["Texto QM", "Texto de SD", "Texto pedido compras", "Texto pedido compra"]):
            return "TEXTOS"

    if has_any_norm_col(df, ["MAT_NR_CAS", "MAT_NR_DCB", "MAT_CONTR_LISTA", "MAT_CONTROLADO", "MAT_TIPO_FISCALIZACAO", "MAT_GGREM", "MAT_NOME_GENERICO", "MAT_APRESENTACAO", "ESTADOFISICO", "MAT_FORMA_FARMACEUTICA", "MAT_LIMS", "PROPAGADO"]):
        return "ZAUSPMAT"

    if has_any_norm_col(df, ["Número CAS", "Numero CAS", "Número DCB", "Numero DCB", "Material Controlado", "Tipo Fiscalização", "Objeto"]):
        return "CL30N"
    if has_col(df, ["MATNR"]) and has_col(df, ["MTART"]):
        return "MARA"
    if has_col(df, ["MATNR"]) and has_col(df, ["BWKEY"]) and has_any_norm_col(df, ["MTUSE", "MTORG"]):
        return "MBEW"
    if has_col(df, ["MATNR"]) and has_col(df, ["WERKS"]) and has_any_norm_col(df, ["STEUC", "NCM"]):
        return "MARC"
    if has_col(df, ["MATNR"]) and has_col(df, ["WERKS"]) and has_col(df, ["LGORT"]):
        return "MARD"
    return None


# =========================================================
# Parse das tabelas
# =========================================================
#
# Parser é o ponto onde cada exportação SAP vira uma tabela "limpa" do DataChem.
# Daqui para frente o resto do programa trabalha com nomes padronizados, como
# CODIGO_MATERIAL, CENTRO, NCM, CAS, DCB e TEXTO_CONSOLIDADO.


@dataclass
class LoadedTable:
    """Guarda a planilha original, a versão tratada e o diagnóstico de colunas detectadas."""
    path: Optional[Path]
    raw: Optional[pd.DataFrame]
    parsed: Optional[pd.DataFrame]
    detected: str


def empty_loaded() -> LoadedTable:
    """Cria o estado padrão de uma tabela ainda não carregada."""
    return LoadedTable(path=None, raw=None, parsed=None, detected="Não carregado")


def apply_material_type_filter_to_loaded_tables(tables: Dict[str, LoadedTable]) -> str:
    """Filtra as bases carregadas pelos tipos permitidos na MARA-MTART.

    A MARA é a referência do tipo de material. Depois de identificar quais
    materiais pertencem aos tipos permitidos, o DataChem reduz as demais tabelas
    por MATNR_KEY. Isso não altera os arquivos originais nem o cache; apenas
    reduz o volume usado na sessão atual do programa.
    """
    allowed = allowed_material_type_codes()
    if not allowed:
        return ""

    mara_state = tables.get("MARA")
    mara = mara_state.parsed if mara_state is not None else None
    if mara is None or mara.empty:
        return "Filtro de tipos não aplicado: MARA não carregada."
    if "MATNR_KEY" not in mara.columns or "TIPO_MATERIAL" not in mara.columns:
        return "Filtro de tipos não aplicado: MARA sem MATNR_KEY ou TIPO_MATERIAL."

    mara_tmp = mara.copy()
    tipo_norm = mara_tmp["TIPO_MATERIAL"].map(normalize_material_type_code)
    allowed_keys = set(
        mara_tmp.loc[tipo_norm.isin(allowed), "MATNR_KEY"]
        .fillna("")
        .astype(str)
        .map(clean_display)
    )
    allowed_keys.discard("")

    before_mara_materials = mara_tmp["MATNR_KEY"].replace("", pd.NA).dropna().nunique()
    if not allowed_keys:
        return "Filtro de tipos aplicado, mas nenhum material da MARA pertence aos tipos permitidos."

    affected_parts: List[str] = []
    for table_name, state in list(tables.items()):
        parsed = state.parsed if state is not None else None
        if parsed is None or parsed.empty or "MATNR_KEY" not in parsed.columns:
            continue
        before_rows = len(parsed)
        filtered = parsed[
            parsed["MATNR_KEY"].fillna("").astype(str).map(clean_display).isin(allowed_keys)
        ].copy().fillna("")
        after_rows = len(filtered)
        if after_rows != before_rows:
            affected_parts.append(f"{table_name}: {before_rows:,}->{after_rows:,}".replace(",", "."))
        tables[table_name] = LoadedTable(
            path=state.path,
            raw=state.raw,
            parsed=filtered,
            detected=state.detected,
        )

    tipos_txt = ", ".join(sorted(allowed))
    after_mara_materials = len(allowed_keys)
    msg = (
        f"Filtro de tipos aplicado: {after_mara_materials:,}/{before_mara_materials:,} "
        f"material(is) mantido(s) pela MARA-MTART. Tipos: {tipos_txt}"
    ).replace(",", ".")
    if affected_parts:
        msg += "\nLinhas após filtro: " + " | ".join(affected_parts)
    return msg


def aggregate_first_non_empty(df: pd.DataFrame, key_cols: List[str]) -> pd.DataFrame:
    """Agrupa linhas duplicadas mantendo o primeiro valor útil de cada campo."""
    if df.empty:
        return df
    value_cols = [c for c in df.columns if c not in key_cols]

    def first_non_empty(series: pd.Series) -> str:
        for value in series.tolist():
            if not is_blank(value):
                return clean_display(value)
        return ""

    return df.groupby(key_cols, dropna=False, as_index=False).agg({col: first_non_empty for col in value_cols})


def aggregate_cl30n_values(df: pd.DataFrame, key_cols: List[str]) -> pd.DataFrame:
    """Agrega CL30N preservando valores múltiplos por material.

    Otimizado para exports grandes: só aplica groupby nas chaves realmente
    duplicadas. Quando a CL30N exportar mais de uma valoração da mesma
    característica em linhas separadas, consolida em uma célula com " | ".
    """
    if df.empty:
        return df

    duplicated = df.duplicated(subset=key_cols, keep=False)
    if not duplicated.any():
        return df

    singles = df.loc[~duplicated].copy()
    dups = df.loc[duplicated].copy()
    value_cols = [c for c in dups.columns if c not in key_cols]
    multi_cols = {
        "FISCALIZACAO",
        "LISTA_CONTROLE_PORTARIA",
        "CONTROLADO",
        "CONTROLADO_ORIGINAL",
        "CAS",
        "DCB",
        "NOME_FABRICANTE",
        "PUREZA",
        "APRESENTACAO",
        "INGREDIENTES",
        "TIPO_REGISTRO",
        "ESTRUTURA_MOLECULAR",
        "SOLICITACAO_PADRONIZACAO",
    }

    def first_non_empty(series: pd.Series) -> str:
        for value in series.tolist():
            if not is_blank(value):
                return clean_display(value)
        return ""

    agg: Dict[str, Any] = {}
    for col in value_cols:
        if col == "FISCALIZACAO":
            agg[col] = lambda s: join_unique_normalized(s.tolist(), normalize_fiscalizacao)
        elif col == "LISTA_CONTROLE_PORTARIA":
            agg[col] = lambda s: join_unique_normalized(s.tolist(), normalize_lista_portaria)
        elif col in multi_cols:
            agg[col] = lambda s: join_unique_values(s.tolist())
        else:
            agg[col] = first_non_empty

    combined = dups.groupby(key_cols, dropna=False, as_index=False).agg(agg)
    return pd.concat([singles, combined], ignore_index=True)


def parse_cl30n(df: pd.DataFrame) -> Tuple[pd.DataFrame, str]:
    """Extrai da CL30N o núcleo químico/regulatório usado na busca.

    A CL30N é a porta de entrada do programa: é dela que vêm CAS, DCB, classe,
    controle e fiscalização. O parser também tenta sobreviver a exports sem
    cabeçalho real, usando heurística por conteúdo quando necessário.
    """
    material_col = find_col_or_position(df, ["Objeto", "MATNR", "MATERIAL", "Código Material", "Codigo Material", "COL_00"], fallback_position=0)
    denominacao_col = find_col_or_position(df, ["Denominação", "Denominacao", "Descrição", "Descricao", "Nome do Material", "COL_02"], fallback_position=2)
    classe_col = find_col_or_position(df, ["Classe", "Class", "COL_03"], fallback_position=3)
    lista_portaria_col = find_col_or_position(df, ["Lista Controle Portaria", "Lista Portaria", "Portaria", "COL_05"], fallback_position=5)
    material_controlado_col = find_col_or_position(df, ["Material Controlado", "Controlado", "COL_07"], fallback_position=7)
    cas_col = find_col_or_position(df, ["Número CAS", "Numero CAS", "N CAS", "N° CAS", "CAS", "CAS Number", "COL_09"], fallback_position=9)
    dcb_col = find_col_or_position(df, ["Número DCB", "Numero DCB", "DCB", "COL_10"], fallback_position=10)
    tipo_fiscalizacao_col = find_col_or_position(df, ["Tipo Fiscalização", "Tipo Fiscalizacao", "Fiscalização", "Fiscalizacao", "COL_11"], fallback_position=11)
    nome_material_col = find_col_or_position(df, ["Nome do Material", "Nome Material", "Material", "COL_17"], fallback_position=17)

    # Quando a CL30N vem sem cabeçalho real, o SAP exporta como COL_00, COL_01...
    # e a posição das características pode variar. Nestes casos usamos heurística
    # por conteúdo para evitar mapear descrição como "Controlado" ou classe como portaria.
    cols_are_generic = all(str(c).startswith("COL_") for c in list(df.columns)[: min(8, len(df.columns))])
    if cols_are_generic:
        cols = list(df.columns)
        sample_df = df.head(5000)

        def best_col_by_score(score_func) -> Optional[str]:
            best_col = None
            best_score = 0
            for c in cols:
                try:
                    score = int(sample_df[c].map(score_func).sum())
                except Exception:
                    score = 0
                if score > best_score:
                    best_score = score
                    best_col = c
            return best_col if best_score > 0 else None

        material_col = cols[0] if len(cols) > 0 else material_col
        controlado_guess = best_col_by_score(lambda v: "CONTROLADO" in normalize_dcb(v))
        cas_guess = best_col_by_score(lambda v: bool(re.search(r"\b\d{2,7}-\d{2}-\d\b", clean_display(v))))
        fiscal_guess = best_col_by_score(lambda v: any(tok in normalize_dcb(v) for tok in ["POLICIA", "EXERCITO", "VIGILANCIA", "ANVISA", "MAPA"]))
        classe_guess = best_col_by_score(lambda v: normalize_dcb(v).startswith("MAT_GERAL") or normalize_dcb(v).startswith("MAT "))
        lista_guess = best_col_by_score(lambda v: any(tok in normalize_dcb(v) for tok in ["SUBST", "ENTORP", "PSICOT", "RETINO", "IMUNOSSUP", "ANTI RETRO", "NAO APLICAVEL", "OUTRAS SUBST"]))

        # Descrição: maior texto de negócio, ignorando classe, controle, CAS/DCB e fiscalização.
        excluded = {c for c in [material_col, controlado_guess, cas_guess, fiscal_guess, classe_guess, lista_guess] if c}
        desc_scores = {}
        for c in cols:
            if c in excluded:
                continue
            s = sample_df[c].map(clean_display)
            non = s[s.astype(str).str.strip().ne("")]
            if non.empty:
                continue
            avg_len = non.head(2000).map(len).mean()
            count = len(non)
            desc_scores[c] = avg_len + min(count / max(1, len(sample_df)) * 20, 20)
        if desc_scores:
            denominacao_col = max(desc_scores, key=desc_scores.get)

        if classe_guess:
            classe_col = classe_guess
        if lista_guess:
            lista_portaria_col = lista_guess
        if controlado_guess:
            material_controlado_col = controlado_guess
        if cas_guess:
            cas_col = cas_guess
        if fiscal_guess:
            tipo_fiscalizacao_col = fiscal_guess
        # Em exports CL30N sem cabeçalho, DCB costuma ficar imediatamente após CAS.
        if cas_col and str(cas_col).startswith("COL_"):
            try:
                idx = int(str(cas_col).split("_")[-1]) + 1
                if idx < len(cols):
                    dcb_col = cols[idx]
            except Exception:
                pass
        nome_material_col = denominacao_col

    # Campos opcionais usados para validar se há dados mínimos para apoio à análise de NCM.
    # Não usa posição fixa para evitar mapear coluna errada quando o export da CL30N muda.
    fabricante_col = find_col(df, ["Nome Fabricante", "Nome do Fabricante", "Fabricante", "Manufacturer", "Fornecedor/Fabricante"])
    estrutura_col = find_col(df, ["Estrutura molecular", "Estrutura Molecular", "Estrutura", "Fórmula estrutural", "Formula estrutural", "Formula estrutural molecular"])
    ingredientes_col = find_col(df, ["Ingredientes", "Composição", "Composicao", "Ativo(s) farmacêutico(s)", "Ativos farmacêuticos", "Ativos farmaceuticos", "Ingrediente ativo", "Principio ativo", "Princípio ativo"])
    tipo_registro_col = find_col(df, ["Tipo de registro", "Tipo Registro", "Registro Anvisa", "Classificação registro Anvisa", "Classificacao registro Anvisa", "Classe registro Anvisa"])
    pureza_col = find_col(df, ["Pureza", "Teor", "Concentração", "Concentracao", "Concentração/Pureza", "Concentracao/Pureza"])
    apresentacao_col = find_col(df, ["Apresentação", "Apresentacao", "Forma Farmacêutica", "Forma Farmaceutica", "Estado Físico", "Estado Fisico"])
    solicitacao_col = find_col(
        df,
        [
            "Número da solicitação de padronização considerada",
            "Numero da solicitacao de padronizacao considerada",
            "Solicitação de padronização considerada",
            "Solicitacao de padronizacao considerada",
            "Nº Solicitação",
            "N Solicitação",
            "Solicitação",
            "Solicitacao",
            "Webformat",
            "Número Solicitação",
            "Numero Solicitacao",
        ],
    )

    out = pd.DataFrame(index=df.index)
    out["MATNR_KEY"] = df[material_col].map(strip_material_key) if material_col else ""
    out["CODIGO_MATERIAL"] = df[material_col].map(strip_material_key) if material_col else ""
    out["DENOMINACAO_CL30N"] = df[denominacao_col].map(clean_display) if denominacao_col else ""
    out["CLASSE_CL30N"] = df[classe_col].map(clean_display) if classe_col else ""
    out["LISTA_CONTROLE_PORTARIA"] = df[lista_portaria_col].map(normalize_lista_portaria) if lista_portaria_col else ""
    if material_controlado_col:
        lista_series = df[lista_portaria_col] if lista_portaria_col else pd.Series([""] * len(df), index=df.index)
        out["CONTROLADO"] = [normalize_controlado(a, b) for a, b in zip(df[material_controlado_col].tolist(), lista_series.tolist())]
        out["CONTROLADO_ORIGINAL"] = df[material_controlado_col].map(clean_display)
    else:
        out["CONTROLADO"] = ""
        out["CONTROLADO_ORIGINAL"] = ""
    out["FISCALIZACAO"] = df[tipo_fiscalizacao_col].map(normalize_fiscalizacao) if tipo_fiscalizacao_col else ""
    out["CAS"] = df[cas_col].map(clean_display) if cas_col else ""
    out["DCB"] = df[dcb_col].map(clean_display) if dcb_col else ""
    out["NOME_CL30N"] = df[nome_material_col].map(clean_display) if nome_material_col else ""
    out["NOME_FABRICANTE"] = df[fabricante_col].map(clean_display) if fabricante_col else ""
    out["ESTRUTURA_MOLECULAR"] = df[estrutura_col].map(clean_display) if estrutura_col else ""
    out["INGREDIENTES"] = df[ingredientes_col].map(clean_display) if ingredientes_col else ""
    out["TIPO_REGISTRO"] = df[tipo_registro_col].map(clean_display) if tipo_registro_col else ""
    out["PUREZA"] = df[pureza_col].map(clean_display) if pureza_col else ""
    out["APRESENTACAO"] = df[apresentacao_col].map(clean_display) if apresentacao_col else ""
    out["SOLICITACAO_PADRONIZACAO"] = df[solicitacao_col].map(clean_display) if solicitacao_col else ""
    out["CAS_NORM"] = out["CAS"].map(normalize_cas)
    out["DCB_NORM"] = out["DCB"].map(normalize_dcb)

    # Alguns exports da classificação SAP podem trazer múltiplas valorações
    # em linhas de continuação, com o Objeto/Material em branco. Herdamos o
    # material da linha anterior para consolidar fiscalização/lista/portaria.
    interesting_cols = [
        "LISTA_CONTROLE_PORTARIA", "FISCALIZACAO", "CONTROLADO", "CONTROLADO_ORIGINAL",
        "CAS", "DCB", "NOME_FABRICANTE", "PUREZA", "INGREDIENTES",
        "TIPO_REGISTRO", "ESTRUTURA_MOLECULAR", "APRESENTACAO", "SOLICITACAO_PADRONIZACAO",
    ]
    interesting_cols = [c for c in interesting_cols if c in out.columns]
    if interesting_cols:
        blank_material = out["MATNR_KEY"].astype(str).str.strip().eq("")
        has_class_value = out[interesting_cols].apply(lambda r: any(has_value(v) for v in r), axis=1)
        continuation_mask = blank_material & has_class_value
        if continuation_mask.any():
            for col in ["MATNR_KEY", "CODIGO_MATERIAL", "DENOMINACAO_CL30N", "CLASSE_CL30N", "NOME_CL30N"]:
                if col in out.columns:
                    inherited = out[col].replace("", pd.NA).ffill().fillna("")
                    out.loc[continuation_mask, col] = inherited.loc[continuation_mask]

    out = out[out["MATNR_KEY"].astype(str).str.strip().ne("")].copy()
    out = out[~out["MATNR_KEY"].astype(str).str.upper().isin({"MATNR", "MATERIAL", "CODIGO MATERIAL", "OBJETO"})].copy()

    if not out.empty:
        out = aggregate_cl30n_values(out, key_cols=["MATNR_KEY"])

    detected = " | ".join(
        [
            f"Material: {material_col or 'não identificado'}",
            f"Denominação: {denominacao_col or 'não identificado'}",
            f"Classe: {classe_col or 'não identificado'}",
            f"Lista Controle Portaria: {lista_portaria_col or 'não identificado'}",
            f"Material Controlado: {material_controlado_col or 'não identificado'}",
            f"Tipo Fiscalização: {tipo_fiscalizacao_col or 'não identificado'}",
            f"CAS: {cas_col or 'não identificado'}",
            f"DCB: {dcb_col or 'não identificado'}",
            f"Fabricante: {fabricante_col or 'não identificado'}",
            f"Estrutura molecular: {estrutura_col or 'não identificado'}",
            f"Ingredientes: {ingredientes_col or 'não identificado'}",
            f"Tipo registro: {tipo_registro_col or 'não identificado'}",
            f"Pureza: {pureza_col or 'não identificado'}",
            f"Apresentação/concentração: {apresentacao_col or 'não identificado'}",
            f"Solicitação padronização: {solicitacao_col or 'não identificado'}",
        ]
    )
    return out.fillna(""), detected


def parse_mara(df: pd.DataFrame) -> Tuple[pd.DataFrame, str]:
    """Extrai dados gerais do material vindos da MARA.

    A MARA complementa a CL30N com tipo de material, texto breve, status e
    unidade de medida. Ela é a base para deixar o resultado legível ao analista.
    """
    material_col = find_col(df, ["MATNR", "MATERIAL", "Código Material", "Codigo Material", "MARA-MATNR"])
    tipo_col = find_col(df, ["MTART", "Tipo Material", "Tipo de Material", "MARA-MTART"])
    nome_col = find_col(
        df,
        [
            "Texto breve material",
            "Texto breve material.1",
            "MAKTX",
            "Texto breve",
            "Descrição Material",
            "Descricao Material",
            "Nome Material",
            "Nome do Material",
            "Material Description",
        ],
    )
    status_col = find_col(df, ["MSTAE", "Status Material", "MARA-MSTAE"])
    data_criacao_col = find_col(
        df,
        [
            "ERSDA",
            "MARA-ERSDA",
            "Criado em",
            "Data criação",
            "Data criacao",
            "Criado",
            "Created On",
        ],
    )
    unidade_col = find_col(
        df,
        [
            "MEINS",
            "Unidade de medida",
            "Unidade de medida básica",
            "Unidade de medida basica",
            "UMB",
            "UM Básica",
            "UM Basica",
            "Base Unit of Measure",
            "MARA-MEINS",
        ],
    )

    out = pd.DataFrame(index=df.index)
    out["MATNR_KEY"] = df[material_col].map(strip_material_key) if material_col else ""
    out["CODIGO_MATERIAL_MARA"] = df[material_col].map(strip_material_key) if material_col else ""
    out["TIPO_MATERIAL"] = df[tipo_col].map(clean_display) if tipo_col else ""
    out["NOME_MATERIAL_MARA"] = df[nome_col].map(clean_display) if nome_col else ""
    out["STATUS_MATERIAL"] = df[status_col].map(clean_display) if status_col else ""
    out["DATA_CADASTRO_SAP"] = df[data_criacao_col].map(clean_display) if data_criacao_col else ""
    # A MARA pode vir em formato brasileiro (dd/mm/aaaa) ou ISO do SAP/Excel
    # (aaaa-mm-dd hh:mm:ss). Separar os dois formatos evita o aviso do pandas e
    # mantém a data de criação confiável para comparar com o histórico CH.
    data_text = out["DATA_CADASTRO_SAP"].fillna("").astype(str).str.strip()
    iso_mask = data_text.str.match(r"^\d{4}-\d{2}-\d{2}", na=False)
    datas_cadastro = pd.Series(pd.NaT, index=out.index, dtype="datetime64[ns]")
    if iso_mask.any():
        datas_cadastro.loc[iso_mask] = pd.to_datetime(data_text.loc[iso_mask], errors="coerce")
    if (~iso_mask).any():
        datas_cadastro.loc[~iso_mask] = pd.to_datetime(data_text.loc[~iso_mask], errors="coerce", dayfirst=True)
    out["DATA_CADASTRO_SAP_SORT"] = datas_cadastro.dt.strftime("%Y%m%d%H%M%S").fillna("")
    out["UNIDADE_MEDIDA"] = df[unidade_col].map(clean_display) if unidade_col else ""

    out = out[out["MATNR_KEY"].astype(str).str.strip().ne("")].copy()
    out = out[~out["MATNR_KEY"].astype(str).str.upper().isin({"MATNR", "MATERIAL", "CODIGO MATERIAL"})].copy()
    if not out.empty:
        out = aggregate_first_non_empty(out, key_cols=["MATNR_KEY"])

    detected = " | ".join(
        [
            f"Material: {material_col or 'não identificado'}",
            f"Tipo: {tipo_col or 'não identificado'}",
            f"Nome: {nome_col or 'não identificado'}",
            f"Status: {status_col or 'não identificado'}",
            f"Data cadastro SAP: {data_criacao_col or 'não identificado'}",
            f"Unidade medida: {unidade_col or 'não identificado'}",
        ]
    )
    return out.fillna(""), detected


def parse_marc(df: pd.DataFrame) -> Tuple[pd.DataFrame, str]:
    """Extrai centro e NCM/STEUC da MARC.

    O NCM deve ser consistente entre centros para o mesmo material. Por isso a
    MARC também alimenta a regra de alerta de NCM divergente.
    """
    material_col = find_col(df, ["MATNR", "MATERIAL", "Código Material", "Codigo Material", "MARC-MATNR"])
    centro_col = find_col(df, ["WERKS", "Centro", "Planta", "Plant", "MARC-WERKS"])
    ncm_col = find_col(df, ["STEUC", "NCM", "MARC-STEUC", "Classificação Fiscal", "Classificacao Fiscal", "Código NCM", "Codigo NCM"])

    out = pd.DataFrame(index=df.index)
    out["MATNR_KEY"] = df[material_col].map(strip_material_key) if material_col else ""
    out["CENTRO"] = df[centro_col].map(center4) if centro_col else ""
    out["NCM"] = df[ncm_col].map(normalize_ncm) if ncm_col else ""
    out["ORIGEM_CENTRO_MARC"] = "MARC"

    out = out[out["MATNR_KEY"].astype(str).str.strip().ne("")].copy()
    out = out[out["CENTRO"].astype(str).str.strip().ne("")].copy()
    out = out.drop_duplicates(subset=["MATNR_KEY", "CENTRO", "NCM"])
    if not out.empty:
        out = aggregate_first_non_empty(out, key_cols=["MATNR_KEY", "CENTRO"])

    detected = " | ".join(
        [
            f"Material: {material_col or 'não identificado'}",
            f"Centro: {centro_col or 'não identificado'}",
            f"NCM/STEUC: {ncm_col or 'não identificado'}",
        ]
    )
    return out.fillna(""), detected


def parse_mbew(df: pd.DataFrame) -> Tuple[pd.DataFrame, str]:
    """Extrai utilização e origem por centro a partir da MBEW.

    Esses campos ajudam a entender o uso/origem do material e também indicam se
    o material existe em centros que talvez não tenham aparecido na MARC anexada.
    """
    material_col = find_col(df, ["MATNR", "MATERIAL", "Código Material", "Codigo Material", "MBEW-MATNR"])
    centro_col = find_col(df, ["BWKEY", "Centro", "Centro Avaliação", "Centro de Avaliação", "Valuation Area", "MBEW-BWKEY"])
    mtuse_col = find_col(df, ["MTUSE", "Utilização", "Utilizacao", "Utilização Material", "Utilizacao Material", "MBEW-MTUSE"])
    mtorg_col = find_col(df, ["MTORG", "Origem", "Origem Material", "Origem de Material", "MBEW-MTORG"])

    out = pd.DataFrame(index=df.index)
    out["MATNR_KEY"] = df[material_col].map(strip_material_key) if material_col else ""
    out["CENTRO"] = df[centro_col].map(center4) if centro_col else ""
    out["MTUSE"] = df[mtuse_col].map(clean_display) if mtuse_col else ""
    out["MTORG"] = df[mtorg_col].map(clean_display) if mtorg_col else ""
    out["ORIGEM_CENTRO_MBEW"] = "MBEW"

    out = out[out["MATNR_KEY"].astype(str).str.strip().ne("")].copy()
    out = out[out["CENTRO"].astype(str).str.strip().ne("")].copy()
    out = out.drop_duplicates(subset=["MATNR_KEY", "CENTRO", "MTUSE", "MTORG"])
    if not out.empty:
        out = aggregate_first_non_empty(out, key_cols=["MATNR_KEY", "CENTRO"])

    detected = " | ".join(
        [
            f"Material: {material_col or 'não identificado'}",
            f"Centro/BWKEY: {centro_col or 'não identificado'}",
            f"Utilização/MTUSE: {mtuse_col or 'não identificado'}",
            f"Origem/MTORG: {mtorg_col or 'não identificado'}",
        ]
    )
    return out.fillna(""), detected


def parse_textos(df: pd.DataFrame) -> Tuple[pd.DataFrame, str]:
    """Lê planilha de textos SAP, como ZSD014.

    A planilha pode trazer textos de SD, pedido de compras e QM. Esses textos
    não poluem a tela principal, mas entram na pesquisa Texto/SKU e aparecem
    no duplo clique/detalhe técnico.
    """
    material_col = find_col(df, ["Material", "MATNR", "Código Material", "Codigo Material", "SKU"])
    descricao_col = find_col(df, ["Descrição material", "Descricao material", "Descrição", "Descricao", "Texto breve material", "Nome do Material"])
    unidade_col = find_col(df, ["Un.medida", "Unidade de medida", "Unidade medida", "MEINS", "UMB"])
    texto_col = find_col(df, ["Texto", "Texto geral", "Texto material"])
    texto_qm_col = find_col(df, ["Texto QM", "Texto de QM", "QM"])
    texto_sd_col = find_col(df, ["Texto de SD", "Texto SD", "SD"])
    texto_pc_col = find_col(df, ["Texto pedido compras", "Texto pedido compra", "Texto de pedido de compras", "Texto de compras", "Pedido compras"])

    out = pd.DataFrame(index=df.index)
    out["MATNR_KEY"] = df[material_col].map(strip_material_key) if material_col else ""
    out["DESCRICAO_TEXTOS"] = df[descricao_col].map(clean_display) if descricao_col else ""
    out["UNIDADE_TEXTOS"] = df[unidade_col].map(clean_display) if unidade_col else ""
    out["TEXTO_GERAL"] = df[texto_col].map(clean_display) if texto_col else ""
    out["TEXTO_QM"] = df[texto_qm_col].map(clean_display) if texto_qm_col else ""
    out["TEXTO_SD"] = df[texto_sd_col].map(clean_display) if texto_sd_col else ""
    out["TEXTO_PEDIDO_COMPRAS"] = df[texto_pc_col].map(clean_display) if texto_pc_col else ""

    out = out[out["MATNR_KEY"].astype(str).str.strip().ne("")].copy()
    out = out[~out["MATNR_KEY"].astype(str).str.upper().isin({"MATNR", "MATERIAL", "CODIGO MATERIAL", "SKU"})].copy()

    if not out.empty:
        multi_cols = ["DESCRICAO_TEXTOS", "UNIDADE_TEXTOS", "TEXTO_GERAL", "TEXTO_QM", "TEXTO_SD", "TEXTO_PEDIDO_COMPRAS"]
        out = out.groupby(["MATNR_KEY"], dropna=False, as_index=False).agg({col: lambda s: join_unique_values(s.tolist()) for col in multi_cols})
        out["TEXTO_CONSOLIDADO"] = out[["DESCRICAO_TEXTOS", "TEXTO_GERAL", "TEXTO_QM", "TEXTO_SD", "TEXTO_PEDIDO_COMPRAS"]].fillna("").astype(str).agg(" | ".join, axis=1)
        out["TEXTO_CONSOLIDADO"] = out["TEXTO_CONSOLIDADO"].map(lambda v: join_unique_values([p for p in str(v).split(" | ") if clean_display(p)]))

    detected = " | ".join(
        [
            f"Material: {material_col or 'não identificado'}",
            f"Descrição material: {descricao_col or 'não identificado'}",
            f"Unidade: {unidade_col or 'não identificado'}",
            f"Texto geral: {texto_col or 'não identificado'}",
            f"Texto QM: {texto_qm_col or 'não identificado'}",
            f"Texto SD: {texto_sd_col or 'não identificado'}",
            f"Texto pedido compras: {texto_pc_col or 'não identificado'}",
        ]
    )
    return out.fillna(""), detected


def parse_dcb_anvisa(df: pd.DataFrame) -> Tuple[pd.DataFrame, str]:
    """Lê a lista consolidada DCB Anvisa como referência local.

    A planilha oficial costuma vir com uma linha de título antes do cabeçalho.
    Por isso o parser tenta localizar a linha que contém Nº DCB, Denominação
    Comum Brasileira, Nº CAS, Classificação e Histórico, mesmo quando a leitura
    flexível gerou colunas genéricas COL_00, COL_01...
    """
    work = df.copy() if df is not None else pd.DataFrame()
    if work.empty:
        return pd.DataFrame(columns=[
            "DCB_ANVISA_NUMERO", "DCB_ANVISA_DENOMINACAO", "DCB_ANVISA_CAS",
            "DCB_ANVISA_CLASSIFICACAO", "DCB_ANVISA_HISTORICO", "DCB_ANVISA_DCB_NORM", "DCB_ANVISA_CAS_NORM",
        ]), "Base vazia"

    # Se as colunas ainda estiverem genéricas, procura a linha real de cabeçalho.
    generic_cols = all(str(c).startswith("COL_") for c in list(work.columns)[: min(5, len(work.columns))])
    if generic_cols:
        header_idx: Optional[int] = None
        for idx in range(min(20, len(work))):
            tokens = {norm_col(v) for v in work.iloc[idx].tolist() if not is_blank(v)}
            if any(tok in tokens for tok in {"n dcb", "numero dcb", "nº dcb"}) and any("denominacao comum brasileira" in tok for tok in tokens):
                header_idx = idx
                break
        if header_idx is not None:
            header = [clean_display(v) if not is_blank(v) else f"COL_{i:02d}" for i, v in enumerate(work.iloc[header_idx].tolist())]
            work = work.iloc[header_idx + 1 :].copy().reset_index(drop=True)
            work.columns = make_unique_columns(header)

    numero_col = find_col(work, ["Nº DCB", "N DCB", "N° DCB", "Numero DCB", "Número DCB", "DCB"])
    denominacao_col = find_col(work, ["DENOMINAÇÃO COMUM BRASILEIRA", "Denominacao Comum Brasileira", "Denominação Comum Brasileira", "DCB Nome", "Nome DCB"])
    cas_col = find_col(work, ["Nº CAS", "N CAS", "N° CAS", "Numero CAS", "Número CAS", "CAS"])
    classificacao_col = find_col(work, ["CLASSIFICAÇÃO", "Classificacao", "Classificação"])
    historico_col = find_col(work, ["HISTÓRICO", "Historico", "Histórico"])

    out = pd.DataFrame(index=work.index)
    out["DCB_ANVISA_NUMERO"] = work[numero_col].map(clean_display) if numero_col else ""
    out["DCB_ANVISA_DENOMINACAO"] = work[denominacao_col].map(clean_display) if denominacao_col else ""
    out["DCB_ANVISA_CAS"] = work[cas_col].map(clean_display) if cas_col else ""
    out["DCB_ANVISA_CLASSIFICACAO"] = work[classificacao_col].map(clean_display) if classificacao_col else ""
    out["DCB_ANVISA_HISTORICO"] = work[historico_col].map(clean_display) if historico_col else ""
    out["DCB_ANVISA_DCB_NORM"] = out["DCB_ANVISA_DENOMINACAO"].map(normalize_dcb)
    out["DCB_ANVISA_CAS_NORM"] = out["DCB_ANVISA_CAS"].map(normalize_cas)

    out = out[
        out[["DCB_ANVISA_DENOMINACAO", "DCB_ANVISA_CAS"]]
        .fillna("")
        .astype(str)
        .agg("".join, axis=1)
        .str.strip()
        .ne("")
    ].copy()
    out = out.drop_duplicates(subset=["DCB_ANVISA_DCB_NORM", "DCB_ANVISA_CAS_NORM", "DCB_ANVISA_NUMERO"])

    detected = " | ".join([
        f"Nº DCB: {numero_col or 'não identificado'}",
        f"Denominação: {denominacao_col or 'não identificado'}",
        f"CAS: {cas_col or 'não identificado'}",
        f"Classificação: {classificacao_col or 'não identificado'}",
        f"Histórico: {historico_col or 'não identificado'}",
    ])
    return out.fillna(""), detected


def parse_relatorio_ch(df: pd.DataFrame) -> Tuple[pd.DataFrame, str]:
    """Lê o relatório CH usado pela governança para cadastro manual no SAP.

    A regra de negócio aqui é diferente das tabelas SAP: o relatório não é uma
    fotografia de uma transação, e sim um histórico de solicitações extraídas em
    janelas trimestrais. Por isso o programa aceita várias planilhas e usa este
    parser para padronizar material, solicitação e centro antes do cruzamento.
    """
    work = df.copy() if df is not None else pd.DataFrame()
    if work.empty:
        return pd.DataFrame(columns=["MATNR_KEY", "RELATORIO_CH_SOLICITACAO", "RELATORIO_CH_CENTRO"]), "Relatório CH vazio"

    # Alguns arquivos podem chegar sem o cabeçalho reconhecido pela leitura
    # flexível. Se isso acontecer, procura a linha que contém Código Solicitação,
    # Código Material e Centro (Planta), que são as três âncoras do relatório.
    generic_cols = all(str(c).startswith("COL_") for c in list(work.columns)[: min(5, len(work.columns))])
    if generic_cols:
        header_idx: Optional[int] = None
        for idx in range(min(20, len(work))):
            tokens = {norm_col(v) for v in work.iloc[idx].tolist() if not is_blank(v)}
            if {"codigo solicitacao", "codigo material"}.issubset(tokens) and any("centro" in token and "planta" in token for token in tokens):
                header_idx = idx
                break
        if header_idx is not None:
            header = [clean_display(v) if not is_blank(v) else f"COL_{i:02d}" for i, v in enumerate(work.iloc[header_idx].tolist())]
            work = work.iloc[header_idx + 1 :].copy().reset_index(drop=True)
            work.columns = make_unique_columns(header)

    solicitacao_col = find_col_or_position(work, ["Código Solicitação", "Codigo Solicitacao", "Solicitação", "Solicitacao"], fallback_position=0)
    data_col = find_col_or_position(work, ["Data Criação", "Data Criacao", "Data Solicitação", "Data Solicitacao"], fallback_position=1)
    descricao_col = find_col_or_position(work, ["Descrição", "Descricao"], fallback_position=2)
    dados_col = find_col_or_position(work, ["Dados Complementares"], fallback_position=3)
    workflow_col = find_col_or_position(work, ["Workflow"], fallback_position=4)
    status_col = find_col_or_position(work, ["Status"], fallback_position=5)
    responsavel_col = find_col_or_position(work, ["Responsável", "Responsavel"], fallback_position=7)
    material_col = find_col_or_position(work, ["Código Material", "Codigo Material", "Material"], fallback_position=8)
    caracteristicas_col = find_col_or_position(work, ["Características do item", "Caracteristicas do item"], fallback_position=9)
    material_controlado_col = find_col_or_position(work, ["Material controlado"], fallback_position=10)
    classificado_por_col = find_col_or_position(work, ["Classificado por"], fallback_position=11)
    ncm_col = find_col_or_position(work, ["NCM CH", "NCM"], fallback_position=12)
    centro_col = find_col_or_position(work, ["CENTRO (PLANTA)", "Centro Planta", "Planta"], fallback_position=17)
    tipo_material_col = find_col_or_position(work, ["TIPO DE MATERIAL", "Tipo de material"], fallback_position=18)
    grupo_mercadorias_col = find_col(work, ["GRUPO DE MERCADORIAS"])
    unidade_pedido_col = find_col(work, ["UNIDADE DE MEDIDA DO PEDIDO"])
    unidade_basica_col = find_col(work, ["UNIDADE DE MEDIDA BÁSICA", "UNIDADE DE MEDIDA BASICA"])
    utilizacao_col = find_col(work, ["UTILIZAÇÃO", "UTILIZACAO"])
    origem_col = find_col(work, ["ORIGEM DE MATERIAL", "ORIGEM DE MATERIAL.1"])
    condicao_armazenamento_col = find_col(work, ["CONDIÇÃO DE ARMAZENAMENTO", "CONDICAO DE ARMAZENAMENTO"])
    descricao_completa_col = find_col(work, ["DESCRIÇÃO COMPLETA", "DESCRICAO COMPLETA"])
    principio_ativo_col = find_col(work, ["PRINCIPIO ATIVO", "PRINCÍPIO ATIVO"])
    portaria_col = find_col(work, ["CONTROLADO PELA PORTARIA 344/98"])
    observacoes_col = find_col(work, ["OBSERVAÇÕES", "OBSERVACOES"])
    familia_col = find_col(work, ["FAMILIA - NOVA", "FAMÍLIA - NOVA"])
    grupo_col = find_col(work, ["GRUPO - NOVA"])
    subgrupo_col = find_col(work, ["SUBGRUPO - NOVA"])

    out = pd.DataFrame(index=work.index)
    out["MATNR_KEY"] = work[material_col].map(strip_material_key) if material_col else ""
    out["RELATORIO_CH_SOLICITACAO"] = work[solicitacao_col].map(clean_display) if solicitacao_col else ""
    out["RELATORIO_CH_DATA_CRIACAO"] = work[data_col].map(clean_display) if data_col else ""
    out["RELATORIO_CH_DESCRICAO"] = work[descricao_col].map(clean_display) if descricao_col else ""
    out["RELATORIO_CH_DADOS_COMPLEMENTARES"] = work[dados_col].map(clean_display) if dados_col else ""
    out["RELATORIO_CH_WORKFLOW"] = work[workflow_col].map(clean_display) if workflow_col else ""
    out["RELATORIO_CH_STATUS"] = work[status_col].map(clean_display) if status_col else ""
    out["RELATORIO_CH_RESPONSAVEL"] = work[responsavel_col].map(clean_display) if responsavel_col else ""
    out["RELATORIO_CH_CENTRO_ORIGINAL"] = work[centro_col].map(clean_display) if centro_col else ""
    out["RELATORIO_CH_CENTRO"] = work[centro_col].map(center4_from_text) if centro_col else ""
    out["RELATORIO_CH_NCM"] = work[ncm_col].map(normalize_ncm) if ncm_col else ""
    out["RELATORIO_CH_TIPO_MATERIAL"] = work[tipo_material_col].map(clean_display) if tipo_material_col else ""
    out["RELATORIO_CH_CARACTERISTICAS"] = work[caracteristicas_col].map(clean_display) if caracteristicas_col else ""
    out["RELATORIO_CH_MATERIAL_CONTROLADO"] = work[material_controlado_col].map(clean_display) if material_controlado_col else ""
    out["RELATORIO_CH_CLASSIFICADO_POR"] = work[classificado_por_col].map(clean_display) if classificado_por_col else ""
    out["RELATORIO_CH_GRUPO_MERCADORIAS"] = work[grupo_mercadorias_col].map(clean_display) if grupo_mercadorias_col else ""
    out["RELATORIO_CH_UNIDADE_PEDIDO"] = work[unidade_pedido_col].map(clean_display) if unidade_pedido_col else ""
    out["RELATORIO_CH_UNIDADE_BASICA"] = work[unidade_basica_col].map(clean_display) if unidade_basica_col else ""
    out["RELATORIO_CH_UTILIZACAO"] = work[utilizacao_col].map(clean_display) if utilizacao_col else ""
    out["RELATORIO_CH_ORIGEM_MATERIAL"] = work[origem_col].map(clean_display) if origem_col else ""
    out["RELATORIO_CH_CONDICAO_ARMAZENAMENTO"] = work[condicao_armazenamento_col].map(clean_display) if condicao_armazenamento_col else ""
    out["RELATORIO_CH_DESCRICAO_COMPLETA"] = work[descricao_completa_col].map(clean_display) if descricao_completa_col else ""
    out["RELATORIO_CH_PRINCIPIO_ATIVO"] = work[principio_ativo_col].map(clean_display) if principio_ativo_col else ""
    out["RELATORIO_CH_PORTARIA_344"] = work[portaria_col].map(clean_display) if portaria_col else ""
    out["RELATORIO_CH_OBSERVACOES"] = work[observacoes_col].map(clean_display) if observacoes_col else ""
    out["RELATORIO_CH_FAMILIA"] = work[familia_col].map(clean_display) if familia_col else ""
    out["RELATORIO_CH_GRUPO"] = work[grupo_col].map(clean_display) if grupo_col else ""
    out["RELATORIO_CH_SUBGRUPO"] = work[subgrupo_col].map(clean_display) if subgrupo_col else ""

    datas = pd.to_datetime(out["RELATORIO_CH_DATA_CRIACAO"], errors="coerce", dayfirst=True)
    out["RELATORIO_CH_DATA_SORT"] = datas.dt.strftime("%Y%m%d%H%M%S").fillna("")
    out["RELATORIO_CH_SOLICITACAO_SORT"] = pd.to_numeric(
        out["RELATORIO_CH_SOLICITACAO"].str.replace(r"\D+", "", regex=True),
        errors="coerce",
    ).fillna(0).astype(int).astype(str)

    out = out[out["MATNR_KEY"].astype(str).str.strip().ne("")].copy()
    out = out[~out["MATNR_KEY"].astype(str).str.upper().isin({"MATERIAL", "CODIGO MATERIAL", "CÓDIGO MATERIAL"})].copy()
    out = out[out["RELATORIO_CH_SOLICITACAO"].astype(str).str.strip().ne("")].copy()
    out = out.drop_duplicates()

    detected = " | ".join(
        [
            f"Solicitação: {solicitacao_col or 'não identificado'}",
            f"Material: {material_col or 'não identificado'}",
            f"Centro/Planta: {centro_col or 'não identificado'}",
            f"NCM CH: {ncm_col or 'não identificado'}",
            f"Status: {status_col or 'não identificado'}",
            f"Responsável: {responsavel_col or 'não identificado'}",
        ]
    )
    return out.fillna(""), detected



def parse_zauspmat(df: pd.DataFrame) -> Tuple[pd.DataFrame, str]:
    """Extrai campos técnicos da ZAUSPMAT para complementar lacunas da CL30N.

    Regra de uso: a ZAUSPMAT é fonte auxiliar. Ela só completa campos quando a
    CL30N estiver vazia; não sobrescreve o valor que já veio da classificação.
    A origem do complemento fica guardada para aparecer somente nos detalhes do
    material, evitando poluir a tela principal.
    """
    material_col = find_col(
        df,
        [
            "MATNR", "MATERIAL", "Código Material", "Codigo Material", "Objeto",
            "MAT_MATERIAL", "MAT_CODIGO", "MAT_COD_MATERIAL", "MAT_CD_MATERIAL",
            "CODIGO", "CÓDIGO", "COD_MATERIAL", "CD_MATERIAL",
        ],
    )
    cas_col = find_col(df, ["MAT_NR_CAS", "Número CAS", "Numero CAS", "CAS", "NR_CAS"])
    dcb_col = find_col(df, ["MAT_NR_DCB", "Número DCB", "Numero DCB", "DCB", "NR_DCB"])
    lista_col = find_col(df, ["MAT_CONTR_LISTA", "Lista Controle Portaria", "Lista Controle/Portaria", "Lista Portaria", "Portaria"])
    controlado_col = find_col(df, ["MAT_CONTROLADO", "Material Controlado", "Controlado"])
    fiscalizacao_col = find_col(df, ["MAT_TIPO_FISCALIZACAO", "Tipo Fiscalização", "Tipo Fiscalizacao", "Fiscalização", "Fiscalizacao"])
    ggrem_col = find_col(df, ["MAT_GGREM", "Código GGREM", "Codigo GGREM", "GGREM"])
    nome_generico_col = find_col(df, ["MAT_NOME_GENERICO", "Nome Genérico", "Nome Generico", "Nome genérico"])
    apresentacao_col = find_col(df, ["MAT_APRESENTACAO", "Apresentação", "Apresentacao"])
    estado_fisico_col = find_col(df, ["ESTADOFISICO", "Estado Físico", "Estado Fisico"])
    forma_farmaceutica_col = find_col(df, ["MAT_FORMA_FARMACEUTICA", "Forma Farmacêutica", "Forma Farmaceutica"])
    lims_col = find_col(df, ["MAT_LIMS", "Material LIMS", "LIMS"])
    propagado_col = find_col(df, ["PROPAGADO", "Material propagado", "Propagado"])
    udate_col = find_col(df, ["UDATE", "Data alteração", "Data Alteracao", "Data da última alteração", "Data da ultima alteracao"])
    utime_col = find_col(df, ["UTIME", "Hora alteração", "Hora Alteracao", "Hora da última alteração", "Hora da ultima alteracao"])
    ernam_col = find_col(df, ["ERNAM", "Usuário criação", "Usuario criacao", "Criado por"])
    aenam_col = find_col(df, ["AENAM", "Usuário alteração", "Usuario alteracao", "Alterado por"])
    atwrt_old_col = find_col(df, ["ATWRT_OLD", "Valor anterior", "Valor Anterior"])

    out = pd.DataFrame(index=df.index)
    out["MATNR_KEY"] = df[material_col].map(strip_material_key) if material_col else ""
    out["ZAUSPMAT_CAS"] = df[cas_col].map(clean_display) if cas_col else ""
    out["ZAUSPMAT_DCB"] = df[dcb_col].map(clean_display) if dcb_col else ""
    out["ZAUSPMAT_LISTA_CONTROLE_PORTARIA"] = df[lista_col].map(normalize_lista_portaria) if lista_col else ""
    if controlado_col:
        lista_series = df[lista_col] if lista_col else pd.Series([""] * len(df), index=df.index)
        out["ZAUSPMAT_CONTROLADO"] = [normalize_controlado(a, b) for a, b in zip(df[controlado_col].tolist(), lista_series.tolist())]
        out["ZAUSPMAT_CONTROLADO_ORIGINAL"] = df[controlado_col].map(clean_display)
    else:
        out["ZAUSPMAT_CONTROLADO"] = ""
        out["ZAUSPMAT_CONTROLADO_ORIGINAL"] = ""
    out["ZAUSPMAT_FISCALIZACAO"] = df[fiscalizacao_col].map(normalize_fiscalizacao) if fiscalizacao_col else ""
    out["ZAUSPMAT_GGREM"] = df[ggrem_col].map(clean_display) if ggrem_col else ""
    out["ZAUSPMAT_NOME_GENERICO"] = df[nome_generico_col].map(clean_display) if nome_generico_col else ""
    out["ZAUSPMAT_APRESENTACAO"] = df[apresentacao_col].map(clean_display) if apresentacao_col else ""
    out["ZAUSPMAT_ESTADO_FISICO"] = df[estado_fisico_col].map(clean_display) if estado_fisico_col else ""
    out["ZAUSPMAT_FORMA_FARMACEUTICA"] = df[forma_farmaceutica_col].map(clean_display) if forma_farmaceutica_col else ""
    out["ZAUSPMAT_LIMS"] = df[lims_col].map(clean_display) if lims_col else ""
    out["ZAUSPMAT_PROPAGADO"] = df[propagado_col].map(clean_display) if propagado_col else ""
    out["ZAUSPMAT_UDATE"] = df[udate_col].map(clean_display) if udate_col else ""
    out["ZAUSPMAT_UTIME"] = df[utime_col].map(clean_display) if utime_col else ""
    out["ZAUSPMAT_ERNAM"] = df[ernam_col].map(clean_display) if ernam_col else ""
    out["ZAUSPMAT_AENAM"] = df[aenam_col].map(clean_display) if aenam_col else ""
    out["ZAUSPMAT_ATWRT_OLD"] = df[atwrt_old_col].map(clean_display) if atwrt_old_col else ""

    out = out[out["MATNR_KEY"].astype(str).str.strip().ne("")].copy()
    out = out[~out["MATNR_KEY"].astype(str).str.upper().isin({"MATNR", "MATERIAL", "CODIGO MATERIAL", "CÓDIGO MATERIAL", "OBJETO"})].copy()
    if not out.empty:
        out = aggregate_first_non_empty(out, key_cols=["MATNR_KEY"])

    detected = " | ".join(
        [
            f"Material: {material_col or 'não identificado'}",
            f"CAS: {cas_col or 'não identificado'}",
            f"DCB: {dcb_col or 'não identificado'}",
            f"Lista Controle/Portaria: {lista_col or 'não identificado'}",
            f"Material Controlado: {controlado_col or 'não identificado'}",
            f"Tipo Fiscalização: {fiscalizacao_col or 'não identificado'}",
            f"GGREM: {ggrem_col or 'não identificado'}",
            f"Nome Genérico: {nome_generico_col or 'não identificado'}",
            f"Apresentação: {apresentacao_col or 'não identificado'}",
            f"Estado físico: {estado_fisico_col or 'não identificado'}",
            f"Forma farmacêutica: {forma_farmaceutica_col or 'não identificado'}",
            f"LIMS: {lims_col or 'não identificado'}",
            f"Propagado: {propagado_col or 'não identificado'}",
            f"Data/hora alteração: {udate_col or 'não identificado'} / {utime_col or 'não identificado'}",
            f"Usuário criação/alteração: {ernam_col or 'não identificado'} / {aenam_col or 'não identificado'}",
        ]
    )
    return out.fillna(""), detected

def parse_mard(df: pd.DataFrame) -> Tuple[pd.DataFrame, str]:
    """MARD fica apenas como carga opcional/diagnostico; nao entra no resultado final."""
    material_col = find_col(df, ["MATNR", "MATERIAL", "Código Material", "Codigo Material", "MARD-MATNR"])
    centro_col = find_col(df, ["WERKS", "Centro", "Planta", "Plant", "MARD-WERKS"])

    out = pd.DataFrame(index=df.index)
    out["MATNR_KEY"] = df[material_col].map(strip_material_key) if material_col else ""
    out["CENTRO"] = df[centro_col].map(center4) if centro_col else ""
    out = out[out["MATNR_KEY"].astype(str).str.strip().ne("")].copy()
    out = out[out["CENTRO"].astype(str).str.strip().ne("")].drop_duplicates()

    detected = " | ".join(
        [
            f"Material: {material_col or 'não identificado'}",
            f"Centro: {centro_col or 'não identificado'}",
            "Depósito: não utilizado no resultado",
        ]
    )
    return out.fillna(""), detected


PARSERS = {
    "CL30N": parse_cl30n,
    "MARA": parse_mara,
    "MARC": parse_marc,
    "MBEW": parse_mbew,
    "TEXTOS": parse_textos,
    "DCB_ANVISA": parse_dcb_anvisa,
    "ZAUSPMAT": parse_zauspmat,
    "MARD": parse_mard,
    "RELATORIO_CH": parse_relatorio_ch,
}


def get_table_cache_dir() -> Path:
    """Cache local das planilhas já tratadas, para acelerar aberturas repetidas."""
    return get_config_dir() / "table_cache"


def table_cache_file(path: Path) -> Optional[Path]:
    """Cria uma chave de cache baseada no caminho, tamanho e data do arquivo."""
    try:
        stat = path.stat()
        resolved = str(path.resolve()).lower()
        raw_key = f"{TABLE_CACHE_VERSION}|{resolved}|{stat.st_size}|{stat.st_mtime_ns}"
        key = hashlib.sha256(raw_key.encode("utf-8", errors="ignore")).hexdigest()
        return get_table_cache_dir() / f"{key}.pkl"
    except Exception:
        return None


def load_table_cache(path: Path) -> Optional[Tuple[str, LoadedTable]]:
    """Reaproveita uma planilha já parseada quando o arquivo não mudou."""
    cache_file = table_cache_file(path)
    if cache_file is None or not cache_file.exists():
        return None
    try:
        data = pd.read_pickle(cache_file)
        if not isinstance(data, dict):
            return None
        kind = clean_display(data.get("kind", ""))
        parsed = data.get("parsed")
        detected = clean_display(data.get("detected", "Cache local"))
        if kind not in PARSERS or not isinstance(parsed, pd.DataFrame):
            return None
        return kind, LoadedTable(path=path, raw=None, parsed=parsed.fillna(""), detected=detected)
    except Exception:
        return None


def save_table_cache(path: Path, kind: str, parsed: pd.DataFrame, detected: str) -> None:
    """Salva o parse da planilha e limita a quantidade de caches antigos."""
    cache_file = table_cache_file(path)
    if cache_file is None:
        return
    try:
        cache_dir = get_table_cache_dir()
        cache_dir.mkdir(parents=True, exist_ok=True)
        pd.to_pickle({"kind": kind, "parsed": parsed, "detected": detected}, cache_file)

        cache_files = sorted(cache_dir.glob("*.pkl"), key=lambda item: item.stat().st_mtime, reverse=True)
        for old_file in cache_files[80:]:
            try:
                old_file.unlink()
            except Exception:
                pass
    except Exception:
        pass


# =========================================================
# Consulta e merge
# =========================================================
#
# As listas abaixo separam o que aparece na tela, o que é alerta/qualidade, o que
# só aparece quando o usuário marca "Avaliar NCM?" e o que fica como detalhe
# técnico/exportação. Essa separação evita uma tela poluída sem jogar informação fora.


CORE_COLUMNS = [
    "CODIGO_MATERIAL",
    "NOME_MATERIAL",
    "QUALIDADE_CADASTRO",
    "MARCADO_ANALISE",
    "TIPO_MATERIAL",
    "CAS",
    "DCB",
    "DCB_STATUS_ANVISA",
    "UNIDADE_MEDIDA",
    "STATUS_MATERIAL",
    "FISCALIZACAO",
    "LISTA_CONTROLE_PORTARIA",
    "CONTROLADO",
    "CENTRO",
    "ORIGEM",
    "NCM",
    "NCM_DIVERGENTE",
    "SOLICITACAO_PADRONIZACAO",
    "RELATORIO_CH_SOLICITACAO",
    "RELATORIO_CH_CENTRO",
    "RELATORIO_CH_OBSERVACAO_CENTRO",
    "RELATORIO_CH_POS_CADASTRO",
]

QUALITY_COLUMNS = [
    "ALERTAS_CADASTRO",
    "PROXIMA_ACAO",
    "SUBSTANCIA_DIVERGENTE",
    "SUBSTANCIA_DIVERGENTE_REGRA",
    "SUBSTANCIA_DIVERGENTE_CHAVE",
    "SUBSTANCIA_DIVERGENTE_NCMS",
    "SUBSTANCIA_DIVERGENTE_CONTROLADOS",
    "SUBSTANCIA_DIVERGENTE_MATERIAIS",
    "SUBSTANCIA_DIVERGENTE_CENTROS",
    "SUBSTANCIA_DIVERGENTE_DETALHE",
]

NCM_EVALUATION_COLUMNS = [
    "DADOS_MINIMOS_NCM",
    "CAMPOS_FALTANTES_NCM",
    "RISCO_NCM",
    "ANALISE_RECOMENDADA",
    "NCM_SUGERIDO",
    "NCM_CONFIANCA",
    "NCM_OBSERVACAO",
]

TECHNICAL_EXTRA_COLUMNS = [
    "DCB_ALERTA_ANVISA",
    "DCB_SUGESTAO_ANVISA",
    "DCB_CAS_ANVISA",
    "DCB_CLASSIFICACAO_ANVISA",
    "DCB_NUMERO_ANVISA",
    "NOME_FABRICANTE",
    "PUREZA",
    "APRESENTACAO",
    "CONCENTRACAO_TEXTO",
    "INGREDIENTES",
    "TIPO_REGISTRO",
    "ESTRUTURA_MOLECULAR",
    "MTUSE",
    "MTORG",
    "CLASSE_CL30N",
    "DATA_CADASTRO_SAP",
    "DATA_CADASTRO_SAP_SORT",
    "NCM_DIVERGENTE_DETALHE",
    "TEXTO_GERAL",
    "TEXTO_QM",
    "TEXTO_SD",
    "TEXTO_PEDIDO_COMPRAS",
    "TEXTO_CONSOLIDADO",
    "ORIGEM_CENTRO",
    "ZAUSPMAT_COMPLEMENTO",
    "ZAUSPMAT_GGREM",
    "ZAUSPMAT_NOME_GENERICO",
    "ZAUSPMAT_ESTADO_FISICO",
    "ZAUSPMAT_FORMA_FARMACEUTICA",
    "ZAUSPMAT_LIMS",
    "ZAUSPMAT_PROPAGADO",
    "ZAUSPMAT_UDATE",
    "ZAUSPMAT_UTIME",
    "ZAUSPMAT_ERNAM",
    "ZAUSPMAT_AENAM",
    "ZAUSPMAT_ATWRT_OLD",
    "MATCH_POR",
    "RELATORIO_CH_DATA_CRIACAO",
    "RELATORIO_CH_STATUS",
    "RELATORIO_CH_WORKFLOW",
    "RELATORIO_CH_QTD_ENCERRADAS",
    "RELATORIO_CH_ULTIMA_ENCERRADA",
    "RELATORIO_CH_POS_CADASTRO_SOLICITACAO",
    "RELATORIO_CH_POS_CADASTRO_DATA",
    "RELATORIO_CH_POS_CADASTRO_WORKFLOW",
    "RELATORIO_CH_POS_CADASTRO_OBSERVACAO",
    "RELATORIO_CH_RESPONSAVEL",
    "RELATORIO_CH_ARQUIVO",
    "RELATORIO_CH_CENTRO_ORIGINAL",
    "RELATORIO_CH_NCM",
    "RELATORIO_CH_TIPO_MATERIAL",
    "RELATORIO_CH_DESCRICAO",
    "RELATORIO_CH_DADOS_COMPLEMENTARES",
    "RELATORIO_CH_CARACTERISTICAS",
    "RELATORIO_CH_MATERIAL_CONTROLADO",
    "RELATORIO_CH_CLASSIFICADO_POR",
    "RELATORIO_CH_GRUPO_MERCADORIAS",
    "RELATORIO_CH_UNIDADE_PEDIDO",
    "RELATORIO_CH_UNIDADE_BASICA",
    "RELATORIO_CH_UTILIZACAO",
    "RELATORIO_CH_ORIGEM_MATERIAL",
    "RELATORIO_CH_CONDICAO_ARMAZENAMENTO",
    "RELATORIO_CH_DESCRICAO_COMPLETA",
    "RELATORIO_CH_PRINCIPIO_ATIVO",
    "RELATORIO_CH_PORTARIA_344",
    "RELATORIO_CH_OBSERVACOES",
    "RELATORIO_CH_FAMILIA",
    "RELATORIO_CH_GRUPO",
    "RELATORIO_CH_SUBGRUPO",
]

RESULT_COLUMNS = list(dict.fromkeys(CORE_COLUMNS + QUALITY_COLUMNS + NCM_EVALUATION_COLUMNS + TECHNICAL_EXTRA_COLUMNS))

RELATORIO_CH_MERGE_COLUMNS = [
    "RELATORIO_CH_SOLICITACAO",
    "RELATORIO_CH_CENTRO",
    "RELATORIO_CH_OBSERVACAO_CENTRO",
    "RELATORIO_CH_POS_CADASTRO",
    "RELATORIO_CH_DATA_CRIACAO",
    "RELATORIO_CH_STATUS",
    "RELATORIO_CH_WORKFLOW",
    "RELATORIO_CH_QTD_ENCERRADAS",
    "RELATORIO_CH_ULTIMA_ENCERRADA",
    "RELATORIO_CH_POS_CADASTRO_SOLICITACAO",
    "RELATORIO_CH_POS_CADASTRO_DATA",
    "RELATORIO_CH_POS_CADASTRO_WORKFLOW",
    "RELATORIO_CH_POS_CADASTRO_OBSERVACAO",
    "RELATORIO_CH_RESPONSAVEL",
    "RELATORIO_CH_ARQUIVO",
    "RELATORIO_CH_CENTRO_ORIGINAL",
    "RELATORIO_CH_NCM",
    "RELATORIO_CH_TIPO_MATERIAL",
    "RELATORIO_CH_DESCRICAO",
    "RELATORIO_CH_DADOS_COMPLEMENTARES",
    "RELATORIO_CH_CARACTERISTICAS",
    "RELATORIO_CH_MATERIAL_CONTROLADO",
    "RELATORIO_CH_CLASSIFICADO_POR",
    "RELATORIO_CH_GRUPO_MERCADORIAS",
    "RELATORIO_CH_UNIDADE_PEDIDO",
    "RELATORIO_CH_UNIDADE_BASICA",
    "RELATORIO_CH_UTILIZACAO",
    "RELATORIO_CH_ORIGEM_MATERIAL",
    "RELATORIO_CH_CONDICAO_ARMAZENAMENTO",
    "RELATORIO_CH_DESCRICAO_COMPLETA",
    "RELATORIO_CH_PRINCIPIO_ATIVO",
    "RELATORIO_CH_PORTARIA_344",
    "RELATORIO_CH_OBSERVACOES",
    "RELATORIO_CH_FAMILIA",
    "RELATORIO_CH_GRUPO",
    "RELATORIO_CH_SUBGRUPO",
]


def match_cas(cell_value: object, query: str) -> bool:
    """Compara CAS de forma segura, aceitando célula com um ou vários CAS."""
    q = normalize_cas(query)
    if not q:
        return False
    tokens = extract_cas_tokens(cell_value)
    if tokens:
        return q in tokens
    cell_norm = normalize_cas(cell_value)
    return bool(cell_norm and q == cell_norm)


def match_dcb(cell_value: object, query: str) -> bool:
    """Compara DCB/nome normalizado, aceitando busca por parte do termo."""
    q = normalize_dcb(query)
    cell = normalize_dcb(cell_value)
    if not q or not cell:
        return False
    return q == cell or q in cell or cell in q


def split_mass_search_terms(value: object) -> List[str]:
    """Quebra uma busca em lote em termos CAS/DCB preservando nomes compostos.

    O usuário pode colar valores por linha, vírgula, ponto e vírgula ou pipe.
    Quando encontra um CAS no meio do texto, o CAS é tratado como termo próprio.
    """
    text = clean_display(value)
    if not text:
        return []

    terms: List[str] = []
    seen: set[str] = set()

    def add_term(term: object) -> None:
        item = re.sub(r"\s+", " ", clean_display(term)).strip(" -")
        if not item:
            return
        numeric_key = normalize_cas(item)
        if numeric_key and re.fullmatch(r"[\d\s.\-]+", item):
            key = f"CAS:{numeric_key}"
        else:
            key = f"TXT:{normalize_dcb(item)}"
        if key in seen:
            return
        seen.add(key)
        terms.append(item)

    chunks = re.split(r"[\n\r\t;|,]+", text)
    for chunk in chunks:
        chunk = re.sub(r"\s+", " ", clean_display(chunk)).strip()
        if not chunk:
            continue

        cas_tokens = re.findall(r"\b\d{2,7}-\d{2}-\d\b", chunk)
        for token in cas_tokens:
            add_term(token)

        remainder = re.sub(r"\b\d{2,7}-\d{2}-\d\b", " ", chunk)
        remainder = re.sub(r"\s+", " ", remainder).strip(" -")
        if not remainder:
            continue

        numeric_parts = [part for part in re.split(r"\s+", remainder) if part]
        if len(numeric_parts) > 1 and all(re.fullmatch(r"\d[\d.\-]*", part) for part in numeric_parts):
            for part in numeric_parts:
                add_term(part)
        else:
            add_term(remainder)

    return terms


def append_match_label(current: object, label: object) -> str:
    """Acrescenta um motivo de match sem repetir o mesmo rótulo.

    O usuário pode pesquisar por CAS e DCB ao mesmo tempo; esta função mantém a
    coluna "Match" legível, mostrando todos os caminhos que localizaram a linha.
    """
    current_text = clean_display(current)
    label_text = clean_display(label)
    if not label_text:
        return current_text
    if not current_text:
        return label_text
    parts = [part.strip() for part in current_text.split(" | ") if part.strip()]
    if label_text in parts:
        return current_text
    return current_text + " | " + label_text


def build_cas_dcb_match_mask(
    df: pd.DataFrame,
    query_terms: List[str],
    search_type: str,
) -> Tuple[pd.Series, pd.Series, int]:
    """Monta a máscara de busca CAS/DCB e registra o motivo do match.

    A coluna MATCH_POR vem daqui. Ela ajuda o usuário a entender se a linha foi
    localizada por CAS, DCB ou pelos dois.
    """
    mask = pd.Series(False, index=df.index)
    labels = pd.Series("", index=df.index, dtype="object")
    found_terms = 0

    if df.empty or not query_terms:
        return mask, labels, found_terms

    mode = (search_type or "AUTO").upper()
    for term in query_terms:
        cas_mask = df["CAS"].map(lambda value: match_cas(value, term)) if mode in {"AUTO", "CAS"} else pd.Series(False, index=df.index)
        dcb_mask = df["DCB"].map(lambda value: match_dcb(value, term)) if mode in {"AUTO", "DCB"} else pd.Series(False, index=df.index)

        if mode == "CAS":
            term_mask = cas_mask
            term_labels = pd.Series(f"CAS: {term}", index=df.index)
        elif mode == "DCB":
            term_mask = dcb_mask
            term_labels = pd.Series(f"DCB: {term}", index=df.index)
        else:
            term_mask = cas_mask | dcb_mask
            term_labels = pd.Series("", index=df.index, dtype="object")
            term_labels.loc[cas_mask & ~dcb_mask] = f"CAS: {term}"
            term_labels.loc[dcb_mask & ~cas_mask] = f"DCB: {term}"
            term_labels.loc[cas_mask & dcb_mask] = f"CAS+DCB: {term}"

        if not term_mask.any():
            continue

        found_terms += 1
        mask |= term_mask
        for idx, label in term_labels.loc[term_mask].items():
            labels.at[idx] = append_match_label(labels.at[idx], label)

    return mask, labels, found_terms


def normalize_free_search(value: object) -> str:
    """Normaliza texto livre para comparação sem acento, caixa ou pontuação."""
    text = strip_accents(value).lower()
    text = re.sub(r"[^a-z0-9]+", " ", text)
    text = re.sub(r"\s+", " ", text).strip()
    return text


def normalize_free_search_pattern(value: object) -> str:
    """Normaliza texto livre preservando o asterisco usado como curinga SAP."""
    text = strip_accents(value).lower()
    text = re.sub(r"[^a-z0-9*]+", " ", text)
    text = re.sub(r"\s+", " ", text).strip()
    return text


def build_sap_like_text_regex(text_query: str) -> Optional[re.Pattern]:
    """Monta uma busca textual no estilo SAP usando * como coringa.

    Sem asterisco, busca o termo/frase como palavra inteira. Assim ETANOL nao
    encontra METANOL. Com asterisco, segue o comportamento de padrao:
    *ETANOL* contem, ETANOL* comeca com, *ETANOL termina com.
    """
    q = normalize_free_search_pattern(text_query)
    if not q:
        return None

    if "*" in q:
        pattern = re.escape(q).replace(r"\*", ".*")
        if not q.startswith("*"):
            pattern = r"(?:^|\s)" + pattern
        if not q.endswith("*"):
            pattern = pattern + r"(?:$|\s)"
    else:
        pattern = r"(?:^|\s)" + re.escape(q) + r"(?:$|\s)"

    try:
        return re.compile(pattern)
    except re.error:
        return None


def match_free_text_row(row: pd.Series, text_query: str) -> bool:
    """Pesquisa livre por SKU, descrição, CAS/DCB ou atributos técnicos da CL30N."""
    q = normalize_free_search_pattern(text_query)
    if not q:
        return True
    pattern = build_sap_like_text_regex(text_query)
    fields = [
        "CODIGO_MATERIAL", "MATNR_KEY", "DENOMINACAO_CL30N", "NOME_CL30N",
        "CAS", "DCB", "FISCALIZACAO", "LISTA_CONTROLE_PORTARIA",
        "CONTROLADO", "CLASSE_CL30N", "NOME_FABRICANTE", "INGREDIENTES",
        "TIPO_REGISTRO", "PUREZA", "SOLICITACAO_PADRONIZACAO",
        "DESCRICAO_TEXTOS", "TEXTO_GERAL", "TEXTO_QM", "TEXTO_SD",
        "TEXTO_PEDIDO_COMPRAS", "TEXTO_CONSOLIDADO",
        "ZAUSPMAT_GGREM", "ZAUSPMAT_NOME_GENERICO", "ZAUSPMAT_ESTADO_FISICO",
        "ZAUSPMAT_FORMA_FARMACEUTICA", "ZAUSPMAT_LIMS", "ZAUSPMAT_PROPAGADO",
    ]
    values = [normalize_free_search(clean_display(row.get(col, ""))) for col in fields]
    hay = " ".join(values)
    if pattern and any(pattern.search(value) for value in values if value):
        return True
    if pattern and pattern.search(hay):
        return True
    q_digits = re.sub(r"\D+", "", str(text_query))
    if q_digits:
        hay_digits = re.sub(r"\D+", "", " ".join(clean_display(row.get(col, "")) for col in ["CODIGO_MATERIAL", "MATNR_KEY", "CAS", "DCB"]))
        q_nozero = q_digits.lstrip("0") or q_digits
        hay_nozero = hay_digits.lstrip("0") or hay_digits
        return q_digits in hay_digits or q_nozero in hay_nozero
    return False


def build_free_text_mask(df: pd.DataFrame, text_query: str) -> pd.Series:
    """Busca texto/código em várias colunas sem confundir termos parecidos.

    Essa regra nasceu do caso ETANOL x METANOL: sem asterisco, o termo é tratado
    como palavra/frase; com asterisco, o usuário assume explicitamente busca por
    contém, começa com ou termina com, parecido com o SAP.
    """
    q = normalize_free_search_pattern(text_query)
    if not q or df.empty:
        return pd.Series(True, index=df.index)
    pattern = build_sap_like_text_regex(text_query)

    def concat_columns_fast(data: pd.DataFrame, columns: List[str]) -> pd.Series:
        if not columns:
            return pd.Series("", index=data.index)
        out = pd.Series("", index=data.index, dtype="object")
        for col in columns:
            if col in data.columns:
                out = out.str.cat(data[col].fillna("").astype(str), sep=" ")
        return out

    q_digits = re.sub(r"\D+", "", str(text_query))
    if q_digits and q == q_digits:
        numeric_cols = [c for c in ["CODIGO_MATERIAL", "MATNR_KEY", "CAS", "DCB"] if c in df.columns]
        if numeric_cols:
            numeric_text = concat_columns_fast(df, numeric_cols)
            numeric_digits = numeric_text.str.replace(r"\D+", "", regex=True)
            q_nozero = q_digits.lstrip("0") or q_digits
            numeric_nozero = numeric_digits.str.lstrip("0")
            return numeric_digits.str.contains(re.escape(q_digits), regex=True, na=False) | numeric_nozero.str.contains(re.escape(q_nozero), regex=True, na=False)

    fields = [
        "CODIGO_MATERIAL", "MATNR_KEY", "DENOMINACAO_CL30N", "NOME_CL30N", "NOME_MATERIAL_MARA", "NOME_MATERIAL",
        "CAS", "DCB", "FISCALIZACAO", "LISTA_CONTROLE_PORTARIA",
        "CONTROLADO", "CLASSE_CL30N", "NOME_FABRICANTE", "INGREDIENTES",
        "TIPO_REGISTRO", "PUREZA", "SOLICITACAO_PADRONIZACAO",
        "DESCRICAO_TEXTOS", "TEXTO_GERAL", "TEXTO_QM", "TEXTO_SD",
        "TEXTO_PEDIDO_COMPRAS", "TEXTO_CONSOLIDADO",
        "ZAUSPMAT_GGREM", "ZAUSPMAT_NOME_GENERICO", "ZAUSPMAT_ESTADO_FISICO",
        "ZAUSPMAT_FORMA_FARMACEUTICA", "ZAUSPMAT_LIMS", "ZAUSPMAT_PROPAGADO",
    ]
    fields = [c for c in fields if c in df.columns]
    if not fields:
        return pd.Series(False, index=df.index)
    hay = concat_columns_fast(df, fields).map(normalize_free_search)
    if pattern is None:
        return pd.Series(False, index=df.index)
    mask = hay.str.contains(pattern, regex=True, na=False)
    return mask


def build_text_match_keys(textos: Optional[pd.DataFrame], text_query: str) -> set[str]:
    """Retorna materiais encontrados na planilha de textos para a busca livre."""
    if textos is None or textos.empty or not clean_display(text_query):
        return set()
    mask = build_free_text_mask(textos, text_query)
    if mask.empty:
        return set()
    return set(textos.loc[mask, "MATNR_KEY"].astype(str).tolist())


def build_mara_match_keys(mara: Optional[pd.DataFrame], text_query: str) -> set[str]:
    """Permite que a pesquisa Texto/SKU também encontre materiais pela MARA."""
    if mara is None or mara.empty or not clean_display(text_query):
        return set()
    mask = build_free_text_mask(mara, text_query)
    if mask.empty:
        return set()
    return set(mara.loc[mask, "MATNR_KEY"].astype(str).tolist())




def _first_dcb_ref(ref_rows: List[Dict[str, str]]) -> Dict[str, str]:
    """Escolhe a primeira referência DCB encontrada para uma validação."""
    return ref_rows[0] if ref_rows else {}


def _format_dcb_ref(row: Dict[str, str]) -> str:
    """Transforma uma linha da DCB Anvisa em texto curto para alerta/sugestão."""
    if not row:
        return ""
    parts = [
        clean_display(row.get("DCB_ANVISA_DENOMINACAO", "")),
        clean_display(row.get("DCB_ANVISA_CAS", "")),
        clean_display(row.get("DCB_ANVISA_CLASSIFICACAO", "")),
    ]
    return " | ".join([p for p in parts if p])


def apply_dcb_anvisa_validation(df: pd.DataFrame, dcb_ref: Optional[pd.DataFrame]) -> pd.DataFrame:
    """Valida CAS/DCB da CL30N contra a lista consolidada DCB Anvisa.

    A regra é de apoio cadastral: não altera dados e não substitui avaliação
    regulatória. O objetivo é apontar onde CAS, DCB ou grafia oficial merecem
    conferência pelo analista.
    """
    result = df.copy() if df is not None else pd.DataFrame(columns=RESULT_COLUMNS)
    for col in [
        "DCB_STATUS_ANVISA", "DCB_ALERTA_ANVISA", "DCB_SUGESTAO_ANVISA",
        "DCB_CAS_ANVISA", "DCB_CLASSIFICACAO_ANVISA", "DCB_NUMERO_ANVISA",
    ]:
        if col not in result.columns:
            result[col] = ""

    if result.empty or dcb_ref is None or dcb_ref.empty:
        return result

    ref = dcb_ref.copy().fillna("")
    needed = {"DCB_ANVISA_DCB_NORM", "DCB_ANVISA_CAS_NORM"}
    if not needed.issubset(ref.columns):
        return result

    by_cas: Dict[str, List[Dict[str, str]]] = {}
    by_dcb: Dict[str, List[Dict[str, str]]] = {}
    # Indexamos a base por CAS e por DCB para não procurar linha a linha a cada
    # material. Isso mantém a validação rápida mesmo com bases oficiais grandes.
    for _, r in ref.iterrows():
        record = {str(k): clean_display(v) for k, v in r.to_dict().items()}
        cas_key = normalize_cas(record.get("DCB_ANVISA_CAS", "")) or clean_display(record.get("DCB_ANVISA_CAS_NORM", ""))
        dcb_key = normalize_dcb(record.get("DCB_ANVISA_DENOMINACAO", "")) or clean_display(record.get("DCB_ANVISA_DCB_NORM", ""))
        if cas_key:
            by_cas.setdefault(cas_key, []).append(record)
        if dcb_key:
            by_dcb.setdefault(dcb_key, []).append(record)

    for idx, row in result.iterrows():
        cas_norm = normalize_cas(row.get("CAS", ""))
        dcb_norm = normalize_dcb(row.get("DCB", ""))
        if not cas_norm and not dcb_norm:
            continue

        cas_matches = by_cas.get(cas_norm, []) if cas_norm else []
        dcb_matches = by_dcb.get(dcb_norm, []) if dcb_norm else []
        selected: Dict[str, str] = {}
        status = ""
        alert = ""

        if cas_norm and dcb_norm:
            # Melhor cenário: CAS e DCB do SAP aparecem juntos na mesma linha da
            # base Anvisa. Se a grafia SAP difere, avisamos sem tratar como erro.
            same_match = [r for r in cas_matches if clean_display(r.get("DCB_ANVISA_DCB_NORM", "")) == dcb_norm or normalize_dcb(r.get("DCB_ANVISA_DENOMINACAO", "")) == dcb_norm]
            if same_match:
                selected = same_match[0]
                status = "Validado"
                # Aponta grafia diferente quando bate por normalização, mas o texto SAP difere da denominação oficial.
                official = clean_display(selected.get("DCB_ANVISA_DENOMINACAO", ""))
                if official and clean_display(row.get("DCB", "")).upper() != official.upper():
                    alert = "DCB encontrada; conferir grafia oficial Anvisa"
            elif cas_matches and dcb_matches:
                selected = _first_dcb_ref(cas_matches)
                status = "Atenção"
                alert = "CAS e DCB existem na Anvisa, mas não aparecem na mesma linha"
            elif cas_matches:
                selected = _first_dcb_ref(cas_matches)
                status = "Atenção"
                alert = "CAS encontrado na Anvisa com outra DCB"
            elif dcb_matches:
                selected = _first_dcb_ref(dcb_matches)
                status = "Atenção"
                alert = "DCB encontrada na Anvisa, mas CAS diferente ou não localizado"
            else:
                status = "Não localizado"
                alert = "CAS/DCB não localizados na base DCB Anvisa"
        elif cas_norm:
            if cas_matches:
                selected = _first_dcb_ref(cas_matches)
                status = "Sugestão"
                alert = "CAS encontrado na Anvisa; conferir/preencher DCB"
            else:
                status = "Não localizado"
                alert = "CAS não localizado na base DCB Anvisa"
        elif dcb_norm:
            if dcb_matches:
                selected = _first_dcb_ref(dcb_matches)
                status = "Validar CAS"
                alert = "DCB localizada na Anvisa; conferir CAS"
            else:
                status = "Não localizado"
                alert = "DCB não localizada na base DCB Anvisa"

        result.at[idx, "DCB_STATUS_ANVISA"] = status
        result.at[idx, "DCB_ALERTA_ANVISA"] = alert
        if selected:
            result.at[idx, "DCB_SUGESTAO_ANVISA"] = clean_display(selected.get("DCB_ANVISA_DENOMINACAO", ""))
            result.at[idx, "DCB_CAS_ANVISA"] = clean_display(selected.get("DCB_ANVISA_CAS", ""))
            result.at[idx, "DCB_CLASSIFICACAO_ANVISA"] = clean_display(selected.get("DCB_ANVISA_CLASSIFICACAO", ""))
            result.at[idx, "DCB_NUMERO_ANVISA"] = clean_display(selected.get("DCB_ANVISA_NUMERO", ""))

    return result


def apply_ncm_divergence_flags(result: pd.DataFrame) -> pd.DataFrame:
    """Marca materiais com NCM diferente entre centros.

    A regra é por material, não por CAS/DCB, porque o cadastro fiscal esperado é
    que o mesmo código de material mantenha o mesmo NCM nos centros. Alertas por
    CAS/DCB foram evitados para não gerar falso positivo quando substâncias
    parecidas aparecem em produtos diferentes.
    """
    if result is None or result.empty:
        return result

    result = result.copy().reset_index(drop=True)
    for col in ["NCM_DIVERGENTE", "NCM_DIVERGENTE_DETALHE"]:
        if col not in result.columns:
            result[col] = ""

    required = {"CODIGO_MATERIAL", "NCM"}
    if not required.issubset(result.columns):
        return result

    result["NCM_DIVERGENTE"] = ""
    result["NCM_DIVERGENTE_DETALHE"] = ""

    for codigo, group in result.groupby("CODIGO_MATERIAL", dropna=False):
        codigo_text = clean_display(codigo)
        if not codigo_text:
            continue

        ncm_values: List[str] = []
        seen_ncms: set[str] = set()
        center_ncm_pairs: List[str] = []
        seen_pairs: set[str] = set()

        for _, row in group.iterrows():
            ncm = clean_display(row.get("NCM", ""))
            if not ncm:
                continue
            if ncm not in seen_ncms:
                seen_ncms.add(ncm)
                ncm_values.append(ncm)

            centro = clean_display(row.get("CENTRO", ""))
            pair = f"{centro}: {ncm}" if centro else ncm
            if pair not in seen_pairs:
                seen_pairs.add(pair)
                center_ncm_pairs.append(pair)

        if len(ncm_values) <= 1:
            continue

        detail = "NCM diferente entre centros: " + " | ".join(ncm_values)
        if center_ncm_pairs:
            detail += "\nCentros/NCM: " + " | ".join(center_ncm_pairs)

        idx = result["CODIGO_MATERIAL"].fillna("").astype(str).map(clean_display).eq(codigo_text)
        result.loc[idx, "NCM_DIVERGENTE"] = "ATENÇÃO"
        result.loc[idx, "NCM_DIVERGENTE_DETALHE"] = detail

    return result


def apply_concentration_hints(result: pd.DataFrame) -> pd.DataFrame:
    """Preenche uma coluna de apoio com concentração/teor encontrado em textos.

    A fonte pode ser CL30N, MARA ou ZSD014/TEXTOS. O objetivo é dar ao analista
    uma pista rápida de concentração sem misturar isso com a regra de NCM.
    """
    if result is None or result.empty:
        return result
    result = result.copy().reset_index(drop=True)
    if "CONCENTRACAO_TEXTO" not in result.columns:
        result["CONCENTRACAO_TEXTO"] = ""

    source_cols = [
        "PUREZA",
        "APRESENTACAO",
        "NOME_MATERIAL",
        "TEXTO_QM",
        "TEXTO_GERAL",
        "TEXTO_SD",
        "TEXTO_PEDIDO_COMPRAS",
        "INGREDIENTES",
    ]
    available_cols = [col for col in source_cols if col in result.columns]
    if not available_cols:
        return result

    for idx, row in result.iterrows():
        if clean_display(row.get("CONCENTRACAO_TEXTO", "")):
            continue
        result.at[idx, "CONCENTRACAO_TEXTO"] = extract_concentration_hints(*(row.get(col, "") for col in available_cols))
    return result


def apply_substance_consistency_flags(result: pd.DataFrame) -> pd.DataFrame:
    """Aponta quando a mesma substância aparece com NCM ou controle diferente.

    A regra veio da governança: olhar materiais que compartilham CAS, DCB ou o
    par CAS+DCB. Se dentro desse grupo o NCM variar, o programa chama atenção.
    Se o campo Controlado variar, o risco é maior, porque pode afetar regra
    regulatória. A validação é orientativa e pode ter falso positivo quando a
    concentração/apresentação realmente muda a classificação.
    """
    if result is None or result.empty:
        return result

    result = result.copy().reset_index(drop=True)
    structured_cols = [
        "SUBSTANCIA_DIVERGENTE",
        "SUBSTANCIA_DIVERGENTE_REGRA",
        "SUBSTANCIA_DIVERGENTE_CHAVE",
        "SUBSTANCIA_DIVERGENTE_NCMS",
        "SUBSTANCIA_DIVERGENTE_CONTROLADOS",
        "SUBSTANCIA_DIVERGENTE_MATERIAIS",
        "SUBSTANCIA_DIVERGENTE_CENTROS",
        "SUBSTANCIA_DIVERGENTE_DETALHE",
    ]
    for col in structured_cols:
        if col not in result.columns:
            result[col] = ""

    required = {"CAS", "DCB", "NCM", "CONTROLADO"}
    if not required.intersection(result.columns):
        return result

    def unique_clean(series: pd.Series) -> List[str]:
        values: List[str] = []
        seen: set[str] = set()
        for value in series.tolist():
            text = clean_display(value)
            if not text:
                continue
            key = normalize_dcb(text)
            if key and key not in seen:
                seen.add(key)
                values.append(text)
        return values

    def material_pairs(group: pd.DataFrame, max_items: int = 14) -> str:
        pairs: List[str] = []
        seen: set[str] = set()
        for _, row in group.iterrows():
            codigo = clean_display(row.get("CODIGO_MATERIAL", ""))
            centro = clean_display(row.get("CENTRO", ""))
            ncm = clean_display(row.get("NCM", ""))
            controlado = clean_display(row.get("CONTROLADO", ""))
            parts = [part for part in [codigo, centro] if part]
            label = "/".join(parts) if parts else "linha sem material"
            details = []
            if ncm:
                details.append(f"NCM {ncm}")
            if controlado:
                details.append(controlado)
            if details:
                label += ": " + ", ".join(details)
            key = normalize_dcb(label)
            if key and key not in seen:
                seen.add(key)
                pairs.append(label)
            if len(pairs) >= max_items:
                break
        if len(seen) < len(group.drop_duplicates(subset=[c for c in ["CODIGO_MATERIAL", "CENTRO", "NCM", "CONTROLADO"] if c in group.columns])):
            pairs.append("...")
        return " | ".join(pairs)

    def append_unique_cell(row_idx: int, col: str, value: str) -> None:
        value = clean_display(value)
        if not value:
            return
        old = clean_display(result.at[row_idx, col])
        parts = [part.strip() for part in old.split(" | ") if part.strip()] if old else []
        if value not in parts:
            parts.append(value)
        result.at[row_idx, col] = " | ".join(parts)

    def append_detail(idx: pd.Index, detail: str, fields: Dict[str, str]) -> None:
        if idx.empty or not detail:
            return
        for row_idx in idx:
            old = clean_display(result.at[row_idx, "SUBSTANCIA_DIVERGENTE_DETALHE"])
            if detail and detail not in old:
                result.at[row_idx, "SUBSTANCIA_DIVERGENTE_DETALHE"] = f"{old}\n{detail}".strip() if old else detail
            result.at[row_idx, "SUBSTANCIA_DIVERGENTE"] = "ATENÇÃO"
            for field_col, field_value in fields.items():
                append_unique_cell(row_idx, field_col, field_value)

    work = result.copy()
    work["_CAS_KEY"] = work["CAS"].map(normalize_cas) if "CAS" in work.columns else ""
    work["_DCB_KEY"] = work["DCB"].map(normalize_dcb) if "DCB" in work.columns else ""
    work["_CAS_DCB_KEY"] = [
        f"{cas}||{dcb}" if cas and dcb else ""
        for cas, dcb in zip(work["_CAS_KEY"].tolist(), work["_DCB_KEY"].tolist())
    ]

    checks = [
        ("_CAS_DCB_KEY", "Mesmo CAS/DCB", lambda g: f"CAS {clean_display(g['CAS'].iloc[0])} / DCB {clean_display(g['DCB'].iloc[0])}"),
        ("_CAS_KEY", "Mesmo CAS", lambda g: f"CAS {clean_display(g['CAS'].iloc[0])}"),
        ("_DCB_KEY", "Mesmo DCB", lambda g: f"DCB {clean_display(g['DCB'].iloc[0])}"),
    ]

    for key_col, label, describe in checks:
        valid = work[work[key_col].astype(str).str.strip().ne("")].copy()
        if valid.empty:
            continue
        for _, group in valid.groupby(key_col, dropna=False, sort=False):
            if len(group) <= 1:
                continue
            ncms = unique_clean(group["NCM"]) if "NCM" in group.columns else []
            controles = unique_clean(group["CONTROLADO"]) if "CONTROLADO" in group.columns else []
            issues: List[str] = []
            if len(ncms) > 1:
                issues.append("NCMs: " + " | ".join(ncms))
            if len(controles) > 1:
                issues.append("Controlado: " + " | ".join(controles))
            if not issues:
                continue
            detail = f"{label} com variação cadastral ({describe(group)}). " + "; ".join(issues)
            pairs = material_pairs(group)
            if pairs:
                detail += "\nMateriais/centros: " + pairs
            materials = " | ".join(unique_clean(group["CODIGO_MATERIAL"])) if "CODIGO_MATERIAL" in group.columns else ""
            centers = " | ".join(unique_clean(group["CENTRO"])) if "CENTRO" in group.columns else ""
            fields = {
                "SUBSTANCIA_DIVERGENTE_REGRA": label,
                "SUBSTANCIA_DIVERGENTE_CHAVE": describe(group),
                "SUBSTANCIA_DIVERGENTE_NCMS": " | ".join(ncms),
                "SUBSTANCIA_DIVERGENTE_CONTROLADOS": " | ".join(controles),
                "SUBSTANCIA_DIVERGENTE_MATERIAIS": materials,
                "SUBSTANCIA_DIVERGENTE_CENTROS": centers,
            }
            target_index = group.index
            if key_col != "_CAS_DCB_KEY":
                # Prioridade de leitura: primeiro mostramos a regra mais precisa
                # (mesmo CAS+DCB). Só usamos a regra ampla de CAS ou DCB para
                # linhas que ainda não receberam explicação, evitando alerta
                # duplicado no detalhe do material.
                target_index = pd.Index([
                    row_idx
                    for row_idx in group.index
                    if not clean_display(result.at[row_idx, "SUBSTANCIA_DIVERGENTE_DETALHE"])
                ])
            append_detail(target_index, detail, fields)

    return result


def apply_registration_quality_flags(df: pd.DataFrame) -> pd.DataFrame:
    """Classifica qualidade cadastral e próxima ação para orientar revisão.

    "Crítico" indica ausência ou divergência que pode comprometer a análise
    cadastral/fiscal. "Atenção" indica campo útil faltando, mas que nem sempre
    bloqueia o analista. A regra é orientativa: não altera o cadastro SAP.
    """
    result = df.copy() if df is not None else pd.DataFrame(columns=RESULT_COLUMNS)
    if result.empty:
        for col in QUALITY_COLUMNS:
            if col not in result.columns:
                result[col] = ""
        return result

    for col in [
        "QUALIDADE_CADASTRO",
        "ALERTAS_CADASTRO",
        "PROXIMA_ACAO",
        "MARCADO_ANALISE",
        "SUBSTANCIA_DIVERGENTE",
        "SUBSTANCIA_DIVERGENTE_REGRA",
        "SUBSTANCIA_DIVERGENTE_CHAVE",
        "SUBSTANCIA_DIVERGENTE_NCMS",
        "SUBSTANCIA_DIVERGENTE_CONTROLADOS",
        "SUBSTANCIA_DIVERGENTE_MATERIAIS",
        "SUBSTANCIA_DIVERGENTE_CENTROS",
        "SUBSTANCIA_DIVERGENTE_DETALHE",
    ]:
        if col not in result.columns:
            result[col] = ""

    text_cols = ["TEXTO_GERAL", "TEXTO_QM", "TEXTO_SD", "TEXTO_PEDIDO_COMPRAS", "TEXTO_CONSOLIDADO"]

    for idx, row in result.iterrows():
        alerts: List[str] = []
        critical = False

        def missing(col: str) -> bool:
            return not clean_display(row.get(col, ""))

        if missing("CODIGO_MATERIAL"):
            alerts.append("Sem código material")
            critical = True
        if missing("NOME_MATERIAL"):
            alerts.append("Sem descrição")
            critical = True
        if missing("CENTRO"):
            alerts.append("Sem centro")
            critical = True
        if missing("NCM"):
            alerts.append("Sem NCM")
            critical = True
        if clean_display(row.get("NCM_DIVERGENTE", "")):
            alerts.append("NCM divergente entre centros")
            critical = True
        substancia_alerta = clean_display(row.get("SUBSTANCIA_DIVERGENTE", ""))
        substancia_detalhe = clean_display(row.get("SUBSTANCIA_DIVERGENTE_DETALHE", ""))
        if substancia_alerta:
            alerts.append("CAS/DCB com NCM/controlado divergente")
            # Variação de NCM entre materiais com o mesmo CAS/DCB pode ser
            # explicada por concentração ou apresentação. Variação no campo
            # Controlado é mais sensível e sobe para crítico.
            if "Controlado:" in substancia_detalhe:
                critical = True
        # Sem CAS/DCB entra como atenção, não crítico, porque nem todo material
        # cadastrado precisa obrigatoriamente carregar os dois identificadores.
        if missing("CAS") and missing("DCB"):
            alerts.append("Sem CAS/DCB")
        dcb_alerta = clean_display(row.get("DCB_ALERTA_ANVISA", ""))
        if dcb_alerta:
            alerts.append("Alerta DCB Anvisa")
            if any(token in normalize_dcb(dcb_alerta) for token in ["OUTRA DCB", "DIFERENTE", "NAO APARECEM NA MESMA LINHA"]):
                critical = True
        if missing("UNIDADE_MEDIDA"):
            alerts.append("Sem unidade de medida")
        if missing("TIPO_MATERIAL"):
            alerts.append("Sem tipo de material")
        if missing("ORIGEM") and missing("ORIGEM_CENTRO"):
            alerts.append("Sem origem/MBEW")
        if all(missing(col) for col in text_cols):
            alerts.append("Sem textos técnicos")
        if clean_display(row.get("RELATORIO_CH_POS_CADASTRO", "")):
            alerts.append("CH encerrada posterior ao cadastro SAP")

        if critical:
            quality = "Crítico"
        elif alerts:
            quality = "Atenção"
        else:
            quality = "OK"

        if "NCM divergente entre centros" in alerts:
            next_action = "Validar NCM na MARC por centro"
        elif "CAS/DCB com NCM/controlado divergente" in alerts:
            next_action = "Comparar NCM/controlado entre materiais com mesmo CAS/DCB"
        elif "Sem NCM" in alerts:
            next_action = "Preencher STEUC/NCM na MARC"
        elif "Sem centro" in alerts:
            next_action = "Conferir material na MARC/MBEW"
        elif "Alerta DCB Anvisa" in alerts:
            next_action = "Validar CAS/DCB pela base DCB Anvisa"
        elif "CH encerrada posterior ao cadastro SAP" in alerts:
            next_action = "Revisar histórico CH após cadastro SAP"
        elif "Sem CAS/DCB" in alerts:
            next_action = "Completar CAS ou DCB na CL30N"
        elif "Sem textos técnicos" in alerts:
            next_action = "Conferir textos SD/QM/pedido"
        elif alerts:
            next_action = "Revisar cadastro"
        else:
            next_action = "Sem ação imediata"

        result.at[idx, "QUALIDADE_CADASTRO"] = quality
        result.at[idx, "ALERTAS_CADASTRO"] = " | ".join(dict.fromkeys(alerts))
        result.at[idx, "PROXIMA_ACAO"] = next_action

    return result


def apply_relatorio_ch_enrichment(df: pd.DataFrame, relatorio_ch: Optional[pd.DataFrame]) -> pd.DataFrame:
    """Traz a solicitação do relatório CH respeitando material e centro SAP.

    A regra pedida pela governança é: primeiro tentar material + centro. Se o
    relatório só tiver aquele material em outro centro, ainda assim trazemos a
    solicitação em uma única linha do material, mas registramos uma observação
    curta dizendo qual centro CH foi usado e quais centros SAP estavam na busca.
    Assim o usuário vê o dado útil sem repetir a mesma solicitação em cada centro.
    """
    result = df.copy() if df is not None else pd.DataFrame(columns=RESULT_COLUMNS)
    for col in RELATORIO_CH_MERGE_COLUMNS:
        if col not in result.columns:
            result[col] = ""

    if relatorio_ch is None or relatorio_ch.empty or result.empty:
        return result

    report = relatorio_ch.copy()
    if "MATNR_KEY" not in report.columns:
        return result
    report["MATNR_KEY"] = report["MATNR_KEY"].map(strip_material_key)
    if "RELATORIO_CH_CENTRO" not in report.columns:
        report["RELATORIO_CH_CENTRO"] = ""
    report["RELATORIO_CH_CENTRO"] = report["RELATORIO_CH_CENTRO"].map(center4_from_text)
    if "RELATORIO_CH_DATA_SORT" not in report.columns:
        report["RELATORIO_CH_DATA_SORT"] = ""
    if "RELATORIO_CH_SOLICITACAO_SORT" not in report.columns:
        report["RELATORIO_CH_SOLICITACAO_SORT"] = "0"
    if "RELATORIO_CH_SOLICITACAO" not in report.columns:
        report["RELATORIO_CH_SOLICITACAO"] = ""
    if "RELATORIO_CH_STATUS" not in report.columns:
        report["RELATORIO_CH_STATUS"] = ""

    report = report[report["MATNR_KEY"].astype(str).str.strip().ne("")].copy()
    report = report[report["RELATORIO_CH_SOLICITACAO"].fillna("").astype(str).str.strip().ne("")].copy()
    # Regra CH: a tabela principal só pode usar solicitações encerradas.
    # Cancelada, pendente, aberta ou em andamento não representa base confiável
    # para preencher o cadastro SAP e por isso não entra no cruzamento.
    report["_STATUS_CH_FECHADO"] = report["RELATORIO_CH_STATUS"].map(is_ch_closed_status)
    report = report[report["_STATUS_CH_FECHADO"]].copy()
    if report.empty:
        return result

    # Ordena do mais novo para o mais antigo. Quando o mesmo material aparece em
    # vários relatórios trimestrais, a solicitação mais recente costuma ser a
    # mais próxima da manutenção/cadastro que o usuário quer conferir.
    report["_SORT_DATA"] = report["RELATORIO_CH_DATA_SORT"].fillna("").astype(str)
    report["_SORT_SOL"] = pd.to_numeric(report["RELATORIO_CH_SOLICITACAO_SORT"], errors="coerce").fillna(0)
    report = report.sort_values(["_SORT_DATA", "_SORT_SOL"], ascending=[False, False], kind="mergesort")

    records_by_material: Dict[str, List[Dict[str, str]]] = {}
    for _, record in report.iterrows():
        mat = strip_material_key(record.get("MATNR_KEY", ""))
        centro_ch = center4_from_text(record.get("RELATORIO_CH_CENTRO", ""))
        if not mat:
            continue
        payload = {col: clean_display(record.get(col, "")) for col in report.columns}
        payload["_CENTRO_CH_KEY"] = centro_ch
        records_by_material.setdefault(mat, []).append(payload)

    matched_materials: set[str] = set()
    result["_RELATORIO_CH_MAT_KEY"] = result.apply(
        lambda row: strip_material_key(row.get("MATNR_KEY", "")) or strip_material_key(row.get("CODIGO_MATERIAL", "")),
        axis=1,
    )

    def first_parseable_date(values: Iterable[object]) -> Optional[pd.Timestamp]:
        """Pega a primeira data válida de uma lista, usada para comparar SAP x CH."""
        for value in values:
            parsed = parse_ch_sort_date(value)
            if parsed is not None:
                return parsed
        return None

    for mat, item_rows in result.groupby("_RELATORIO_CH_MAT_KEY", sort=False):
        mat = strip_material_key(mat)
        if not mat or mat not in records_by_material:
            continue

        sap_centers = [
            center4_from_text(value)
            for value in item_rows.get("CENTRO", pd.Series([], dtype=str)).tolist()
            if center4_from_text(value)
        ]
        sap_centers = list(dict.fromkeys(sap_centers))

        records = records_by_material[mat]
        exact_records = [record for record in records if record.get("_CENTRO_CH_KEY") and record.get("_CENTRO_CH_KEY") in sap_centers]
        record = exact_records[0] if exact_records else next((r for r in records if r.get("_CENTRO_CH_KEY")), records[0])
        centro_ch = center4_from_text(record.get("RELATORIO_CH_CENTRO", "")) or record.get("_CENTRO_CH_KEY", "")

        sap_date_values: List[object] = []
        if "DATA_CADASTRO_SAP_SORT" in item_rows.columns:
            sap_date_values.extend(item_rows["DATA_CADASTRO_SAP_SORT"].tolist())
        if "DATA_CADASTRO_SAP" in item_rows.columns:
            sap_date_values.extend(item_rows["DATA_CADASTRO_SAP"].tolist())
        sap_created_at = first_parseable_date(sap_date_values)
        sap_created_text = ""
        if "DATA_CADASTRO_SAP" in item_rows.columns:
            for value in item_rows["DATA_CADASTRO_SAP"].tolist():
                sap_created_text = clean_display(value)
                if sap_created_text:
                    break

        # Além da solicitação principal, guardamos um sinal curto quando existe
        # uma CH encerrada depois da criação SAP. Isso evita esconder manutenção,
        # alteração ou análise de NCM feita após o cadastro original.
        post_records: List[Dict[str, str]] = []
        if sap_created_at is not None:
            for candidate in records:
                ch_created_at = parse_ch_sort_date(candidate.get("RELATORIO_CH_DATA_SORT", "")) or parse_ch_sort_date(candidate.get("RELATORIO_CH_DATA_CRIACAO", ""))
                if ch_created_at is not None and ch_created_at > sap_created_at and is_ch_followup_after_creation(candidate):
                    post_records.append(candidate)
        post_record = post_records[0] if post_records else None
        latest_record = records[0] if records else record
        latest_text = " - ".join(
            part
            for part in [
                clean_display(latest_record.get("RELATORIO_CH_SOLICITACAO", "")),
                clean_display(latest_record.get("RELATORIO_CH_DATA_CRIACAO", "")),
                clean_display(latest_record.get("RELATORIO_CH_WORKFLOW", "")),
            ]
            if part
        )

        if centro_ch and centro_ch in sap_centers:
            candidate_indexes = [
                idx for idx, centro in item_rows["CENTRO"].items()
                if center4_from_text(centro) == centro_ch
            ]
            target_idx = candidate_indexes[0] if candidate_indexes else item_rows.index[0]
            obs = ""
        else:
            target_idx = item_rows.index[0]
            solicitacao = clean_display(record.get("RELATORIO_CH_SOLICITACAO", ""))
            prefix = f"Solicitação CH {solicitacao}" if solicitacao else "Solicitação CH"
            if centro_ch and sap_centers:
                if len(sap_centers) == 1:
                    obs = f"{prefix} está no centro CH {centro_ch}; no SAP desta busca, o material apareceu somente no centro {sap_centers[0]}. Não houve centro igual entre SAP e CH."
                else:
                    obs = f"{prefix} está no centro CH {centro_ch}; no SAP desta busca, o material apareceu nos centros {' | '.join(sap_centers)}. Não houve centro igual entre SAP e CH."
            elif centro_ch:
                obs = f"{prefix} está no centro CH {centro_ch}; a linha SAP desta busca está sem centro para comparar."
            elif sap_centers:
                obs = f"{prefix} localizada para o material, mas o relatório CH não informa centro; centros SAP desta busca: {' | '.join(sap_centers)}."
            else:
                obs = f"{prefix} localizada para o material, mas não há centro CH nem centro SAP para comparar nesta busca."

        matched_materials.add(mat)
        for col in RELATORIO_CH_MERGE_COLUMNS:
            if col == "RELATORIO_CH_OBSERVACAO_CENTRO":
                continue
            result.at[target_idx, col] = clean_display(record.get(col, ""))
        result.at[target_idx, "RELATORIO_CH_OBSERVACAO_CENTRO"] = obs
        result.at[target_idx, "RELATORIO_CH_QTD_ENCERRADAS"] = str(len(records))
        result.at[target_idx, "RELATORIO_CH_ULTIMA_ENCERRADA"] = latest_text
        if post_record:
            post_sol = clean_display(post_record.get("RELATORIO_CH_SOLICITACAO", ""))
            post_date = clean_display(post_record.get("RELATORIO_CH_DATA_CRIACAO", ""))
            post_workflow = clean_display(post_record.get("RELATORIO_CH_WORKFLOW", ""))
            result.at[target_idx, "RELATORIO_CH_POS_CADASTRO"] = "ATENÇÃO"
            result.at[target_idx, "RELATORIO_CH_POS_CADASTRO_SOLICITACAO"] = post_sol
            result.at[target_idx, "RELATORIO_CH_POS_CADASTRO_DATA"] = post_date
            result.at[target_idx, "RELATORIO_CH_POS_CADASTRO_WORKFLOW"] = post_workflow
            parts = [part for part in [post_sol, post_date, post_workflow] if part]
            result.at[target_idx, "RELATORIO_CH_POS_CADASTRO_OBSERVACAO"] = (
                "Solicitação CH encerrada posterior ao cadastro SAP"
                + (f" ({sap_created_text})" if sap_created_text else "")
                + (f": {' - '.join(parts)}." if parts else ".")
                + " Conferir se houve alteração, análise de NCM ou manutenção depois da criação do material."
            )

    result.attrs["relatorio_ch_materiais_encontrados"] = len(matched_materials)
    result = result.drop(columns=["_RELATORIO_CH_MAT_KEY"], errors="ignore")
    return result



def apply_zauspmat_complement(cl30n_base: pd.DataFrame, zauspmat: Optional[pd.DataFrame]) -> Tuple[pd.DataFrame, int]:
    """Complementa lacunas da CL30N com ZAUSPMAT sem sobrescrever a CL30N.

    A regra é conservadora: se a CL30N já trouxe valor, ele permanece como fonte
    principal. A ZAUSPMAT entra apenas para preencher campos vazios e deixa um
    rastro em ZAUSPMAT_COMPLEMENTO para ser visto nos detalhes do material.
    """
    if cl30n_base is None:
        return pd.DataFrame(), 0

    merged = cl30n_base.copy()
    if "ZAUSPMAT_COMPLEMENTO" not in merged.columns:
        merged["ZAUSPMAT_COMPLEMENTO"] = ""

    if zauspmat is None or zauspmat.empty or "MATNR_KEY" not in merged.columns:
        return merged, 0

    z = zauspmat.copy()
    if "MATNR_KEY" not in z.columns or z.empty:
        return merged, 0

    merged = merged.merge(z, how="left", on="MATNR_KEY", suffixes=("", "_ZAUSPMAT_JOIN"))

    complement_map = [
        ("CAS", "ZAUSPMAT_CAS", "CAS"),
        ("DCB", "ZAUSPMAT_DCB", "DCB"),
        ("LISTA_CONTROLE_PORTARIA", "ZAUSPMAT_LISTA_CONTROLE_PORTARIA", "Lista Controle/Portaria"),
        ("CONTROLADO", "ZAUSPMAT_CONTROLADO", "Controlado"),
        ("CONTROLADO_ORIGINAL", "ZAUSPMAT_CONTROLADO_ORIGINAL", "Controlado original"),
        ("FISCALIZACAO", "ZAUSPMAT_FISCALIZACAO", "Tipo de fiscalização"),
        ("APRESENTACAO", "ZAUSPMAT_APRESENTACAO", "Apresentação"),
    ]

    filled_by_row = pd.Series("", index=merged.index, dtype="object")
    for target_col, source_col, label in complement_map:
        if source_col not in merged.columns:
            continue
        if target_col not in merged.columns:
            merged[target_col] = ""
        target_blank = merged[target_col].fillna("").astype(str).map(clean_display).eq("")
        source_has_value = merged[source_col].fillna("").astype(str).map(clean_display).ne("")
        fill_mask = target_blank & source_has_value
        if not fill_mask.any():
            continue
        merged.loc[fill_mask, target_col] = merged.loc[fill_mask, source_col].map(clean_display)
        for idx in merged.index[fill_mask]:
            filled_by_row.at[idx] = append_match_label(filled_by_row.at[idx], f"{label} pela ZAUSPMAT ({source_col})")

    has_complement = filled_by_row.map(clean_display).ne("")
    if has_complement.any():
        merged.loc[has_complement, "ZAUSPMAT_COMPLEMENTO"] = [
            append_match_label(existing, complement)
            for existing, complement in zip(
                merged.loc[has_complement, "ZAUSPMAT_COMPLEMENTO"].tolist(),
                filled_by_row.loc[has_complement].tolist(),
            )
        ]

    # Recalcula chaves normalizadas para que a pesquisa por CAS/DCB encontre
    # materiais que só ganharam CAS/DCB pelo complemento ZAUSPMAT.
    if "CAS" in merged.columns:
        merged["CAS_NORM"] = merged["CAS"].map(normalize_cas)
    if "DCB" in merged.columns:
        merged["DCB_NORM"] = merged["DCB"].map(normalize_dcb)

    technical_keep = [
        "ZAUSPMAT_COMPLEMENTO", "ZAUSPMAT_GGREM", "ZAUSPMAT_NOME_GENERICO",
        "ZAUSPMAT_ESTADO_FISICO", "ZAUSPMAT_FORMA_FARMACEUTICA", "ZAUSPMAT_LIMS",
        "ZAUSPMAT_PROPAGADO", "ZAUSPMAT_UDATE", "ZAUSPMAT_UTIME", "ZAUSPMAT_ERNAM",
        "ZAUSPMAT_AENAM", "ZAUSPMAT_ATWRT_OLD",
    ]
    drop_cols = [
        col for col in merged.columns
        if col.startswith("ZAUSPMAT_") and col not in technical_keep
    ]
    merged = merged.drop(columns=drop_cols, errors="ignore")
    complemented_materials = int(merged.loc[has_complement, "MATNR_KEY"].astype(str).nunique()) if has_complement.any() else 0
    return merged, complemented_materials

def build_results(
    query: str,
    search_type: str,
    cl30n: Optional[pd.DataFrame],
    mara: Optional[pd.DataFrame],
    marc: Optional[pd.DataFrame],
    mbew: Optional[pd.DataFrame],
    textos: Optional[pd.DataFrame] = None,
    dcb_anvisa: Optional[pd.DataFrame] = None,
    relatorio_ch: Optional[pd.DataFrame] = None,
    zauspmat: Optional[pd.DataFrame] = None,
    text_query: str = "",
) -> Tuple[pd.DataFrame, Dict[str, int]]:
    """Executa a consulta principal e consolida as tabelas carregadas.

    Fluxo resumido:
    1. Filtra a CL30N por CAS/DCB e/ou texto/código.
    2. Usa os materiais encontrados como chave.
    3. Complementa lacunas da CL30N com ZAUSPMAT, sem sobrescrever a CL30N.
    4. Cruza MARA, MARC, MBEW, TEXTOS, DCB Anvisa e relatório CH.
    5. Calcula alertas de NCM divergente e qualidade cadastral.
    6. Retorna o DataFrame final e estatísticas para o rodapé.
    """
    stats = {
        "materiais_cl30n": 0,
        "materiais_com_mara": 0,
        "materiais_com_marc": 0,
        "materiais_com_mbew": 0,
        "termos_pesquisados": 0,
        "termos_cas_dcb_localizados": 0,
        "base_dcb_anvisa": 0,
        "base_relatorio_ch": 0,
        "materiais_com_relatorio_ch": 0,
        "materiais_com_zauspmat": 0,
    }
    if cl30n is None or cl30n.empty:
        return pd.DataFrame(columns=RESULT_COLUMNS), stats

    base = cl30n.copy()
    base, zauspmat_complemented = apply_zauspmat_complement(base, zauspmat)
    stats["materiais_com_zauspmat"] = zauspmat_complemented
    query = clean_display(query)
    text_query = clean_display(text_query)
    query_terms = split_mass_search_terms(query)
    stats["termos_pesquisados"] = len(query_terms)

    if not query_terms and not text_query:
        return pd.DataFrame(columns=RESULT_COLUMNS), stats

    cas_dcb_mask, cas_dcb_labels, found_terms = build_cas_dcb_match_mask(base, query_terms, search_type)
    stats["termos_cas_dcb_localizados"] = found_terms

    text_mask = pd.Series(False, index=base.index)
    if text_query:
        # A busca textual é complementar: ela procura dentro da CL30N, TEXTOS e
        # MARA. Quando CAS/DCB e texto estão preenchidos, o resultado é união,
        # não interseção. Isso permite pesquisar "etanol" e também colar CAS em lote.
        cl30n_text_mask = build_free_text_mask(base, text_query)
        text_match_keys = build_text_match_keys(textos, text_query)
        mara_match_keys = build_mara_match_keys(mara, text_query)
        all_text_keys = text_match_keys | mara_match_keys
        if all_text_keys:
            key_mask = base["MATNR_KEY"].astype(str).isin(all_text_keys)
            text_mask = cl30n_text_mask | key_mask
        else:
            text_mask = cl30n_text_mask

    if query_terms and text_query:
        mask = cas_dcb_mask | text_mask
    elif query_terms:
        mask = cas_dcb_mask
    else:
        mask = text_mask

    matched = base.loc[mask].copy()
    matched["MATCH_POR"] = ""
    if query_terms and not matched.empty:
        matched["MATCH_POR"] = cas_dcb_labels.loc[matched.index].fillna("").astype(str)
    if text_query and not matched.empty:
        text_idx = matched.index.intersection(text_mask[text_mask].index)
        for idx in text_idx:
            matched.at[idx, "MATCH_POR"] = append_match_label(matched.at[idx, "MATCH_POR"], "Texto/Código")

    if matched.empty:
        return pd.DataFrame(columns=RESULT_COLUMNS), stats

    stats["materiais_cl30n"] = matched["MATNR_KEY"].nunique()
    matched_keys = set(matched["MATNR_KEY"].astype(str).tolist())

    if mara is not None and not mara.empty:
        stats["materiais_com_mara"] = mara[mara["MATNR_KEY"].astype(str).isin(matched_keys)]["MATNR_KEY"].nunique()
    if marc is not None and not marc.empty:
        stats["materiais_com_marc"] = marc[marc["MATNR_KEY"].astype(str).isin(matched_keys)]["MATNR_KEY"].nunique()
    if mbew is not None and not mbew.empty:
        stats["materiais_com_mbew"] = mbew[mbew["MATNR_KEY"].astype(str).isin(matched_keys)]["MATNR_KEY"].nunique()

    centers_parts: List[pd.DataFrame] = []
    if marc is not None and not marc.empty:
        centers_parts.append(marc[["MATNR_KEY", "CENTRO"]].assign(ORIGEM="MARC"))
    if mbew is not None and not mbew.empty:
        centers_parts.append(mbew[["MATNR_KEY", "CENTRO"]].assign(ORIGEM="MBEW"))

    if centers_parts:
        # Centros podem aparecer pela MARC, pela MBEW ou pelas duas. Mantemos a
        # origem para o detalhe explicar de onde veio a linha do centro.
        centers = pd.concat(centers_parts, ignore_index=True).drop_duplicates()
        centers = centers[centers["MATNR_KEY"].astype(str).isin(matched_keys)].copy()
        if not centers.empty:
            centers = (
                centers.groupby(["MATNR_KEY", "CENTRO"], dropna=False)["ORIGEM"]
                .apply(lambda s: "+".join(sorted(set(s.astype(str)))))
                .reset_index()
                .rename(columns={"ORIGEM": "ORIGEM_CENTRO"})
            )
            result = matched.merge(centers, how="left", on="MATNR_KEY")
        else:
            result = matched.copy()
            result["CENTRO"] = ""
            result["ORIGEM_CENTRO"] = "Sem centro na MARC/MBEW anexada"
    else:
        result = matched.copy()
        result["CENTRO"] = ""
        result["ORIGEM_CENTRO"] = "MARC/MBEW não anexadas"

    if mara is not None and not mara.empty:
        result = result.merge(mara, how="left", on="MATNR_KEY")

    if marc is not None and not marc.empty:
        result = result.merge(marc, how="left", on=["MATNR_KEY", "CENTRO"], suffixes=("", "_MARC"))

    if mbew is not None and not mbew.empty:
        result = result.merge(mbew, how="left", on=["MATNR_KEY", "CENTRO"], suffixes=("", "_MBEW"))

    if textos is not None and not textos.empty:
        result = result.merge(textos, how="left", on="MATNR_KEY")

    if dcb_anvisa is not None and not dcb_anvisa.empty:
        stats["base_dcb_anvisa"] = len(dcb_anvisa)
        result = apply_dcb_anvisa_validation(result, dcb_anvisa)
    else:
        result = apply_dcb_anvisa_validation(result, None)

    if relatorio_ch is not None and not relatorio_ch.empty:
        stats["base_relatorio_ch"] = len(relatorio_ch)
        result = apply_relatorio_ch_enrichment(result, relatorio_ch)
        stats["materiais_com_relatorio_ch"] = int(result.attrs.get("relatorio_ch_materiais_encontrados", 0))
    else:
        result = apply_relatorio_ch_enrichment(result, None)

    if "CODIGO_MATERIAL_MARA" in result.columns:
        result["CODIGO_MATERIAL"] = result["CODIGO_MATERIAL"].where(
            result["CODIGO_MATERIAL"].astype(str).str.strip().ne(""), result["CODIGO_MATERIAL_MARA"]
        )
    if "CODIGO_MATERIAL" in result.columns:
        result["CODIGO_MATERIAL"] = result["CODIGO_MATERIAL"].map(strip_material_key)

    if "NOME_MATERIAL_MARA" not in result.columns:
        result["NOME_MATERIAL_MARA"] = ""
    if "DENOMINACAO_CL30N" not in result.columns:
        result["DENOMINACAO_CL30N"] = ""
    if "NOME_CL30N" not in result.columns:
        result["NOME_CL30N"] = ""

    # Descrição é uma visão consolidada para leitura: prioriza o texto breve da
    # MARA, mas usa CL30N/TEXTOS quando a MARA vier vazia. Isso não muda regras
    # fiscais/regulatórias; é só para o usuário conseguir reconhecer o material.
    result["NOME_MATERIAL"] = result["NOME_MATERIAL_MARA"].fillna("").map(clean_display)
    nome_blank = result["NOME_MATERIAL"].astype(str).str.strip().eq("")
    result.loc[nome_blank, "NOME_MATERIAL"] = result.loc[nome_blank, "DENOMINACAO_CL30N"].fillna("").map(clean_display)
    nome_blank = result["NOME_MATERIAL"].astype(str).str.strip().eq("")
    result.loc[nome_blank, "NOME_MATERIAL"] = result.loc[nome_blank, "NOME_CL30N"].fillna("").map(clean_display)
    if "DESCRICAO_TEXTOS" not in result.columns:
        result["DESCRICAO_TEXTOS"] = ""
    nome_blank = result["NOME_MATERIAL"].astype(str).str.strip().eq("")
    result.loc[nome_blank, "NOME_MATERIAL"] = result.loc[nome_blank, "DESCRICAO_TEXTOS"].fillna("").map(clean_display)

    if "UNIDADE_MEDIDA" not in result.columns:
        result["UNIDADE_MEDIDA"] = ""
    if "UNIDADE_TEXTOS" in result.columns:
        # Unidade também é tratada como apoio visual. Se a MARA não trouxe valor,
        # usamos TEXTOS para não deixar a tela muda, mas campos oficiais como NCM,
        # controle, lista/portaria, CAS e DCB continuam presos às suas fontes.
        unidade_blank = result["UNIDADE_MEDIDA"].astype(str).str.strip().eq("")
        result.loc[unidade_blank, "UNIDADE_MEDIDA"] = result.loc[unidade_blank, "UNIDADE_TEXTOS"].fillna("").map(clean_display)

    if "NCM" not in result.columns:
        result["NCM"] = ""
    result["NCM"] = result["NCM"].fillna("").map(clean_display)

    # Regra de origem: NCM vem da MARC no casamento exato material + centro.
    # Não herdamos NCM de outro centro do mesmo material, porque isso mascara
    # casos em que o STEUC/NCM realmente está vazio ou ausente para aquele centro.

    # Colunas consolidadas para a visão principal da tela.
    cas_series = result["CAS"] if "CAS" in result.columns else pd.Series([""] * len(result), index=result.index)
    dcb_series = result["DCB"] if "DCB" in result.columns else pd.Series([""] * len(result), index=result.index)
    result["CAS_DCB"] = [combine_non_empty(cas, dcb) for cas, dcb in zip(cas_series.tolist(), dcb_series.tolist())]
    if "UNIDADE_MEDIDA" not in result.columns:
        result["UNIDADE_MEDIDA"] = ""
    mtorg_series = result["MTORG"] if "MTORG" in result.columns else pd.Series([""] * len(result), index=result.index)
    result["ORIGEM"] = mtorg_series.fillna("").map(clean_display)
    if "SOLICITACAO_PADRONIZACAO" not in result.columns:
        result["SOLICITACAO_PADRONIZACAO"] = ""

    for col in RESULT_COLUMNS:
        if col not in result.columns:
            result[col] = ""

    result = result[RESULT_COLUMNS].fillna("")
    # As regras abaixo são recalculadas no fim para considerar o resultado já
    # consolidado por centro, NCM, textos e DCB Anvisa.
    result = apply_concentration_hints(result)
    result = apply_ncm_divergence_flags(result)
    result = apply_substance_consistency_flags(result)
    result = apply_registration_quality_flags(result)
    result = result.drop_duplicates()
    result = result.sort_values(by=["CODIGO_MATERIAL", "CENTRO", "NCM"], na_position="last")
    return result, stats


# =========================================================
# Avaliacao opcional de NCM embutida no programa
# =========================================================
#
# Esta parte é propositalmente "apoio", não motor de decisão. Ela olha campos
# mínimos e tenta sugerir direção usando uma base local/cache. O NCM oficial
# continua dependendo da avaliação fiscal/cadastral e das fontes oficiais.


NCM_STOPWORDS = {
    "a", "o", "os", "as", "de", "da", "do", "das", "dos", "e", "em", "para", "por",
    "com", "sem", "um", "uma", "uns", "umas", "na", "no", "nas", "nos", "ou", "tipo",
    "modelo", "marca", "linha", "item", "peca", "peça", "produto", "material", "sap", "atual",
    "descricao", "descrição", "codigo", "código", "ncm", "cas", "dcb", "marc", "steuc", "mbew",
    "mtuse", "mtorg", "controlado", "fiscalizacao", "fiscalização", "portaria", "lista",
}

NCM_EQUIVALENTS = {
    "hidroxido": {"hidroxido", "hidróxido", "soda", "caustica", "cáustica"},
    "sodio": {"sodio", "sódio", "sodium"},
    "solucao": {"solucao", "solução", "solution", "aquosa", "aquoso"},
    "acido": {"acido", "ácido", "acid"},
    "reagente": {"reagente", "reagent"},
    "farmaceutico": {"farmaceutico", "farmacêutico", "pharma"},
    "quimico": {"quimico", "químico", "chemical"},
    "solvente": {"solvente", "solvent"},
    "alcool": {"alcool", "álcool", "alcohol"},
    "etilico": {"etilico", "etílico", "ethyl"},
}

NCM_PREFIX_HINTS = {
    "quimico_geral": {
        "cues": {"hidroxido", "sodio", "acido", "reagente", "solucao", "quimico", "solvente", "alcool", "etilico"},
        "boost_prefixes": {"28", "29", "38"},
        "penalize_prefixes": {"84", "85", "90", "39", "48"},
    },
    "farmaceutico": {
        "cues": {"farmaceutico", "api", "ativo", "excipiente", "medicamento"},
        "boost_prefixes": {"30", "29", "35", "38"},
        "penalize_prefixes": {"84", "85", "90"},
    },
}


@dataclass
class EmbeddedNcmEntry:
    """Uma posição NCM local já preparada para busca e pontuação.

    Guardamos tanto o código formatado quanto os tokens da descrição para não
    recalcular tudo a cada material analisado.
    """
    codigo: str
    codigo_digits: str
    descricao: str
    tokens: set[str] = field(default_factory=set)
    expanded_tokens: set[str] = field(default_factory=set)


class EmbeddedNcmEngine:
    """Motor local de sugestão NCM. Não é classificação fiscal definitiva.

    Ele evita depender de uma API própria para funcionar. Quando houver base
    local/cache disponível, carrega os itens e calcula candidatos por texto,
    prefixos e pistas. É útil para triagem, não para classificação automática.
    """

    def __init__(self) -> None:
        """Inicializa o motor sem carregar a base até alguém pedir avaliação."""
        self.entries: List[EmbeddedNcmEntry] = []
        self.loaded = False

    def cache_path(self) -> Path:
        """Local esperado da base NCM em cache nesta máquina."""
        return get_config_dir() / "ncm_cache_siscomex.json"

    def load(self, force_refresh: bool = False) -> None:
        """Carrega a base NCM local já salva, sem download automático na beta."""
        cache = self.cache_path()
        payload: Any
        if not cache.exists():
            raise RuntimeError("Base NCM local não encontrada. Download automático desativado na versão beta.")
        payload = json.loads(cache.read_text(encoding="utf-8"))

        self.entries = self._parse_entries(payload)
        self.loaded = True

    def _parse_entries(self, payload: Any) -> List[EmbeddedNcmEntry]:
        """Lê JSONs de NCM em formatos diferentes e extrai código + descrição."""
        items: List[Tuple[str, str]] = []

        def walk(node: Any) -> None:
            if isinstance(node, dict):
                lower_keys = {str(k).lower(): k for k in node.keys()}
                code_key = next((lower_keys[k] for k in lower_keys if k in {"codigo", "codigoncm", "ncm", "code", "co_ncm"}), None)
                desc_key = next((lower_keys[k] for k in lower_keys if k in {"descricao", "descricaoncm", "descr", "description", "no_ncm"}), None)
                if code_key and desc_key:
                    code = ncm_only_digits(str(node.get(code_key, "")))
                    desc = clean_display(node.get(desc_key, ""))
                    if code and desc:
                        items.append((code, desc))
                for value in node.values():
                    walk(value)
            elif isinstance(node, list):
                for value in node:
                    walk(value)

        walk(payload)
        dedup: Dict[str, str] = {}
        for code, desc in items:
            dedup[code] = desc

        entries: List[EmbeddedNcmEntry] = []
        for code, desc in dedup.items():
            if len(code) != 8:
                continue
            tokens = set(ncm_tokenize(desc))
            expanded = ncm_expand_tokens(tokens)
            entries.append(
                EmbeddedNcmEntry(
                    codigo=ncm_format_code(code),
                    codigo_digits=code,
                    descricao=desc,
                    tokens=tokens,
                    expanded_tokens=expanded,
                )
            )
        return entries

    def classify(self, descricao: str, top_k: int = 3) -> List[Dict[str, object]]:
        """Pontua os NCMs mais parecidos com a descrição do material.

        A pontuação usa texto, sinônimos simples e pistas de família fiscal. O
        retorno é explicativo para apoiar triagem, não para gravar cadastro.
        """
        if not self.loaded:
            self.load(force_refresh=False)
        query_tokens = ncm_expand_tokens(set(ncm_tokenize(descricao)))
        if not query_tokens:
            return []

        active_domains = ncm_active_domains(query_tokens)
        scored: List[Dict[str, object]] = []
        for entry in self.entries:
            score, pistas = ncm_score_entry(query_tokens, active_domains, entry)
            if score <= 0:
                continue
            scored.append(
                {
                    "codigo": entry.codigo,
                    "descricao": entry.descricao,
                    "score": round(score, 2),
                    "confianca": "baixa",
                    "pistas": pistas,
                    "match_tokens": sorted(query_tokens.intersection(entry.expanded_tokens)),
                }
            )

        scored.sort(key=lambda item: float(item["score"]), reverse=True)
        top = scored[:top_k]
        best = float(top[0]["score"]) if top else 0.0
        for item in top:
            score = float(item["score"])
            if score >= 180 or (best and score >= best * 0.90):
                item["confianca"] = "alta"
            elif score >= 90 or (best and score >= best * 0.72):
                item["confianca"] = "media"
            else:
                item["confianca"] = "baixa"
        return top


NCM_ENGINE = EmbeddedNcmEngine()


def ncm_only_digits(value: str) -> str:
    """Remove tudo que não for dígito de um código NCM."""
    return "".join(ch for ch in str(value) if ch.isdigit())


def ncm_format_code(code: str) -> str:
    """Formata NCM de 8 dígitos como 0000.00.00 para leitura e exportação."""
    code = ncm_only_digits(code)
    if len(code) == 8:
        return f"{code[:4]}.{code[4:6]}.{code[6:]}"
    return code


def ncm_normalize_text(text: object) -> str:
    """Prepara descrição NCM/material para tokenização sem perder termos úteis."""
    s = strip_accents(str(text or "")).lower()
    s = s.replace("hidróxido", "hidroxido").replace("sódio", "sodio")
    s = s.replace("solução", "solucao").replace("cáustica", "caustica")
    s = re.sub(r"[^a-z0-9_\s]", " ", s)
    s = re.sub(r"\s+", " ", s).strip()
    return s


def ncm_tokenize(text: object) -> List[str]:
    """Quebra texto em termos relevantes para comparar material x NCM."""
    normalized = ncm_normalize_text(text)
    tokens: List[str] = []
    for token in normalized.split():
        if not token or token in NCM_STOPWORDS:
            continue
        if len(token) <= 1:
            continue
        for suffix in ("coes", "cao", "s", "es"):
            if token.endswith(suffix) and len(token) > len(suffix) + 2:
                token = token[: -len(suffix)]
                break
        tokens.append(token)
    return tokens


def ncm_expand_tokens(tokens: set[str]) -> set[str]:
    """Acrescenta equivalências simples, como sódio/sodium e solução/solution."""
    out = set(tokens)
    for token in list(tokens):
        for key, equivalents in NCM_EQUIVALENTS.items():
            if token == key or token in equivalents:
                out.add(key)
                out.update(equivalents)
    return out


def ncm_active_domains(query_tokens: set[str]) -> Dict[str, float]:
    """Identifica pistas de domínio para dar peso a famílias NCM prováveis."""
    domains: Dict[str, float] = {}
    for name, profile in NCM_PREFIX_HINTS.items():
        hits = query_tokens.intersection(profile["cues"])
        if hits:
            domains[name] = float(len(hits) * 20)
    return domains


def ncm_score_entry(query_tokens: set[str], active_domains: Dict[str, float], entry: EmbeddedNcmEntry) -> Tuple[float, List[str]]:
    """Calcula pontuação e pistas usadas para sugerir um NCM candidato."""
    overlap = query_tokens.intersection(entry.expanded_tokens)
    score = float(len(overlap) * 18)
    pistas: List[str] = []

    if overlap:
        pistas.append("tokens em comum: " + ", ".join(sorted(overlap)[:8]))
        score += (len(overlap) / max(1, len(query_tokens))) * 45

    if {"hidroxido", "sodio"}.issubset(query_tokens):
        if entry.codigo_digits == "28151200" and query_tokens.intersection({"solucao", "solution", "aquosa", "aquoso"}):
            score += 260
            pistas.append("regra química: hidróxido de sódio em solução -> 2815.12.00")
        elif entry.codigo_digits == "28151100":
            score += 180
            pistas.append("regra química: hidróxido de sódio sólido -> 2815.11.00")
        elif entry.codigo_digits.startswith("2815"):
            score += 110
            pistas.append("família 2815 alinhada a hidróxido de sódio")
        elif entry.codigo_digits.startswith(("84", "85", "90", "39", "48")):
            score -= 80

    if "acido" in query_tokens and entry.codigo_digits.startswith(("28", "29")):
        score += 40
        pistas.append("família química alinhada a ácido/substância química")

    if query_tokens.intersection({"reagente", "quimico", "chemical"}) and entry.codigo_digits.startswith(("28", "29", "38")):
        score += 35
        pistas.append("família química alinhada a reagente/substância")

    if query_tokens.intersection({"farmaceutico", "api", "ativo", "excipiente"}) and entry.codigo_digits.startswith(("29", "30", "35", "38")):
        score += 30
        pistas.append("família alinhada a contexto farmacêutico")

    for domain_name, weight in active_domains.items():
        profile = NCM_PREFIX_HINTS[domain_name]
        if any(entry.codigo_digits.startswith(prefix) for prefix in profile["boost_prefixes"]):
            score += min(60, weight)
            pistas.append(f"prefixo alinhado ao domínio {domain_name}")
        if any(entry.codigo_digits.startswith(prefix) for prefix in profile["penalize_prefixes"]):
            score -= min(45, weight)

    return score, dedupe_text_list(pistas)


def dedupe_text_list(values: List[str]) -> List[str]:
    """Remove textos repetidos preservando a ordem original."""
    seen = set()
    out = []
    for value in values:
        if value and value not in seen:
            seen.add(value)
            out.append(value)
    return out



# =========================================================
# Validação de dados mínimos para apoio à análise de NCM
# =========================================================


def row_clean(row: pd.Series, col: str) -> str:
    """Lê uma coluna da linha com limpeza e proteção contra campos ausentes."""
    try:
        return clean_display(row.get(col, ""))
    except Exception:
        return ""


def has_row_value(row: pd.Series, col: str) -> bool:
    """Verifica se a linha possui valor útil em uma coluna de regra."""
    return not is_blank(row_clean(row, col))


def infer_material_ncm_profile(row: pd.Series) -> Dict[str, str]:
    """Identifica a categoria de análise usando tipo SAP e texto do item.

    A regra usa sinais simples: tipo de material, descrição, classe, ingredientes
    e DCB. Isso direciona quais campos mínimos fazem sentido para cada cenário.
    """
    tipo_raw = row_clean(row, "TIPO_MATERIAL")
    tipo = normalize_dcb(tipo_raw)
    text = normalize_dcb(" ".join([
        tipo_raw,
        row_clean(row, "NOME_MATERIAL"),
        row_clean(row, "CLASSE_CL30N"),
        row_clean(row, "INGREDIENTES"),
        row_clean(row, "TIPO_REGISTRO"),
    ]))

    if tipo.startswith("PAD") or "PADRAO" in text or "PADRÃO" in text:
        return {"categoria": "Padrão analítico", "sigla": "PADRÃO", "perfil": "padrao_analitico"}
    if tipo.startswith("REA") or "REAG" in tipo or "REAGENTE" in text:
        return {"categoria": "Reagente", "sigla": "REAG", "perfil": "reagente"}
    if tipo.startswith("MP") or "MATERIA PRIMA" in text or "IFA" in text or "EXCIPIENTE" in text:
        if "IFA" in text or "ATIVO" in text or row_clean(row, "DCB"):
            return {"categoria": "Matéria-prima IFA", "sigla": "MP", "perfil": "mp_ifa"}
        return {"categoria": "Matéria-prima excipiente", "sigla": "MP", "perfil": "mp_excipiente"}
    if tipo.startswith("PSA") or "SEMI ACAB" in text or "SEMIACAB" in text or "BULK" in text:
        return {"categoria": "Medicamento semi-acabado", "sigla": "PSA", "perfil": "medicamento_semiacabado"}
    if tipo.startswith("COS") or "COSMET" in text:
        return {"categoria": "Cosmético acabado", "sigla": "COS", "perfil": "cosmetico_acabado"}
    if tipo.startswith("EMB") or "EMBALAGEM" in text or "FRASCO" in text or "TAMPA" in text or "CARTUCHO" in text:
        return {"categoria": "Embalagem", "sigla": "EMB", "perfil": "embalagem"}
    if tipo.startswith("PA") or "MEDICAMENTO" in text or "PRODUTO ACABADO" in text:
        if "MEDICAMENTO" in text or "FARMACEUTICO" in text or "FARMACÊUTICO" in text:
            return {"categoria": "Medicamento acabado", "sigla": "PA", "perfil": "medicamento_acabado"}
        return {"categoria": "Produto acabado diverso", "sigla": "PA", "perfil": "produto_acabado_diverso"}
    return {"categoria": "Tipo não identificado", "sigla": tipo_raw, "perfil": "generico"}


def validate_minimum_ncm_fields(row: pd.Series) -> Dict[str, str]:
    """Valida dados mínimos para avaliar NCM com mais segurança.

    A pergunta respondida aqui é: "o analista tem informação suficiente para
    começar a análise?". Se faltam CAS, composição, pureza ou ingredientes,
    a sugestão de NCM perde confiança.
    """
    profile = infer_material_ncm_profile(row)
    perfil = profile["perfil"]
    missing: List[str] = []

    def require(label: str, *cols: str) -> None:
        if not any(has_row_value(row, col) for col in cols):
            missing.append(label)

    # Regras por tipo/sigla.
    if perfil in {"padrao_analitico", "reagente"}:
        require("Nome do material", "NOME_MATERIAL")
        require("CAS ou estrutura molecular", "CAS", "ESTRUTURA_MOLECULAR")
        require("Nome fabricante", "NOME_FABRICANTE")
        require("Pureza", "PUREZA")
        recomendacao = "Avaliar como substância/reagente. Confirmar CAS/estrutura e pureza; não assumir NCM do fármaco automaticamente."
    elif perfil in {"mp_ifa", "mp_excipiente"}:
        require("Nome do material", "NOME_MATERIAL")
        require("CAS", "CAS")
        require("Nome fabricante", "NOME_FABRICANTE")
        require("Pureza", "PUREZA")
        recomendacao = "Avaliar como matéria-prima por CAS/DCB, estrutura química, fabricante e pureza/concentração."
    elif perfil in {"medicamento_semiacabado", "medicamento_acabado"}:
        require("Ingrediente(s)/ativo(s) farmacêutico(s)", "INGREDIENTES", "DCB")
        recomendacao = "Avaliar medicamento pelos ativos farmacêuticos/ingredientes e regra do IFA; composição pode alterar o enquadramento."
    elif perfil == "cosmetico_acabado":
        require("Nome do material", "NOME_MATERIAL")
        require("Ingredientes", "INGREDIENTES")
        require("Tipo de registro", "TIPO_REGISTRO")
        recomendacao = "Avaliar cosmético por ingredientes, finalidade de uso e tipo de registro."
    elif perfil == "produto_acabado_diverso":
        require("Nome do material", "NOME_MATERIAL")
        require("Ingredientes", "INGREDIENTES")
        require("Tipo de registro", "TIPO_REGISTRO")
        recomendacao = "Avaliar produto acabado diverso por composição/ingredientes, finalidade e tipo de registro."
    elif perfil == "embalagem":
        require("Nome do material", "NOME_MATERIAL")
        require("Material/composição/ingredientes", "INGREDIENTES", "ESTRUTURA_MOLECULAR")
        recomendacao = "Avaliar embalagem pelo material de composição, volume, contato/envase e finalidade."
    else:
        require("Nome do material", "NOME_MATERIAL")
        require("CAS, DCB, ingredientes ou composição", "CAS", "DCB", "INGREDIENTES")
        recomendacao = "Tipo não mapeado na tabela; avaliação deve ser manual com descrição, composição, finalidade, CAS/DCB quando aplicável."

    # Risco adicional por pureza/concentração em químicos, pois mistura/concentração pode mudar NCM.
    pureza = row_clean(row, "PUREZA")
    purity_note = ""
    if pureza:
        nums = re.findall(r"\d+(?:[\.,]\d+)?", pureza)
        if nums:
            try:
                first = float(nums[0].replace(",", "."))
                if first < 98 and perfil in {"padrao_analitico", "reagente", "mp_ifa", "mp_excipiente"}:
                    purity_note = " Atenção: pureza/concentração abaixo de 98% pode indicar mistura/solução e exige revisão técnica."
            except Exception:
                pass

    if not missing:
        dados = "SIM"
        risco = "Baixo" if not purity_note else "Médio"
    else:
        dados = "NÃO"
        # Se faltar o núcleo técnico, o risco é alto.
        critical_labels = {
            "CAS", "CAS ou estrutura molecular", "Ingrediente(s)/ativo(s) farmacêutico(s)",
            "Ingredientes", "Material/composição/ingredientes", "Pureza"
        }
        risco = "Alto" if any(label in critical_labels for label in missing) else "Médio"

    return {
        "categoria": profile["categoria"],
        "sigla": profile["sigla"],
        "dados_minimos": dados,
        "campos_faltantes": "; ".join(missing),
        "risco": risco,
        "analise_recomendada": recomendacao + purity_note,
    }

def build_ncm_evaluation_description(row: pd.Series) -> str:
    """Monta um texto rico para avaliar o NCM como apoio, sem substituir análise fiscal."""
    parts = [
        f"descricao do material: {clean_display(row.get('NOME_MATERIAL', ''))}",
        f"tipo de material SAP: {clean_display(row.get('TIPO_MATERIAL', ''))}",
        f"fabricante: {clean_display(row.get('NOME_FABRICANTE', ''))}",
        f"pureza/concentracao: {clean_display(row.get('PUREZA', ''))}",
        f"ingredientes/composicao: {clean_display(row.get('INGREDIENTES', ''))}",
        f"tipo de registro: {clean_display(row.get('TIPO_REGISTRO', ''))}",
        f"estrutura molecular: {clean_display(row.get('ESTRUTURA_MOLECULAR', ''))}",
        f"CAS: {clean_display(row.get('CAS', ''))}",
        f"DCB: {clean_display(row.get('DCB', ''))}",
        f"NCM atual SAP MARC-STEUC: {clean_display(row.get('NCM', ''))}",
        f"utilizacao MBEW-MTUSE: {clean_display(row.get('MTUSE', ''))}",
        f"origem MBEW-MTORG: {clean_display(row.get('MTORG', ''))}",
        f"controlado: {clean_display(row.get('CONTROLADO', ''))}",
        f"tipo fiscalizacao: {clean_display(row.get('FISCALIZACAO', ''))}",
        f"lista/portaria: {clean_display(row.get('LISTA_CONTROLE_PORTARIA', ''))}",
    ]
    return " | ".join(part for part in parts if not part.endswith(": "))


def suggest_ncm_embedded(descricao: str, top_k: int = 3) -> Tuple[str, str, str]:
    """Sugere NCM com o motor interno, mantendo observação e confiança."""
    try:
        candidatos = NCM_ENGINE.classify(descricao, top_k=top_k)
        if not candidatos:
            return "", "", "Avaliador NCM sem candidato"

        best = candidatos[0]
        codigo = clean_display(best.get("codigo", ""))
        confianca = clean_display(best.get("confianca", ""))
        score = clean_display(best.get("score", ""))
        desc = clean_display(best.get("descricao", ""))
        pistas = best.get("pistas") or []
        pista = clean_display(pistas[0]) if pistas else ""
        obs_parts = []
        if score:
            obs_parts.append(f"score {score}")
        if desc:
            obs_parts.append(desc[:120])
        if pista:
            obs_parts.append(pista[:120])
        alternativas = [
            clean_display(item.get("codigo", ""))
            for item in candidatos[1:3]
            if clean_display(item.get("codigo", "")) and clean_display(item.get("codigo", "")) != codigo
        ]
        if alternativas:
            obs_parts.append("alternativas: " + ", ".join(alternativas))
        return codigo, confianca, " | ".join(obs_parts)
    except Exception as exc:
        return "", "", f"Erro NCM: {exc}"


def apply_ncm_embedded_suggestions(df: pd.DataFrame) -> pd.DataFrame:
    """Preenche validação de dados mínimos e sugestão de NCM quando marcado na tela."""
    if df is None or df.empty:
        return df

    out = df.copy()
    validation_cols = [
        "DADOS_MINIMOS_NCM", "CAMPOS_FALTANTES_NCM", "RISCO_NCM", "ANALISE_RECOMENDADA",
        "NCM_SUGERIDO", "NCM_CONFIANCA", "NCM_OBSERVACAO",
    ]
    for col in validation_cols:
        if col not in out.columns:
            out[col] = ""

    cache: Dict[str, Tuple[str, str, str]] = {}
    for idx, row in out.iterrows():
        validacao = validate_minimum_ncm_fields(row)
        out.at[idx, "DADOS_MINIMOS_NCM"] = validacao["dados_minimos"]
        out.at[idx, "CAMPOS_FALTANTES_NCM"] = validacao["campos_faltantes"]
        out.at[idx, "RISCO_NCM"] = validacao["risco"]
        out.at[idx, "ANALISE_RECOMENDADA"] = f"{validacao['categoria']} ({validacao['sigla']}): {validacao['analise_recomendada']}"

        descricao = build_ncm_evaluation_description(row)
        cache_key = normalize_dcb(descricao)
        if not cache_key:
            out.at[idx, "NCM_OBSERVACAO"] = "Sem descrição suficiente para avaliar"
            continue
        if cache_key not in cache:
            cache[cache_key] = suggest_ncm_embedded(descricao, top_k=3)
        ncm_sugerido, confianca, observacao = cache[cache_key]

        # Se a base mínima estiver incompleta, a sugestão continua aparecendo, mas não pode ter confiança alta.
        if validacao["risco"] == "Alto" and confianca == "alta":
            confianca = "baixa"
        elif validacao["risco"] == "Médio" and confianca == "alta":
            confianca = "media"

        prefixo_obs = ""
        if validacao["campos_faltantes"]:
            prefixo_obs = f"Avaliação limitada: faltam {validacao['campos_faltantes']} | "

        out.at[idx, "NCM_SUGERIDO"] = ncm_sugerido
        out.at[idx, "NCM_CONFIANCA"] = confianca
        out.at[idx, "NCM_OBSERVACAO"] = prefixo_obs + observacao
    return out


# =========================================================
# Interface grafica
# =========================================================


# =========================================================
# Consultas públicas opcionais de apoio químico/regulatório
# =========================================================
#
# Nada daqui roda durante a busca principal. As APIs são chamadas apenas quando
# o usuário abre o detalhe do material e clica em "Consulta online". Isso evita
# lentidão, respeita limites de uso das fontes públicas e deixa claro que é
# material de apoio, não validação oficial do cadastro.

PUBLIC_API_SUMMARY = [
    ("PubChem", "propriedades, sinônimos e apoio de segurança/GHS por CAS, DCB ou nome; campos técnicos mantidos em inglês quando útil."),
    ("DCB Anvisa", "conferência local da denominação/DCB quando a planilha foi carregada."),
    ("Receita/Siscomex NCM", "descrição oficial e vigência do NCM informado no SAP."),
    ("BrasilAPI NCM", "consulta complementar de NCM, útil se a fonte oficial estiver indisponível."),
    ("GSRS", "identidade regulatória de substâncias, UNII, códigos e sinônimos para contexto farma."),
    ("ChEBI", "identificadores e nomes de entidades químicas."),
    ("NCI/CADD", "conversão de nomes/CAS para SMILES, InChI e sinônimos."),
    ("OPSIN", "converte nome químico/IUPAC simples em estrutura; não funciona bem com nome comercial ou descrição SAP longa."),
    ("ChEMBL", "apoio para moléculas bioativas e fármacos."),
    ("RxNorm/DailyMed/openFDA", "apoio para medicamentos, conceitos e rótulos regulatórios dos EUA."),
    ("EPA CompTox", "identificação, estrutura, curadoria e segurança química; exige chave individual gratuita da EPA."),
]

OPSIN_NAME_TRANSLATIONS = {
    # OPSIN trabalha melhor em inglês/IUPAC. Este mini-dicionário cobre termos
    # comuns vistos nas descrições SAP sem tentar virar tradutor químico completo.
    "acetona": "acetone",
    "acido citrico": "citric acid",
    "alcool etilico": "ethanol",
    "etanol": "ethanol",
    "hidroxido de sodio": "sodium hydroxide",
    "metanol": "methanol",
}

# Rótulos das APIs internacionais na tela.
# Estratégia: traduzimos o contexto para PT-BR, mas preservamos nomes técnicos
# universais em inglês quando isso ajuda laboratório, regulatório e governança a
# comparar com a documentação original da fonte.
API_TECHNICAL_LABELS = {
    "preferredName": "preferredName (nome preferencial)",
    "casrn": "CAS",
    "dtxsid": "DTXSID (identificador EPA da substância)",
    "dtxcid": "DTXCID (identificador EPA da estrutura)",
    "compoundId": "compoundId",
    "genericSubstanceId": "genericSubstanceId",
    "molFormula": "molFormula (fórmula molecular)",
    "monoisotopicMass": "monoisotopicMass (massa monoisotópica)",
    "iupacName": "IUPACName",
    "smiles": "SMILES",
    "qsarReadySmiles": "QSAR-ready SMILES",
    "msReadySmiles": "MS-ready SMILES",
    "inchiString": "InChI",
    "inchikey": "InChIKey",
    "qcLevel": "qcLevel",
    "qcLevelDesc": "qcLevelDesc (nível de curadoria)",
    "sourcesCount": "sourcesCount (quantidade de fontes)",
    "activeAssays": "activeAssays (ensaios ativos)",
    "totalAssays": "totalAssays (ensaios totais)",
    "percentAssays": "percentAssays (% de ensaios)",
    "relatedSubstanceCount": "relatedSubstanceCount (substâncias relacionadas)",
    "relatedStructureCount": "relatedStructureCount (estruturas relacionadas)",
    "hasStructureImage": "hasStructureImage (imagem estrutural)",
    "isotope": "isotope",
    "multicomponent": "multicomponent",
    "isMarkush": "isMarkush",
}

EPA_DETAIL_FIELDS = [
    "preferredName", "casrn", "dtxsid", "dtxcid", "compoundId", "genericSubstanceId",
    "molFormula", "monoisotopicMass", "iupacName", "smiles", "qsarReadySmiles",
    "msReadySmiles", "inchiString", "inchikey", "qcLevel", "qcLevelDesc",
    "sourcesCount", "activeAssays", "totalAssays", "percentAssays",
    "relatedSubstanceCount", "relatedStructureCount", "hasStructureImage",
    "isotope", "multicomponent", "isMarkush",
]


def api_label(field_name: str) -> str:
    """Devolve rótulo amigável sem esconder o nome técnico original da API."""
    return API_TECHNICAL_LABELS.get(field_name, field_name)


def translate_known_api_text(value: object) -> str:
    """Traduz apenas textos controlados e seguros, sem alterar nomes químicos.

    Não traduzimos IUPAC, SMILES, InChI, sinônimos ou nomes oficiais da fonte.
    A tradução é aplicada somente em descrições padronizadas, como nível de
    curadoria da EPA, para melhorar a leitura pelo analista de cadastro.
    """
    text = clean_display(value)
    if not text:
        return ""
    normalized = normalize_dcb(text)
    if "LEVEL 1" in normalized and "EXPERT CURATED" in normalized:
        return "Nível 1: curadoria especializada; maior confiança na precisão e consistência dos identificadores químicos."
    if "LEVEL 2" in normalized:
        return "Nível 2: curadoria elevada; revisar junto com CAS, nome e estrutura quando houver divergência."
    if "LEVEL 3" in normalized:
        return "Nível 3: curadoria intermediária; usar como apoio e confirmar em fonte oficial."
    if "LEVEL 4" in normalized:
        return "Nível 4: curadoria limitada; usar apenas como indício de consulta."
    if "LEVEL 5" in normalized:
        return "Nível 5: baixa confiança/sem curadoria suficiente; não usar como evidência principal."
    return text


def yes_no_ptbr(value: object) -> str:
    """Mostra flags booleanas das APIs de forma curta em PT-BR."""
    text = clean_display(value)
    if not text:
        return ""
    if text.lower() in {"true", "1", "yes", "y"}:
        return "Sim"
    if text.lower() in {"false", "0", "no", "n"}:
        return "Não"
    return text


def format_key_value_block(data: Dict[str, Any], fields: List[str], *, source: str = "") -> str:
    """Formata um dicionário de API em linhas estáveis para a tela do DataChem."""
    lines: List[str] = []
    if source:
        lines.append(source)
    for field in fields:
        if field not in data:
            continue
        value = data.get(field)
        if isinstance(value, (dict, list)):
            value_text = json.dumps(value, ensure_ascii=False)
        else:
            value_text = clean_display(value)
        if not value_text:
            continue
        if field == "qcLevelDesc":
            value_text = translate_known_api_text(value_text)
        elif field in {"hasStructureImage", "isotope", "multicomponent", "isMarkush"}:
            value_text = yes_no_ptbr(value_text)
        lines.append(f"{api_label(field)}: {value_text}")
    return "\n".join(lines)


def is_cas_like(value: object) -> bool:
    """Identifica CAS com hífen ou texto que vira CAS válido para consulta."""
    text = clean_display(value)
    if re.fullmatch(r"\d{2,7}-\d{2}-\d", text):
        return True
    digits = normalize_cas(text)
    return bool(digits and 5 <= len(digits) <= 10 and text.replace("-", "").isdigit())


def _json_get_cached(source: str, query: str, url: str, *, max_age_days: int = 30, headers: Optional[Dict[str, str]] = None) -> Any:
    """Atalho para GET JSON com cache local."""
    return cached_api_call(source, query, lambda: fetch_json_url(url, headers=headers), max_age_days=max_age_days)


def _text_get_cached(source: str, query: str, url: str, *, max_age_days: int = 30, headers: Optional[Dict[str, str]] = None) -> str:
    """Atalho para GET texto com cache local."""
    return cached_api_call(source, query, lambda: fetch_url_text(url, headers=headers), max_age_days=max_age_days)


def query_siscomex_ncm(ncm: str) -> List[str]:
    """Consulta a tabela NCM oficial do Portal Único/Siscomex usando cache local.

    A fonte oficial é melhor para validar existência, descrição e vigência do
    NCM. O arquivo JSON é grande, então o DataChem baixa uma vez, guarda em
    cache local e reutiliza por alguns dias.
    """
    ncm_digits = ncm_only_digits(ncm)
    if len(ncm_digits) != 8:
        return []
    payload = cached_api_call(
        "siscomex_ncm_full_json",
        "nomenclatura_oficial",
        lambda: fetch_json_url(NCM_SISCOMEX_JSON_URL, timeout=max(PUBLIC_API_TIMEOUT, 25)),
        max_age_days=15,
    )
    if not isinstance(payload, dict):
        return []

    nomenclaturas = payload.get("Nomenclaturas") or []
    if not isinstance(nomenclaturas, list):
        return []

    by_digits: Dict[str, Dict[str, Any]] = {}
    for item in nomenclaturas:
        if not isinstance(item, dict):
            continue
        code_digits = ncm_only_digits(clean_display(item.get("Codigo", "")))
        if code_digits:
            by_digits[code_digits] = item

    exact = by_digits.get(ncm_digits)
    if not exact:
        return [
            f"NCM: {ncm_format_code(ncm_digits)}",
            "Status: não localizado na tabela oficial Siscomex em cache.",
        ]

    parents: List[str] = []
    for parent_len in [2, 4, 5, 6]:
        parent = by_digits.get(ncm_digits[:parent_len])
        if parent:
            parents.append(f"{clean_display(parent.get('Codigo', ''))} - {clean_display(parent.get('Descricao', ''))}")

    data_fim = clean_display(exact.get("Data_Fim", ""))
    vigente = "vigente" if not data_fim or data_fim in {"31/12/9999", "9999-12-31"} else f"vigente até {data_fim}"
    lines = [
        f"NCM: {clean_display(exact.get('Codigo', ncm_format_code(ncm_digits)))}",
        f"Descrição oficial: {clean_display(exact.get('Descricao', ''))}",
        f"Status: {vigente}",
        f"Início: {clean_display(exact.get('Data_Inicio', ''))}",
        f"Ato/base: {clean_display(payload.get('Ato', ''))}",
        f"Atualização: {clean_display(payload.get('Data_Ultima_Atualizacao_NCM', ''))}",
    ]
    if parents:
        lines.append("Hierarquia: " + " > ".join(parents[-3:]))
    return ["\n".join(line for line in lines if not line.endswith(": "))]


def pubchem_first_cid(query: str) -> str:
    """Obtém o primeiro CID PubChem para reutilizar em consultas PUG-View."""
    q = clean_display(query)
    if not q:
        return ""
    encoded = urllib_parse.quote(q)
    url = f"{PUBCHEM_BASE_URL}/compound/name/{encoded}/cids/JSON"
    data = _json_get_cached("pubchem_cids", q, url, max_age_days=30)
    ids = (((data.get("IdentifierList") or {}).get("CID")) or []) if isinstance(data, dict) else []
    return clean_display(ids[0]) if ids else ""


def pubchem_value_to_strings(value: Any) -> List[str]:
    """Extrai textos úteis dos valores aninhados do PUG-View.

    O PUG-View pode devolver texto, tabelas e marcações de ícones. Para usuário
    final, interessam os textos e os rótulos dos ícones, como "Flammable".
    """
    out: List[str] = []
    if isinstance(value, dict):
        if "StringWithMarkup" in value and isinstance(value["StringWithMarkup"], list):
            for item in value["StringWithMarkup"]:
                if not isinstance(item, dict):
                    continue
                text = clean_display(item.get("String", ""))
                if text:
                    out.append(text)
                for markup in item.get("Markup", []) or []:
                    if isinstance(markup, dict):
                        extra = clean_display(markup.get("Extra", ""))
                        if extra and not extra.startswith("http"):
                            out.append(extra)
        if "Number" in value:
            out.append(clean_display(value.get("Number", "")))
        if "String" in value:
            out.append(clean_display(value.get("String", "")))
        if "Table" in value and isinstance(value["Table"], dict):
            table = value["Table"]
            rows = table.get("Row") or []
            for row in rows[:4]:
                if not isinstance(row, dict):
                    continue
                cells = row.get("Cell") or []
                cell_text = " | ".join(pubchem_value_to_strings({"StringWithMarkup": cells}))
                if clean_display(cell_text):
                    out.append(cell_text)
        for nested_key in ["Value", "ExternalDataURL"]:
            if nested_key in value:
                out.extend(pubchem_value_to_strings(value[nested_key]))
    elif isinstance(value, list):
        for item in value:
            out.extend(pubchem_value_to_strings(item))
    else:
        text = clean_display(value)
        if text:
            out.append(text)
    return dedupe_text_list([item for item in out if clean_display(item)])


def pubchem_collect_information(section: Any, wanted_headings: set[str]) -> List[str]:
    """Coleta informações de seções específicas do PUG-View."""
    lines: List[str] = []

    def walk(node: Any, active_heading: str = "") -> None:
        if isinstance(node, dict):
            heading = clean_display(node.get("TOCHeading", "")) or active_heading
            is_wanted = heading in wanted_headings or active_heading in wanted_headings
            if is_wanted:
                for info in node.get("Information", []) or []:
                    if not isinstance(info, dict):
                        continue
                    name = clean_display(info.get("Name", "")) or heading
                    values = pubchem_value_to_strings(info.get("Value", {}))
                    values = [value for value in values if value and value != name]
                    if values:
                        text = " | ".join(values[:8])
                        lines.append(f"{name}: {text}" if name else text)
            for child in node.get("Section", []) or []:
                walk(child, heading if is_wanted else active_heading)
        elif isinstance(node, list):
            for child in node:
                walk(child, active_heading)

    walk(section)
    return dedupe_text_list(lines)


def query_pubchem(query: str) -> List[str]:
    """Consulta PubChem por CAS/DCB/nome para obter propriedades e sinônimos."""
    out: List[str] = []
    q = clean_display(query)
    if not q:
        return out
    encoded = urllib_parse.quote(q)
    prop_url = f"{PUBCHEM_BASE_URL}/compound/name/{encoded}/property/MolecularFormula,MolecularWeight,IUPACName,CanonicalSMILES,InChIKey/JSON"
    prop_data = _json_get_cached("pubchem_properties", q, prop_url)
    props = (prop_data.get("PropertyTable", {}) or {}).get("Properties", []) if isinstance(prop_data, dict) else []
    if props:
        p = props[0]
        lines = [
            f"Entrada consultada: {q}",
            f"CID: {clean_display(p.get('CID', ''))}",
            f"MolecularFormula (fórmula molecular): {clean_display(p.get('MolecularFormula', ''))}",
            f"MolecularWeight (massa molecular): {clean_display(p.get('MolecularWeight', ''))}",
            f"IUPACName: {clean_display(p.get('IUPACName', ''))}",
            f"CanonicalSMILES: {clean_display(p.get('CanonicalSMILES', ''))}",
            f"InChIKey: {clean_display(p.get('InChIKey', ''))}",
        ]
        out.append("\n".join(line for line in lines if not line.endswith(": ")))
    syn_url = f"{PUBCHEM_BASE_URL}/compound/name/{encoded}/synonyms/JSON"
    syn_data = _json_get_cached("pubchem_synonyms", q, syn_url)
    info = (syn_data.get("InformationList", {}) or {}).get("Information", []) if isinstance(syn_data, dict) else []
    synonyms = []
    if info:
        synonyms = [clean_display(item) for item in info[0].get("Synonym", []) if clean_display(item)]
    if synonyms:
        out.append("Sinônimos principais:\n" + "\n".join(synonyms[:25]))
    return out


def query_pubchem_safety(query: str) -> List[str]:
    """Consulta PubChem PUG-View para apoiar segurança química e laboratório.

    PUG-View é a API que expõe as seções estruturadas da página do PubChem. Aqui
    usamos principalmente GHS e perigos; isso ajuda a governança/laboratório a
    perceber inflamabilidade, frases H e cuidados básicos sem sair do DataChem.
    """
    q = clean_display(query)
    if not q:
        return []
    cid = pubchem_first_cid(q)
    if not cid:
        return []

    url = f"https://pubchem.ncbi.nlm.nih.gov/rest/pug_view/data/compound/{urllib_parse.quote(cid)}/JSON?{urllib_parse.urlencode({'heading': 'Safety and Hazards'})}"
    data = _json_get_cached("pubchem_pugview_safety", cid, url, max_age_days=30)
    record = data.get("Record", {}) if isinstance(data, dict) else {}
    wanted = {
        "GHS Classification",
        "Hazard Classes and Categories",
        "NFPA Hazard Classification",
        "DOT Hazard Classification",
        "First Aid Measures",
        "Fire Fighting",
        "Accidental Release Measures",
    }
    lines = pubchem_collect_information(record, wanted)
    if not lines:
        return []

    signals: List[str] = []
    pictograms: List[str] = []
    hazards: List[str] = []
    other_lines: List[str] = []
    for line in lines:
        if line.startswith("Signal:"):
            for part in line.split(":", 1)[1].split("|"):
                part = clean_display(part)
                if part and not part.startswith("GHS"):
                    signals.append(part)
        elif line.startswith("Pictogram"):
            for part in line.split(":", 1)[1].split("|"):
                part = clean_display(part)
                if part and not part.startswith("GHS"):
                    pictograms.append(part)
        elif line.startswith("GHS Hazard Statements"):
            for hazard in re.findall(r"\bH\d{3}[A-Z]?(?:\s*\([^)]*\))?:\s*[^|]+", line):
                hazard = re.sub(r"\[[^\]]+\]", "", hazard)
                hazard = re.sub(r"\s+", " ", hazard).strip()
                if hazard:
                    hazards.append(hazard)
        elif any(token in line.lower() for token in ["nfpa", "dot", "first aid", "fire fighting", "spill"]):
            other_lines.append(line)

    selected: List[str] = [f"CID: {cid}"]
    if signals:
        selected.append("Sinal GHS: " + " | ".join(dedupe_text_list(signals)[:3]))
    if pictograms:
        selected.append("Pictogramas: " + " | ".join(dedupe_text_list(pictograms)[:5]))
    if hazards:
        selected.append("Frases H principais: " + " | ".join(dedupe_text_list(hazards)[:8]))
    selected.extend(dedupe_text_list(other_lines)[:4])
    if len(selected) == 1:
        selected.extend(dedupe_text_list(lines)[:8])
    selected.append("Leitura: dados de segurança do PubChem são apoio inicial; confirme sempre em FISPQ/SDS e fontes oficiais da empresa.")
    return selected


def query_brasilapi_ncm(ncm: str) -> List[str]:
    """Consulta pública de NCM para mostrar descrição oficial de apoio."""
    ncm_digits = ncm_only_digits(ncm)
    if not ncm_digits:
        return []
    api_url = NCM_PUBLIC_API_URL.format(ncm=ncm_digits)
    ncm_data = _json_get_cached("brasilapi_ncm", ncm_digits, api_url, max_age_days=60)
    if isinstance(ncm_data, dict):
        lines = [
            f"NCM: {clean_display(ncm_data.get('codigo', ncm_digits))}",
            f"Descrição: {clean_display(ncm_data.get('descricao', ''))}",
            f"Data início: {clean_display(ncm_data.get('data_inicio', ''))}",
            f"Data fim: {clean_display(ncm_data.get('data_fim', ''))}",
        ]
        return ["\n".join(line for line in lines if not line.endswith(": "))]
    return [clean_display(ncm_data)] if clean_display(ncm_data) else []


def query_chebi(query: str) -> List[str]:
    """Consulta ChEBI para apoio em entidades químicas e identificadores."""
    q = clean_display(query)
    if not q:
        return []
    encoded = urllib_parse.urlencode({"term": q, "size": 5})
    url = f"{CHEBI_BASE_URL}/es_search/?{encoded}"
    data = _json_get_cached("chebi_search", q, url, max_age_days=30)
    results = data.get("results", []) if isinstance(data, dict) else []
    lines: List[str] = []
    for item in results[:5]:
        src = item.get("_source", item) if isinstance(item, dict) else {}
        if not isinstance(src, dict):
            continue
        chebi_id = clean_display(src.get("chebi_accession", src.get("id", "")))
        name = clean_display(src.get("ascii_name", src.get("name", "")))
        chemical = src.get("chemical_data") or {}
        formula = clean_display(chemical.get("formula", "")) if isinstance(chemical, dict) else ""
        mass = clean_display(chemical.get("mass", "")) if isinstance(chemical, dict) else ""
        block = [
            f"ChEBI ID: {chebi_id}",
            f"Name: {name}",
            f"MolecularFormula: {formula}",
            f"Mass: {mass}",
        ]
        lines.append("\n".join(line for line in block if not line.endswith(": ")))
    return lines


def query_gsrs(query: str) -> List[str]:
    """Consulta GSRS/NCATS para identidade regulatória, UNII e sinônimos.

    GSRS é bastante valioso em contexto farmacêutico porque trata substância
    como registro regulatório. Para cadastro, ele ajuda a conferir nome
    preferido, UNII, códigos externos e sinônimos usados em bases oficiais.
    """
    q = clean_display(query)
    if not q:
        return []
    url = f"{GSRS_BASE_URL}/substances/search?{urllib_parse.urlencode({'q': q, 'top': 3})}"
    data = _json_get_cached("gsrs_search", q, url, max_age_days=30)
    content = data.get("content", []) if isinstance(data, dict) else []
    if not isinstance(content, list):
        return []

    lines: List[str] = []
    for item in content[:3]:
        if not isinstance(item, dict):
            continue
        name = clean_display(item.get("_name", ""))
        unii = clean_display(item.get("approvalID", item.get("_approvalIDDisplay", "")))
        substance_class = clean_display(item.get("substanceClass", ""))
        status = clean_display(item.get("status", ""))
        structure = item.get("structure") if isinstance(item.get("structure"), dict) else {}
        formula = clean_display(structure.get("formula", "")) if structure else ""
        smiles = clean_display(structure.get("smiles", "")) if structure else ""
        inchi_key = clean_display(structure.get("_inchiKey", "")) if structure else ""

        names: List[str] = []
        names_url = ((item.get("_names") or {}) if isinstance(item.get("_names"), dict) else {}).get("url")
        if names_url:
            try:
                names_data = _json_get_cached("gsrs_names", str(item.get("uuid", names_url)), str(names_url), max_age_days=30)
                if isinstance(names_data, list):
                    names = [
                        clean_display(row.get("name", ""))
                        for row in names_data
                        if isinstance(row, dict) and clean_display(row.get("name", ""))
                    ][:8]
            except Exception:
                names = []

        codes: List[str] = []
        codes_url = ((item.get("_codes") or {}) if isinstance(item.get("_codes"), dict) else {}).get("url")
        if codes_url:
            try:
                codes_data = _json_get_cached("gsrs_codes", str(item.get("uuid", codes_url)), str(codes_url), max_age_days=30)
                if isinstance(codes_data, list):
                    wanted_systems = {"CAS", "FDA UNII", "CHEBI", "ChEMBL", "DRUG BANK", "PUBCHEM", "WHO-VATC", "WHO-ESSENTIAL MEDICINES LIST"}
                    for row in codes_data:
                        if not isinstance(row, dict):
                            continue
                        system = clean_display(row.get("codeSystem", ""))
                        code = clean_display(row.get("code", ""))
                        if system and code and (system in wanted_systems or len(codes) < 5):
                            codes.append(f"{system}: {code}")
                        if len(codes) >= 8:
                            break
            except Exception:
                codes = []

        block = [
            f"Preferred name (nome preferido): {name}",
            f"UNII/Approval ID: {unii}",
            f"Substance class (classe): {substance_class}",
            f"Status: {status}",
            f"MolecularFormula: {formula}",
            f"InChIKey: {inchi_key}",
            f"SMILES: {smiles}",
        ]
        if codes:
            block.append("Codes (códigos): " + " | ".join(dedupe_text_list(codes)))
        if names:
            block.append("Synonyms GSRS (sinônimos): " + " | ".join(dedupe_text_list(names)))
        text = "\n".join(line for line in block if not line.endswith(": "))
        if text:
            lines.append(text)
    return lines


def query_nci_cadd(query: str) -> List[str]:
    """Usa o resolvedor NCI/CADD para tentar obter SMILES, InChI e nomes."""
    q = clean_display(query)
    if not q:
        return []
    lines: List[str] = []
    for representation, label in [("smiles", "SMILES"), ("stdinchi", "InChI"), ("stdinchikey", "InChIKey"), ("names", "Names/Synonyms")]:
        try:
            url = NCI_CADD_BASE_URL.format(query=urllib_parse.quote(q), representation=representation)
            text = _text_get_cached(f"nci_cadd_{representation}", q, url, max_age_days=30)
            text = clean_display(text)
            if text and "not found" not in text.lower():
                if representation == "names":
                    values = [clean_display(v) for v in re.split(r"[\n\r]+", text) if clean_display(v)]
                    text = " | ".join(values[:10])
                lines.append(f"{label}: {text}")
        except Exception:
            continue
    return lines


def query_opsin(query: str) -> List[str]:
    """Tenta converter nome químico/IUPAC em estrutura, quando o nome permite."""
    q = prepare_opsin_query(query)
    if not q or len(q) > 180:
        return []
    url = OPSIN_BASE_URL.format(query=urllib_parse.quote(q))
    try:
        data = _json_get_cached("opsin", q, url, max_age_days=30)
    except urllib_error.HTTPError as exc:
        if exc.code == 404:
            return [f"OPSIN não aplicável para '{q}'. Use esta fonte para nomes químicos/IUPAC simples; descrições comerciais ou textos SAP longos podem não ser convertidos."]
        raise
    if not isinstance(data, dict):
        return []
    if clean_display(data.get("status", "")).upper() == "FAILURE":
        msg = clean_display(data.get("message", "Nome não convertido pelo OPSIN"))
        return [msg]
    lines = [
        f"Query (nome consultado): {q}",
        f"SMILES: {clean_display(data.get('smiles', ''))}",
        f"InChI: {clean_display(data.get('stdinchi', data.get('inchi', '')))}",
        f"InChIKey: {clean_display(data.get('stdinchikey', data.get('inchikey', '')))}",
    ]
    return ["\n".join(line for line in lines if not line.endswith(": "))]


def prepare_opsin_query(query: object) -> str:
    """Extrai um nome mais limpo para OPSIN a partir de descrições SAP.

    OPSIN é ótimo para "ethanol" ou nomes IUPAC, mas não para "ETANOL 96% CAS:
    64-17-5 HPLC". Por isso removemos CAS, teor e qualificadores comuns antes
    da chamada; quando ainda assim a fonte não entende, mostramos como "não
    aplicável" em vez de erro vermelho.
    """
    text = clean_display(query)
    if not text:
        return ""
    text = re.split(r"\bCAS\b", text, flags=re.IGNORECASE)[0]
    text = re.sub(r"\b\d{2,7}-\d{2}-\d\b", " ", text)
    text = re.sub(r"\b\d+(?:[,.]\d+)?\s*%.*$", " ", text)
    text = re.sub(r"[|;/]+", " ", text)
    text = re.sub(r"\s+", " ", text).strip(" -")
    if not text:
        return ""

    qualifiers = {
        "ABSOLUTO", "ANIDRO", "AQUOSO", "AQUOSA", "CAS", "CG", "GRAU",
        "HPLC", "LIQ", "LIQUIDO", "PA", "PARA", "P", "PURO", "REAGENTE",
        "SOL", "SOLUCAO", "SOLUÇÃO", "USP",
    }
    tokens = [token for token in re.split(r"\s+", text) if normalize_dcb(token) not in qualifiers]
    cleaned = " ".join(tokens).strip(" -")
    if not cleaned:
        cleaned = text
    if len(cleaned.split()) > 6:
        return ""
    normalized = normalize_free_search(cleaned)
    if normalized in OPSIN_NAME_TRANSLATIONS:
        return OPSIN_NAME_TRANSLATIONS[normalized]
    return normalized or cleaned.lower()


def query_chembl(query: str) -> List[str]:
    """Consulta ChEMBL para moléculas bioativas/fármacos."""
    q = clean_display(query)
    if not q:
        return []
    url = f"{CHEMBL_BASE_URL}/molecule/search.json?{urllib_parse.urlencode({'q': q, 'limit': 5})}"
    data = _json_get_cached("chembl_molecule_search", q, url, max_age_days=30)
    molecules = data.get("molecules", []) if isinstance(data, dict) else []
    lines: List[str] = []
    for mol in molecules[:5]:
        pref = clean_display(mol.get("pref_name", ""))
        chembl_id = clean_display(mol.get("molecule_chembl_id", ""))
        mtype = clean_display(mol.get("molecule_type", ""))
        max_phase = clean_display(mol.get("max_phase", ""))
        block = [
            f"ChEMBL ID: {chembl_id}",
            f"Preferred name: {pref}",
            f"Molecule type: {mtype}",
            f"Max phase (fase máxima): {max_phase}" if max_phase else "",
        ]
        lines.append("\n".join(line for line in block if clean_display(line) and not line.endswith(": ")))
    return lines


def query_rxnorm(query: str) -> List[str]:
    """Consulta RxNorm, mais útil para medicamentos/produtos acabados."""
    q = clean_display(query)
    if not q:
        return []
    url = f"{RXNORM_BASE_URL}/rxcui.json?{urllib_parse.urlencode({'name': q})}"
    data = _json_get_cached("rxnorm_rxcui", q, url, max_age_days=30)
    ids = (((data.get("idGroup") or {}).get("rxnormId")) or []) if isinstance(data, dict) else []
    lines: List[str] = []
    for rxid in ids[:5]:
        try:
            prop_url = f"{RXNORM_BASE_URL}/rxcui/{urllib_parse.quote(str(rxid))}/properties.json"
            prop_data = _json_get_cached("rxnorm_properties", str(rxid), prop_url, max_age_days=30)
            props = (prop_data.get("properties") or {}) if isinstance(prop_data, dict) else {}
            name = clean_display(props.get("name", ""))
            tty = clean_display(props.get("tty", ""))
            lines.append(" | ".join([part for part in [f"RxCUI: {rxid}", f"Name: {name}" if name else "", f"TTY: {tty}" if tty else ""] if part]))
        except Exception:
            lines.append(f"RxCUI {rxid}")
    return lines


def query_dailymed(query: str) -> List[str]:
    """Consulta DailyMed para rótulos SPL quando o item parece medicamento."""
    q = clean_display(query)
    if not q:
        return []
    # DailyMed v2 permite filtros por nome do medicamento via spls.json.
    url = f"{DAILYMED_BASE_URL}/spls.json?{urllib_parse.urlencode({'drug_name': q, 'pagesize': 5})}"
    data = _json_get_cached("dailymed_spls", q, url, max_age_days=30)
    items = (data.get("data") or []) if isinstance(data, dict) else []
    lines: List[str] = []
    for item in items[:5]:
        title = clean_display(item.get("title", ""))
        setid = clean_display(item.get("setid", item.get("set_id", "")))
        published = clean_display(item.get("published_date", item.get("updated", "")))
        lines.append(" | ".join([part for part in [f"Title: {title}" if title else "", f"SETID: {setid}" if setid else "", f"Published date: {published}" if published else ""] if part]))
    return lines


def query_openfda_drug_label(query: str) -> List[str]:
    """Consulta openFDA Drug Label como apoio regulatório complementar.

    openFDA não é fonte brasileira e não deve gerar alerta principal. Ele entra
    como contexto para medicamentos/substâncias que aparecem em rótulos dos EUA,
    útil para governança e futuro uso regulatório/laboratório.
    """
    q = clean_display(query)
    if not q:
        return []
    search = f'openfda.substance_name:"{q}"'
    url = f"{OPENFDA_DRUG_LABEL_URL}?{urllib_parse.urlencode({'search': search, 'limit': 3})}"
    try:
        data = _json_get_cached("openfda_drug_label", q, url, max_age_days=30)
    except urllib_error.HTTPError as exc:
        if exc.code == 404:
            return [f"Nenhum rótulo openFDA encontrado para '{q}'."]
        raise
    if not isinstance(data, dict):
        return []

    meta = data.get("meta") or {}
    total = ((meta.get("results") or {}).get("total")) if isinstance(meta, dict) else ""
    results = data.get("results") or []
    lines: List[str] = [f"Total de rótulos encontrados: {clean_display(total)}"] if clean_display(total) else []
    if not isinstance(results, list):
        return lines

    for item in results[:3]:
        if not isinstance(item, dict):
            continue
        openfda = item.get("openfda") if isinstance(item.get("openfda"), dict) else {}

        def first_list_value(key: str) -> str:
            value = openfda.get(key, "")
            if isinstance(value, list):
                return clean_display(value[0]) if value else ""
            return clean_display(value)

        brand = first_list_value("brand_name")
        generic = first_list_value("generic_name")
        substance = first_list_value("substance_name")
        manufacturer = first_list_value("manufacturer_name")
        product_type = first_list_value("product_type")
        route = first_list_value("route")
        effective_time = clean_display(item.get("effective_time", ""))

        block = " | ".join([
            part for part in [
                brand or generic,
                f"Substância: {substance}" if substance else "",
                f"Fabricante: {manufacturer}" if manufacturer else "",
                f"Tipo: {product_type}" if product_type else "",
                f"Via: {route}" if route else "",
                f"Data: {effective_time}" if effective_time else "",
            ]
            if part
        ])
        if block:
            lines.append(block)
    return lines


def epa_extract_candidates(payload: Any) -> List[Dict[str, Any]]:
    """Extrai candidatos de respostas diferentes da EPA CTX.

    A API CTX pode responder como lista, página com content/results/data ou
    objeto único. Essa função deixa o restante do código independente do formato.
    """
    if isinstance(payload, list):
        return [item for item in payload if isinstance(item, dict)]
    if not isinstance(payload, dict):
        return []

    if any(key in payload for key in ["dtxsid", "dsstoxSubstanceId", "preferredName", "casrn"]):
        return [payload]

    for key in ["content", "results", "data", "items", "chemicals"]:
        value = payload.get(key)
        if isinstance(value, list):
            return [item for item in value if isinstance(item, dict)]
        if isinstance(value, dict):
            return epa_extract_candidates(value)
    return []


def epa_get_dtxsid(item: Dict[str, Any]) -> str:
    """Localiza o identificador DTXSID em formatos comuns de resposta."""
    return clean_display(
        item.get("dtxsid", "")
        or item.get("dsstoxSubstanceId", "")
        or item.get("DTXSID", "")
        or item.get("id", "")
    )


def epa_format_candidate(item: Dict[str, Any]) -> str:
    """Formata resultado resumido da EPA mantendo campos técnicos principais."""
    dtxsid = epa_get_dtxsid(item)
    preferred = clean_display(item.get("preferredName", item.get("preferred_name", item.get("name", ""))))
    casrn = clean_display(item.get("casrn", item.get("cas", item.get("casrnPreferred", ""))))
    formula = clean_display(item.get("molFormula", item.get("molecularFormula", "")))
    qc = translate_known_api_text(item.get("qcLevelDesc", ""))
    block = [
        f"DTXSID: {dtxsid}",
        f"preferredName (nome preferencial): {preferred}",
        f"CAS: {casrn}",
        f"molFormula (fórmula molecular): {formula}",
        f"qcLevelDesc (nível de curadoria): {qc}",
    ]
    return "\n".join(line for line in block if not line.endswith(": "))


def epa_detail_by_dtxsid(dtxsid: str, headers: Dict[str, str]) -> Optional[Dict[str, Any]]:
    """Busca o detalhe completo por DTXSID, igual ao teste feito no Postman."""
    sid = clean_display(dtxsid)
    if not sid or not sid.upper().startswith("DTXSID"):
        return None
    url = f"{EPA_CTX_BASE_URL}/chemical/detail/search/by-dtxsid/{urllib_parse.quote(sid)}?{urllib_parse.urlencode({'projection': 'chemicaldetailstandard'})}"
    try:
        data = _json_get_cached("epa_ctx_detail_by_dtxsid", sid, url, max_age_days=30, headers=headers)
    except urllib_error.HTTPError as exc:
        if exc.code in {400, 404}:
            return None
        raise
    return data if isinstance(data, dict) else None


def epa_search_candidates(query: str, headers: Dict[str, str]) -> List[Dict[str, Any]]:
    """Busca candidatos EPA por nome, CAS ou termo livre com fallbacks seguros."""
    q = clean_display(query)
    if not q:
        return []

    search_urls = []
    # Endpoint de busca exata: útil para nome ou CAS quando a API reconhece o termo.
    search_urls.append((
        "epa_ctx_search_equal",
        q,
        f"{EPA_CTX_BASE_URL}/chemical/search/equal/{urllib_parse.quote(q)}",
    ))
    # Fallback legado/mais genérico: mantém compatibilidade com o que já havia no DataChem.
    search_urls.append((
        "epa_ctx_search",
        q,
        f"{EPA_CTX_BASE_URL}/chemical/search?{urllib_parse.urlencode({'search': q})}",
    ))

    for source, cache_query, url in search_urls:
        try:
            data = _json_get_cached(source, cache_query, url, max_age_days=30, headers=headers)
        except urllib_error.HTTPError as exc:
            if exc.code in {400, 404}:
                continue
            raise
        candidates = epa_extract_candidates(data)
        if candidates:
            return candidates
    return []


def get_epa_ctx_api_key() -> str:
    """Retorna a chave da EPA CTX/CompTox.

    Caminho simples: cole a chave na constante EPA_CTX_API_KEY, no início do arquivo.
    Caminho mais seguro: deixe a constante como COLE A CHAVE AQUI e configure
    a variável de ambiente DATACHEM_EPA_API_KEY no Windows.
    """
    key_from_code = clean_display(EPA_CTX_API_KEY)
    if key_from_code and key_from_code.upper() != "COLE A CHAVE AQUI":
        return key_from_code
    return clean_display(os.environ.get("DATACHEM_EPA_API_KEY", ""))


def query_epa_comptox(query: str) -> List[str]:
    """Consulta EPA CompTox com rótulos mistos: PT-BR + campos técnicos.

    Fluxo:
        1. Se a entrada já for DTXSID, busca detalhe completo direto.
        2. Se for CAS/nome/DCB, busca candidatos.
        3. Quando encontra DTXSID, tenta enriquecer com o detalhe completo.
    """
    q = clean_display(query)
    if not q:
        return []
    api_key = get_epa_ctx_api_key()
    if not api_key:
        return [
            "EPA CompTox não consultado automaticamente: esta fonte exige uma chave individual. "
            "Cole sua chave no início do código, na constante EPA_CTX_API_KEY = \"COLE A CHAVE AQUI\", "
            "ou configure a variável de ambiente DATACHEM_EPA_API_KEY nesta máquina."
        ]

    headers = {"x-api-key": api_key, "Accept": "application/json"}
    lines: List[str] = [
        "Leitura: campos técnicos como DTXSID, DTXCID, IUPACName, SMILES, InChI e InChIKey foram mantidos em inglês por rastreabilidade técnica."
    ]

    detail: Optional[Dict[str, Any]] = None
    if q.upper().startswith("DTXSID"):
        detail = epa_detail_by_dtxsid(q, headers)

    candidates: List[Dict[str, Any]] = []
    if detail is None:
        candidates = epa_search_candidates(q, headers)
        # Prioriza candidato com CAS igual ao pesquisado quando a busca veio por CAS.
        if is_cas_like(q):
            q_cas = normalize_cas(q)
            candidates.sort(key=lambda item: normalize_cas(item.get("casrn", item.get("cas", ""))) != q_cas)
        for candidate in candidates[:5]:
            dtxsid = epa_get_dtxsid(candidate)
            if dtxsid:
                detail = epa_detail_by_dtxsid(dtxsid, headers)
                if detail:
                    break

    if detail:
        formatted = format_key_value_block(detail, EPA_DETAIL_FIELDS, source="Resultado detalhado EPA CompTox")
        if formatted:
            lines.append(formatted)
        lines.append("Uso recomendado: tratar a EPA como apoio internacional de identidade química/toxicologia; para cadastro Brasil, priorizar DCB Anvisa, CAS, SAP e validação das áreas responsáveis.")
        return lines

    if candidates:
        lines.append("Candidatos encontrados sem detalhe completo:")
        lines.extend([epa_format_candidate(item) for item in candidates[:5] if epa_format_candidate(item)])
        lines.append("Observação: nenhum detalhe por DTXSID foi retornado nesta consulta. Confira o CAS/nome e tente novamente pelo DTXSID quando disponível.")
        return lines

    return [f"EPA CompTox: nenhum resultado reconhecido para '{q}'."]


class ToolTip:
    """Caixa de ajuda exibida ao passar o mouse sobre botões compactos."""

    def __init__(self, widget, text: str, delay: int = 450) -> None:
        self.widget = widget
        self.text = text
        self.delay = delay
        self.tip_window: Optional[tk.Toplevel] = None
        self.after_id: Optional[str] = None
        try:
            self.widget.bind("<Enter>", self.schedule)
            self.widget.bind("<Leave>", self.hide)
            self.widget.bind("<ButtonPress>", self.hide)
        except Exception:
            pass

    def schedule(self, _event=None) -> None:
        self.cancel()
        try:
            self.after_id = self.widget.after(self.delay, self.show)
        except Exception:
            self.after_id = None

    def cancel(self) -> None:
        if self.after_id:
            try:
                self.widget.after_cancel(self.after_id)
            except Exception:
                pass
            self.after_id = None

    def show(self) -> None:
        if self.tip_window is not None or not self.text:
            return
        try:
            x = self.widget.winfo_rootx() + 18
            y = self.widget.winfo_rooty() + self.widget.winfo_height() + 8
            self.tip_window = tw = tk.Toplevel(self.widget)
            tw.wm_overrideredirect(True)
            tw.wm_geometry(f"+{x}+{y}")
            label = tk.Label(
                tw,
                text=self.text,
                justify="left",
                background="#fff8c5",
                foreground="#111827",
                relief="solid",
                borderwidth=1,
                font=("Segoe UI", 9),
                padx=7,
                pady=4,
            )
            label.pack()
        except Exception:
            self.tip_window = None

    def hide(self, _event=None) -> None:
        self.cancel()
        if self.tip_window is not None:
            try:
                self.tip_window.destroy()
            except Exception:
                pass
            self.tip_window = None


class ConsultaCasDcbApp(tk.Tk):
    """Janela principal do DataChem.

    A classe concentra a experiência do usuário: carregar bases, pesquisar,
    filtrar, marcar itens para análise, abrir detalhes, consultar APIs e exportar.
    A lógica de negócio pesada fica fora da classe para ser mais fácil testar e
    reaproveitar no futuro, por exemplo em banco de dados ou API interna.
    """
    def __init__(self) -> None:
        """Prepara estado, preferências locais e monta a janela principal."""
        super().__init__()
        self.title(f"{APP_DISPLAY_NAME} - Alpha")
        self.geometry("1580x820")
        self.minsize(1220, 680)

        self.tables: Dict[str, LoadedTable] = {name: empty_loaded() for name in TABLE_NAMES}
        self.search_type = tk.StringVar(value="AUTO")
        self.search_value = tk.StringVar(value="")
        self.search_display_value = tk.StringVar(value="")
        self.text_search_value = tk.StringVar(value="")
        self._truncating_text_search = False
        self.text_search_value.trace_add("write", self._enforce_text_search_limit)
        self.evaluate_ncm = tk.BooleanVar(value=False)
        self.status_text = tk.StringVar(value="Carregue a base e pesquise materiais por CAS, DCB, texto ou código.")
        self.update_status = tk.StringVar(value=f"Alpha - build {APP_BUILD}")
        self.detected_text = tk.StringVar(value="")
        self.file_summary = tk.StringVar(value="Nenhuma planilha carregada.")
        self.load_audit_status = tk.StringVar(value="Carga: nenhuma base carregada.")
        self.load_audit: Dict[str, Any] = {}
        self.app_config = load_app_config()
        self.sharepoint_folder = tk.StringVar(value=clean_display(self.app_config.get("sharepoint_folder", "")))
        self.sharepoint_folder_text = tk.StringVar(value=self._sharepoint_folder_label())
        self.result_df: pd.DataFrame = pd.DataFrame(columns=RESULT_COLUMNS)
        self.filtered_df: pd.DataFrame = pd.DataFrame(columns=RESULT_COLUMNS)
        self.visible_columns: List[str] = CORE_COLUMNS.copy()
        self.sort_reverse: Dict[str, bool] = {}
        self.filter_column = tk.StringVar(value="Todas as colunas")
        self.filter_value = tk.StringVar(value="")
        self.quick_filter = tk.StringVar(value="")
        self.app_icon_image: Optional[tk.PhotoImage] = None
        self.header_logo_image: Optional[tk.PhotoImage] = None
        self._table_row_records: List[Dict[str, str]] = []
        self._using_sheet = False
        self.search_entry_widget: Optional[ttk.Entry] = None

        self._apply_window_icon(self)
        self._build_layout()

    def _sharepoint_folder_label(self) -> str:
        """Texto amigável exibido para a pasta SharePoint/OneDrive configurada."""
        folder = self.sharepoint_folder.get().strip() if hasattr(self, "sharepoint_folder") else ""
        return f"Pasta SharePoint/OneDrive: {folder}" if folder else "Pasta SharePoint/OneDrive: não configurada"

    def _current_app_folder(self) -> Path:
        """Retorna a pasta do script ou do executável empacotado."""
        if getattr(sys, "frozen", False):
            return Path(sys.executable).resolve().parent
        return Path(__file__).resolve().parent

    def _find_app_asset(self, *names: str) -> Optional[Path]:
        """Procura ícones/logos tanto no ambiente Python quanto no executável."""
        search_folders = [self._current_app_folder(), Path.cwd()]
        if getattr(sys, "_MEIPASS", None):
            search_folders.insert(0, Path(sys._MEIPASS))  # type: ignore[attr-defined]
        for folder in search_folders:
            for name in names:
                candidate = folder / name
                if candidate.exists():
                    return candidate
        return None

    def _load_photo_asset(self, names: Iterable[str]) -> Optional[tk.PhotoImage]:
        """Carrega imagem Tk a partir da primeira arte encontrada na pasta do app."""
        path = self._find_app_asset(*list(names))
        if path is None:
            return None
        try:
            return tk.PhotoImage(file=str(path))
        except Exception:
            return None

    def _load_app_icon_image(self) -> Optional[tk.PhotoImage]:
        """Carrega o ícone pequeno usado na janela e nas telas filhas."""
        return self._load_photo_asset(APP_ICON_IMAGES)

    def _load_header_logo_image(self) -> Optional[tk.PhotoImage]:
        """Carrega a marca DataChem exibida no cabeçalho."""
        return self._load_photo_asset(APP_HEADER_LOGO_IMAGES)

    def _apply_window_icon(self, window: tk.Toplevel) -> None:
        """Aplica ícone do programa em janelas principais e janelas de detalhe."""
        icon_path = self._find_app_asset(APP_ICON_ICO)
        if icon_path is not None:
            try:
                if window is self:
                    window.iconbitmap(default=str(icon_path))
                else:
                    window.iconbitmap(str(icon_path))
            except Exception:
                pass

        if self.app_icon_image is None:
            self.app_icon_image = self._load_app_icon_image()
        if self.app_icon_image is not None:
            try:
                window.iconphoto(True, self.app_icon_image)
            except Exception:
                pass

    def _configure_table_style(self) -> None:
        """Centraliza o tema visual de Tk/ttk para manter o programa consistente."""
        style = ttk.Style(self)
        self.configure(bg=UI_BG)
        style.configure(".", font=("Segoe UI", 9), background=UI_BG, foreground=UI_TEXT)
        style.configure("TFrame", background=UI_BG)
        style.configure("Panel.TFrame", background=UI_PANEL)
        style.configure("TLabel", background=UI_BG, foreground=UI_TEXT)
        style.configure("Muted.TLabel", background=UI_BG, foreground=UI_MUTED)
        style.configure("Panel.TLabel", background=UI_PANEL, foreground=UI_TEXT)
        style.configure("PanelMuted.TLabel", background=UI_PANEL, foreground=UI_MUTED)
        style.configure(
            "TLabelframe",
            background=UI_PANEL,
            bordercolor=UI_BORDER,
            lightcolor=UI_BORDER,
            darkcolor=UI_BORDER,
            relief="solid",
            borderwidth=1,
        )
        style.configure(
            "TLabelframe.Label",
            background=UI_BG,
            foreground=UI_TEXT,
            font=("Segoe UI", 9, "bold"),
        )
        style.configure(
            "TButton",
            padding=(10, 4),
            font=("Segoe UI", 9),
            borderwidth=0,
            relief="flat",
            background="#ffffff",
            foreground=UI_TEXT,
            focuscolor=UI_BG,
        )
        style.map(
            "TButton",
            background=[("active", "#f4f7fa"), ("pressed", "#e7edf3"), ("disabled", "#eef1f4")],
            foreground=[("disabled", "#9aa4b2")],
        )
        style.configure(
            "Primary.TButton",
            padding=(14, 4),
            background=UI_PRIMARY,
            foreground="#ffffff",
            borderwidth=0,
            relief="flat",
            focuscolor=UI_BG,
        )
        style.map(
            "Primary.TButton",
            background=[("active", UI_PRIMARY_DARK), ("pressed", UI_PRIMARY_DARK), ("disabled", "#b8c2cc")],
            foreground=[("disabled", "#eef1f4")],
        )
        style.configure("Tool.TButton", padding=(6, 3))
        style.configure(
            "TEntry",
            padding=(6, 3),
            fieldbackground="#ffffff",
            bordercolor=UI_BORDER,
            lightcolor=UI_BORDER,
            darkcolor=UI_BORDER,
            insertcolor=UI_TEXT,
        )
        style.configure(
            "TCombobox",
            padding=(6, 2),
            fieldbackground="#ffffff",
            bordercolor=UI_BORDER,
            lightcolor=UI_BORDER,
            darkcolor=UI_BORDER,
            arrowcolor=UI_MUTED,
        )
        style.configure("TCheckbutton", background=UI_BG, foreground=UI_TEXT)
        style.configure("TRadiobutton", background=UI_BG, foreground=UI_TEXT)
        style.configure(
            "Vertical.TScrollbar",
            background="#c8d0da",
            troughcolor="#eef1f4",
            bordercolor="#eef1f4",
            arrowcolor=UI_MUTED,
            relief="flat",
        )
        style.configure(
            "Horizontal.TScrollbar",
            background="#c8d0da",
            troughcolor="#eef1f4",
            bordercolor="#eef1f4",
            arrowcolor=UI_MUTED,
            relief="flat",
        )
        style.configure(
            "Result.Treeview",
            background=UI_PANEL,
            fieldbackground=UI_PANEL,
            foreground=UI_TEXT,
            rowheight=23,
            borderwidth=1,
            relief="solid",
        )
        style.configure(
            "Result.Treeview.Heading",
            background=UI_PANEL_SOFT,
            foreground=UI_TEXT,
            font=("Segoe UI", 9, "bold"),
            relief="flat",
        )
        style.map(
            "Result.Treeview",
            background=[("selected", UI_BLUE)],
            foreground=[("selected", "#ffffff")],
        )

    def _card(self, master, *, fg: str = UI_PANEL, corner_radius: int = 14, border: bool = True, height: Optional[int] = None):
        """Cria um painel visual. Usa customtkinter quando disponível e Tk puro como fallback."""
        if ctk is not None:
            kwargs = {
                "fg_color": fg,
                "corner_radius": corner_radius,
                "border_width": 1 if border else 0,
                "border_color": "#d8e0e8",
            }
            if height is not None:
                kwargs["height"] = height
            frame = ctk.CTkFrame(master, **kwargs)
        else:
            frame = tk.Frame(master, bg=fg, highlightbackground="#d8e0e8", highlightthickness=1 if border else 0, bd=0)
        return frame

    def _button(self, master, text: str, command, *, primary: bool = False, small: bool = False):
        """Cria botão padronizado para evitar cada tela com um tamanho/estilo diferente."""
        if ctk is not None:
            fixed_widths = {
                "Selecionar planilhas manualmente": 170,
                "Configurar pasta SharePoint": 150,
                "Carregar base da pasta": 136,
                "Exportar resultado": 118,
                "Abrir detalhes": 112,
                "Histórico": 92,
                "Marcar análise": 118,
                "Aplicar filtro": 104,
                "Limpar filtro": 98,
                "Limpar histórico": 118,
                "Consulta online": 118,
            }
            width = 30 if small else fixed_widths.get(text, max(78, min(138, len(text) * 7 + 22)))
            return ctk.CTkButton(
                master,
                text=text,
                command=command,
                height=27 if not small else 25,
                width=width,
                corner_radius=7,
                fg_color=UI_PRIMARY if primary else "#f3f6f9",
                hover_color=UI_PRIMARY_DARK if primary else "#e6edf5",
                text_color="#ffffff" if primary else UI_TEXT,
                border_width=0 if primary else 1,
                border_color="#cfd8e3",
                font=("Segoe UI", 11),
            )
        return ttk.Button(master, text=text, style="Primary.TButton" if primary else ("Tool.TButton" if small else "TButton"), command=command)

    def _entry(self, master, textvariable: tk.StringVar, *, width: int):
        """Cria campo de texto com visual compacto e consistente."""
        if ctk is not None:
            return ctk.CTkEntry(
                master,
                textvariable=textvariable,
                width=width,
                height=27,
                corner_radius=7,
                border_width=1,
                border_color="#cdd6e0",
                fg_color="#ffffff",
                text_color=UI_TEXT,
                font=("Segoe UI", 11),
            )
        return ttk.Entry(master, textvariable=textvariable, width=max(8, int(width / 7)))

    def _option_menu(self, master, variable: tk.StringVar, values: List[str], *, width: int):
        """Cria seletor de opções usando customtkinter quando disponível."""
        if ctk is not None:
            return ctk.CTkOptionMenu(
                master,
                variable=variable,
                values=values,
                width=width,
                height=27,
                corner_radius=7,
                fg_color="#ffffff",
                button_color="#edf2f7",
                button_hover_color="#dfe7ef",
                text_color=UI_TEXT,
                dropdown_fg_color="#ffffff",
                dropdown_hover_color="#eaf2fb",
                dropdown_text_color=UI_TEXT,
                font=("Segoe UI", 11),
                dropdown_font=("Segoe UI", 11),
            )
        return ttk.Combobox(master, textvariable=variable, state="readonly", width=max(8, int(width / 7)))

    def _add_toolbar_button(self, master, text: str, tooltip: str, command) -> Any:
        """Cria botão compacto da barra de ferramentas com tooltip."""
        btn = self._button(master, text, command, small=True)
        btn.pack(side="left", padx=2, pady=2)
        ToolTip(btn, tooltip)
        return btn

    def _build_layout(self) -> None:
        """Monta a tela principal: cabeçalho, carga de base, busca, painel e tabela."""
        self.columnconfigure(0, weight=1)
        self.rowconfigure(7, weight=1)
        self._configure_table_style()

        header_frame = ttk.Frame(self)
        header_frame.grid(row=0, column=0, sticky="ew", padx=14, pady=(10, 3))
        header_frame.columnconfigure(0, weight=1)
        header_frame.columnconfigure(1, weight=0)

        text_frame = ttk.Frame(header_frame)
        text_frame.grid(row=0, column=0, sticky="nw")

        title = ttk.Label(
            text_frame,
            text=APP_DISPLAY_NAME,
            font=("Segoe UI", 14),
        )
        title.grid(row=0, column=0, sticky="w")

        subtitle = ttk.Label(
            text_frame,
            text=(
                "Dados consolidados do SAP para consulta de materiais químicos por CAS, DCB, texto ou código. "
                "Reúne cadastro, centros, NCM, controle e textos em uma única visão."
            ),
            wraplength=1160,
            justify="left",
        )
        subtitle.grid(row=1, column=0, sticky="w", pady=(3, 0))

        self.header_logo_image = self._load_header_logo_image()
        logo_frame = ttk.Frame(header_frame)
        logo_frame.grid(row=0, column=1, rowspan=2, sticky="ne", padx=(20, 0))
        if self.header_logo_image is not None:
            ttk.Label(logo_frame, image=self.header_logo_image).grid(row=0, column=0, sticky="e")
        ttk.Label(logo_frame, textvariable=self.update_status, style="Muted.TLabel").grid(row=1, column=0, sticky="e", pady=(2, 0))

        toolbar_frame = ttk.Frame(self)
        toolbar_frame.grid(row=1, column=0, sticky="ew", padx=14, pady=(2, 3))
        self._add_toolbar_button(toolbar_frame, "📄", "Selecionar planilhas manualmente", self.load_multiple_tables)
        self._add_toolbar_button(toolbar_frame, "📁", "Configurar pasta SharePoint/OneDrive", self.select_sharepoint_folder)
        self._add_toolbar_button(toolbar_frame, "🔄", "Carregar base da pasta configurada", self.load_from_sharepoint_folder)
        self._add_toolbar_button(toolbar_frame, "⚡", "Recarregar ignorando o cache local das planilhas", lambda: self.load_from_sharepoint_folder(force_reload=True))
        self._add_toolbar_button(toolbar_frame, "🧹", "Limpar cache local das planilhas processadas", self.clear_table_cache)
        ttk.Separator(toolbar_frame, orient="vertical").pack(side="left", fill="y", padx=8, pady=4)
        self._add_toolbar_button(toolbar_frame, "ℹ", "Ver detalhes da carga: origem, arquivo, data e linhas", self.open_load_audit_details)
        ttk.Label(toolbar_frame, textvariable=self.load_audit_status, style="Muted.TLabel").pack(side="left", padx=(12, 0))

        files_frame = self._card(self, height=72)
        files_frame.grid(row=2, column=0, sticky="ew", padx=14, pady=(4, 4))
        files_frame.columnconfigure(1, weight=1)

        ttk.Label(files_frame, text="Base de consulta", style="Panel.TLabel", font=("Segoe UI", 9, "bold")).grid(row=0, column=0, sticky="w", padx=12, pady=(8, 3))
        self.file_summary_label = ttk.Label(files_frame, textvariable=self.file_summary, wraplength=1250, style="PanelMuted.TLabel")
        self.file_summary_label.grid(row=0, column=1, sticky="ew", padx=(0, 12), pady=(8, 3))
        ttk.Label(files_frame, textvariable=self.sharepoint_folder_text, style="PanelMuted.TLabel", wraplength=1450).grid(row=1, column=0, columnspan=2, sticky="ew", padx=12, pady=(0, 8))

        search_frame = ttk.Frame(self)
        search_frame.grid(row=3, column=0, sticky="ew", padx=14, pady=(4, 4))
        search_frame.columnconfigure(12, weight=1)

        ttk.Label(search_frame, text="Pesquisar CAS/DCB:").grid(row=0, column=0, sticky="w", padx=(0, 8))
        cas_input_frame = ttk.Frame(search_frame)
        cas_input_frame.grid(row=0, column=1, sticky="w", padx=(0, 12))
        search_entry = self._entry(cas_input_frame, self.search_display_value, width=220)
        self.search_entry_widget = search_entry
        search_entry.grid(row=0, column=0, sticky="ew")
        search_entry.bind("<Return>", lambda _event: self.search())
        search_entry.bind("<KeyRelease>", self._sync_manual_search_entry)
        self._button(cas_input_frame, "...", self.open_mass_search_dialog, small=True).grid(row=0, column=1, padx=(4, 0))

        ttk.Label(search_frame, text="Pesquisar texto/código:").grid(row=1, column=0, sticky="w", padx=(0, 8), pady=(4, 0))
        text_search_entry = self._entry(search_frame, self.text_search_value, width=365)
        text_search_entry.grid(row=1, column=1, sticky="w", padx=(0, 12), pady=(4, 0))
        text_search_entry.bind("<Return>", lambda _event: self.search())
        ttk.Label(search_frame, text="Complementar: ate 100 caracteres.", style="Muted.TLabel").grid(row=1, column=2, columnspan=4, sticky="w", pady=(4, 0))

        ttk.Radiobutton(search_frame, text="Automático", variable=self.search_type, value="AUTO").grid(row=0, column=2, padx=(0, 8))
        ttk.Radiobutton(search_frame, text="CAS", variable=self.search_type, value="CAS").grid(row=0, column=3, padx=(0, 8))
        ttk.Radiobutton(search_frame, text="DCB", variable=self.search_type, value="DCB").grid(row=0, column=4, padx=(0, 12))
        ttk.Checkbutton(search_frame, text="Avaliar NCM?", variable=self.evaluate_ncm, command=self._update_visible_columns).grid(row=0, column=5, padx=(0, 14))

        self._button(search_frame, "Buscar", self.search, primary=True).grid(row=0, column=6, padx=(0, 8))
        self._button(search_frame, "Limpar", self.clear_results).grid(row=0, column=7, padx=(0, 8))
        self._button(search_frame, "Exportar resultado", self.export_results).grid(row=0, column=8)
        self._button(search_frame, "Abrir detalhes", self.show_row_details).grid(row=0, column=9, padx=(8, 0))
        self._button(search_frame, "Histórico", self.open_search_history).grid(row=0, column=10, padx=(8, 0))
        self._button(search_frame, "Marcar análise", self.toggle_analysis_mark).grid(row=0, column=11, padx=(8, 0))

        filter_frame = ttk.Frame(self)
        filter_frame.grid(row=4, column=0, sticky="ew", padx=14, pady=(0, 4))
        filter_frame.columnconfigure(3, weight=1)

        ttk.Label(filter_frame, text="Filtrar (*):").grid(row=0, column=0, sticky="w", padx=(0, 6))
        self.filter_column_combo = self._option_menu(filter_frame, self.filter_column, ["Todas as colunas"], width=235)
        self.filter_column_combo.grid(row=0, column=1, sticky="w", padx=(0, 8))
        filter_entry = self._entry(filter_frame, self.filter_value, width=270)
        filter_entry.grid(row=0, column=2, sticky="w", padx=(0, 8))
        filter_entry.bind("<Return>", lambda _event: self.apply_filter())
        self._button(filter_frame, "Aplicar filtro", self.apply_filter).grid(row=0, column=3, sticky="w", padx=(0, 8))
        self._button(filter_frame, "Limpar filtro", self.clear_filter).grid(row=0, column=4, sticky="w")

        self.dashboard_frame = self._card(self, corner_radius=10, border=True)
        self.dashboard_frame.grid(row=5, column=0, sticky="ew", padx=14, pady=(0, 5))
        self.dashboard_frame.columnconfigure(0, weight=1)

        self.detected_label = ttk.Label(self, textvariable=self.detected_text, foreground=UI_ALERT, wraplength=1500, justify="left")
        self.detected_label.grid(row=6, column=0, sticky="w", padx=14, pady=(0, 4))

        table_frame = self._card(self, corner_radius=10, border=True)
        table_frame.grid(row=7, column=0, sticky="nsew", padx=14, pady=(2, 5))
        table_frame.columnconfigure(0, weight=1)
        table_frame.rowconfigure(0, weight=1)

        self.sheet = None
        self.tree = None
        self.headings = {
            "CODIGO_MATERIAL": "Código Material",
            "NOME_MATERIAL": "Descrição",
            "QUALIDADE_CADASTRO": "Risco",
            "MARCADO_ANALISE": "Lista análise",
            "TIPO_MATERIAL": "Tipo de material",
            "CAS_DCB": "CAS/DCB",
            "UNIDADE_MEDIDA": "Unidade de medida",
            "STATUS_MATERIAL": "Status",
            "FISCALIZACAO": "Tipo de fiscalização",
            "CONTROLADO": "Controlado",
            "CENTRO": "Centro",
            "ORIGEM": "Origem",
            "NCM": "NCM",
            "NCM_DIVERGENTE": "NCM Divergente",
            "NCM_DIVERGENTE_DETALHE": "Detalhe NCM divergente",
            "SUBSTANCIA_DIVERGENTE": "CAS/DCB divergente",
            "SUBSTANCIA_DIVERGENTE_REGRA": "Regra CAS/DCB",
            "SUBSTANCIA_DIVERGENTE_CHAVE": "Chave CAS/DCB",
            "SUBSTANCIA_DIVERGENTE_NCMS": "NCMs encontrados",
            "SUBSTANCIA_DIVERGENTE_CONTROLADOS": "Controlado encontrado",
            "SUBSTANCIA_DIVERGENTE_MATERIAIS": "Materiais relacionados",
            "SUBSTANCIA_DIVERGENTE_CENTROS": "Centros relacionados",
            "SUBSTANCIA_DIVERGENTE_DETALHE": "Detalhe CAS/DCB divergente",
            "SOLICITACAO_PADRONIZACAO": "Solicitação padronização considerada",
            "RELATORIO_CH_SOLICITACAO": "Solicitação CH",
            "RELATORIO_CH_CENTRO": "Centro CH",
            "RELATORIO_CH_OBSERVACAO_CENTRO": "Obs. CH",
            "RELATORIO_CH_POS_CADASTRO": "CH pós-cadastro",
            "RELATORIO_CH_DATA_CRIACAO": "Data criação CH",
            "RELATORIO_CH_STATUS": "Status CH",
            "RELATORIO_CH_WORKFLOW": "Workflow CH",
            "RELATORIO_CH_QTD_ENCERRADAS": "Qtd CH encerradas",
            "RELATORIO_CH_ULTIMA_ENCERRADA": "Última CH encerrada",
            "RELATORIO_CH_POS_CADASTRO_SOLICITACAO": "Solicitação CH pós-cadastro",
            "RELATORIO_CH_POS_CADASTRO_DATA": "Data CH pós-cadastro",
            "RELATORIO_CH_POS_CADASTRO_WORKFLOW": "Workflow CH pós-cadastro",
            "RELATORIO_CH_POS_CADASTRO_OBSERVACAO": "Obs. CH pós-cadastro",
            "RELATORIO_CH_RESPONSAVEL": "Responsável CH",
            "RELATORIO_CH_ARQUIVO": "Arquivo relatório CH",
            "RELATORIO_CH_CENTRO_ORIGINAL": "Centro CH original",
            "RELATORIO_CH_NCM": "NCM CH",
            "RELATORIO_CH_TIPO_MATERIAL": "Tipo material CH",
            "RELATORIO_CH_DESCRICAO": "Descrição CH",
            "RELATORIO_CH_DADOS_COMPLEMENTARES": "Dados complementares CH",
            "RELATORIO_CH_CARACTERISTICAS": "Características CH",
            "RELATORIO_CH_MATERIAL_CONTROLADO": "Material controlado CH",
            "RELATORIO_CH_CLASSIFICADO_POR": "Classificado por CH",
            "RELATORIO_CH_GRUPO_MERCADORIAS": "Grupo mercadorias CH",
            "RELATORIO_CH_UNIDADE_PEDIDO": "Unidade pedido CH",
            "RELATORIO_CH_UNIDADE_BASICA": "Unidade básica CH",
            "RELATORIO_CH_UTILIZACAO": "Utilização CH",
            "RELATORIO_CH_ORIGEM_MATERIAL": "Origem material CH",
            "RELATORIO_CH_CONDICAO_ARMAZENAMENTO": "Condição armazenamento CH",
            "RELATORIO_CH_DESCRICAO_COMPLETA": "Descrição completa CH",
            "RELATORIO_CH_PRINCIPIO_ATIVO": "Princípio ativo CH",
            "RELATORIO_CH_PORTARIA_344": "Portaria 344 CH",
            "RELATORIO_CH_OBSERVACOES": "Observações CH",
            "RELATORIO_CH_FAMILIA": "Família CH",
            "RELATORIO_CH_GRUPO": "Grupo CH",
            "RELATORIO_CH_SUBGRUPO": "Subgrupo CH",
            "DADOS_MINIMOS_NCM": "Dados mínimos NCM?",
            "CAMPOS_FALTANTES_NCM": "Campos faltantes",
            "RISCO_NCM": "Risco NCM",
            "ANALISE_RECOMENDADA": "Análise recomendada",
            "NCM_SUGERIDO": "NCM sugerido",
            "NCM_CONFIANCA": "Confiança NCM",
            "NCM_OBSERVACAO": "Obs. avaliação NCM",
            "NOME_FABRICANTE": "Fabricante",
            "PUREZA": "Pureza",
            "APRESENTACAO": "Apresentação",
            "CONCENTRACAO_TEXTO": "Concentração/teor",
            "INGREDIENTES": "Ingredientes",
            "TIPO_REGISTRO": "Tipo registro",
            "ESTRUTURA_MOLECULAR": "Estrutura molecular",
            "MTUSE": "Utilização (MBEW-MTUSE)",
            "MTORG": "Origem (MBEW-MTORG)",
            "LISTA_CONTROLE_PORTARIA": "Lista Controle/Portaria",
            "CAS": "CAS",
            "DCB": "DCB",
            "DCB_STATUS_ANVISA": "Status DCB Anvisa",
            "DCB_ALERTA_ANVISA": "Alerta DCB Anvisa",
            "DCB_SUGESTAO_ANVISA": "DCB Anvisa",
            "DCB_CAS_ANVISA": "CAS Anvisa",
            "DCB_CLASSIFICACAO_ANVISA": "Classificação Anvisa",
            "DCB_NUMERO_ANVISA": "Nº DCB Anvisa",
            "CLASSE_CL30N": "Classe CL30N",
            "DATA_CADASTRO_SAP": "Data cadastro SAP",
            "DATA_CADASTRO_SAP_SORT": "Data cadastro SAP ordenação",
            "TEXTO_GERAL": "Texto Geral",
            "TEXTO_QM": "Texto QM",
            "TEXTO_SD": "Texto SD",
            "TEXTO_PEDIDO_COMPRAS": "Texto Pedido Compras",
            "TEXTO_CONSOLIDADO": "Texto Consolidado",
            "ORIGEM_CENTRO": "Origem Centro",
            "MATCH_POR": "Match",
            "ZAUSPMAT_COMPLEMENTO": "Origem complemento ZAUSPMAT",
            "ZAUSPMAT_GGREM": "Código GGREM ZAUSPMAT",
            "ZAUSPMAT_NOME_GENERICO": "Nome genérico ZAUSPMAT",
            "ZAUSPMAT_ESTADO_FISICO": "Estado físico ZAUSPMAT",
            "ZAUSPMAT_FORMA_FARMACEUTICA": "Forma farmacêutica ZAUSPMAT",
            "ZAUSPMAT_LIMS": "Material LIMS ZAUSPMAT",
            "ZAUSPMAT_PROPAGADO": "Material propagado ZAUSPMAT",
            "ZAUSPMAT_UDATE": "Data alteração ZAUSPMAT",
            "ZAUSPMAT_UTIME": "Hora alteração ZAUSPMAT",
            "ZAUSPMAT_ERNAM": "Usuário criação ZAUSPMAT",
            "ZAUSPMAT_AENAM": "Usuário alteração ZAUSPMAT",
            "ZAUSPMAT_ATWRT_OLD": "Valor anterior ZAUSPMAT",
            "CENTROS_DO_ITEM": "Centros do Item",
            "NCMS_DO_ITEM": "NCMs do Item",
            "ALERTA_NCM": "Alerta NCM",
            "DETALHE_COMPLETO": "Detalhe Completo",
            "ALERTAS_CADASTRO": "Alertas Cadastro",
            "PROXIMA_ACAO": "Próxima ação",
        }
        widths = {
            "CODIGO_MATERIAL": 115,
            "NOME_MATERIAL": 330,
            "QUALIDADE_CADASTRO": 78,
            "MARCADO_ANALISE": 95,
            "TIPO_MATERIAL": 115,
            "CAS_DCB": 150,
            "UNIDADE_MEDIDA": 120,
            "STATUS_MATERIAL": 80,
            "FISCALIZACAO": 155,
            "LISTA_CONTROLE_PORTARIA": 185,
            "CONTROLADO": 110,
            "CENTRO": 70,
            "ORIGEM": 90,
            "NCM": 115,
            "NCMS_DO_ITEM": 170,
            "NCM_DIVERGENTE": 135,
            "NCM_DIVERGENTE_DETALHE": 330,
            "SUBSTANCIA_DIVERGENTE": 145,
            "SUBSTANCIA_DIVERGENTE_REGRA": 145,
            "SUBSTANCIA_DIVERGENTE_CHAVE": 150,
            "SUBSTANCIA_DIVERGENTE_NCMS": 210,
            "SUBSTANCIA_DIVERGENTE_CONTROLADOS": 190,
            "SUBSTANCIA_DIVERGENTE_MATERIAIS": 260,
            "SUBSTANCIA_DIVERGENTE_CENTROS": 200,
            "SUBSTANCIA_DIVERGENTE_DETALHE": 380,
            "SOLICITACAO_PADRONIZACAO": 235,
            "RELATORIO_CH_SOLICITACAO": 120,
            "RELATORIO_CH_CENTRO": 85,
            "RELATORIO_CH_OBSERVACAO_CENTRO": 430,
            "RELATORIO_CH_POS_CADASTRO": 125,
            "RELATORIO_CH_DATA_CRIACAO": 135,
            "RELATORIO_CH_STATUS": 120,
            "RELATORIO_CH_WORKFLOW": 150,
            "RELATORIO_CH_QTD_ENCERRADAS": 135,
            "RELATORIO_CH_ULTIMA_ENCERRADA": 240,
            "RELATORIO_CH_POS_CADASTRO_SOLICITACAO": 180,
            "RELATORIO_CH_POS_CADASTRO_DATA": 150,
            "RELATORIO_CH_POS_CADASTRO_WORKFLOW": 190,
            "RELATORIO_CH_POS_CADASTRO_OBSERVACAO": 360,
            "RELATORIO_CH_RESPONSAVEL": 170,
            "RELATORIO_CH_ARQUIVO": 260,
            "RELATORIO_CH_CENTRO_ORIGINAL": 180,
            "RELATORIO_CH_NCM": 115,
            "RELATORIO_CH_TIPO_MATERIAL": 170,
            "RELATORIO_CH_DESCRICAO": 280,
            "RELATORIO_CH_DADOS_COMPLEMENTARES": 320,
            "RELATORIO_CH_CARACTERISTICAS": 320,
            "DADOS_MINIMOS_NCM": 140,
            "CAMPOS_FALTANTES_NCM": 260,
            "RISCO_NCM": 95,
            "ANALISE_RECOMENDADA": 360,
            "NCM_SUGERIDO": 125,
            "NCM_CONFIANCA": 105,
            "NCM_OBSERVACAO": 360,
            "NOME_FABRICANTE": 150,
            "PUREZA": 90,
            "APRESENTACAO": 170,
            "CONCENTRACAO_TEXTO": 180,
            "INGREDIENTES": 240,
            "TIPO_REGISTRO": 115,
            "ESTRUTURA_MOLECULAR": 180,
            "MTUSE": 155,
            "MTORG": 145,
            "LISTA_CONTROLE_PORTARIA": 170,
            "CAS": 125,
            "DCB": 160,
            "DCB_STATUS_ANVISA": 135,
            "DCB_ALERTA_ANVISA": 240,
            "DCB_SUGESTAO_ANVISA": 180,
            "DCB_CAS_ANVISA": 125,
            "DCB_CLASSIFICACAO_ANVISA": 135,
            "DCB_NUMERO_ANVISA": 115,
            "CLASSE_CL30N": 110,
            "DATA_CADASTRO_SAP": 130,
            "DATA_CADASTRO_SAP_SORT": 150,
            "ORIGEM_CENTRO": 145,
            "MATCH_POR": 80,
            "ZAUSPMAT_COMPLEMENTO": 360,
            "ZAUSPMAT_GGREM": 135,
            "ZAUSPMAT_NOME_GENERICO": 190,
            "ZAUSPMAT_ESTADO_FISICO": 160,
            "ZAUSPMAT_FORMA_FARMACEUTICA": 190,
            "ZAUSPMAT_LIMS": 140,
            "ZAUSPMAT_PROPAGADO": 155,
            "ZAUSPMAT_UDATE": 150,
            "ZAUSPMAT_UTIME": 140,
            "ZAUSPMAT_ERNAM": 170,
            "ZAUSPMAT_AENAM": 170,
            "ZAUSPMAT_ATWRT_OLD": 190,
            "ALERTAS_CADASTRO": 330,
            "PROXIMA_ACAO": 240,
        }
        self.column_widths = widths
        if Sheet is not None:
            self._using_sheet = True
            self.sheet = Sheet(
                table_frame,
                headers=[self.headings.get(col, col) for col in RESULT_COLUMNS],
                show_row_index=False,
                show_x_scrollbar=True,
                show_y_scrollbar=True,
                default_row_height=24,
                default_header_height=27,
                font=("Segoe UI", 9, "normal"),
                header_font=("Segoe UI", 9, "bold"),
                table_bg=UI_PANEL,
                table_fg=UI_TEXT,
                table_grid_fg="#e7ecf2",
                header_bg=UI_PANEL_SOFT,
                header_fg=UI_TEXT,
                header_grid_fg="#dbe3eb",
                frame_bg=UI_PANEL,
                outline_color=UI_BORDER,
                outline_thickness=1,
                alternate_color=UI_GRID_ALT,
                table_selected_cells_bg=UI_BLUE,
                table_selected_cells_fg="#ffffff",
                table_selected_rows_bg=UI_BLUE,
                table_selected_rows_fg="#ffffff",
                table_selected_columns_bg=UI_BLUE,
                table_selected_columns_fg="#ffffff",
                table_selected_cells_border_fg=UI_BLUE,
                table_selected_box_cells_fg=UI_BLUE,
                table_selected_box_rows_fg=UI_BLUE,
                scrollbar_show_arrows=False,
                vertical_scroll_background=UI_PANEL,
                horizontal_scroll_background=UI_PANEL,
                vertical_scroll_troughcolor="#e9edf2",
                horizontal_scroll_troughcolor="#e9edf2",
                vertical_scroll_not_active_bg="#bfc9d4",
                horizontal_scroll_not_active_bg="#bfc9d4",
                vertical_scroll_active_bg="#8d9aaa",
                horizontal_scroll_active_bg="#8d9aaa",
                vertical_scroll_pressed_bg="#748292",
                horizontal_scroll_pressed_bg="#748292",
                vertical_scroll_bordercolor=UI_PANEL,
                horizontal_scroll_bordercolor=UI_PANEL,
                vertical_scroll_relief="flat",
                horizontal_scroll_relief="flat",
                display_selected_fg_over_highlights=False,
                header_align="center",
                align="w",
            )
            self.sheet.enable_bindings(
                "single_select",
                "row_select",
                "column_select",
                "drag_select",
                "drag_select_cells",
                "ctrl_select",
                "select_all",
                "arrowkeys",
                "copy",
                "column_width_resize",
                "right_click_popup_menu",
            )
            self.sheet.bind("<Double-Button-1>", self.show_row_details)
            self.sheet.bind("<Return>", self.show_row_details)
            self.sheet.bind("<KP_Enter>", self.show_row_details)
            self.sheet.bind("<Control-Return>", self.show_row_details)
            self.sheet.bind("<Control-KP_Enter>", self.show_row_details)
            self.sheet.extra_bindings("column_select", self._on_sheet_column_select)
            self.sheet.grid(row=0, column=0, sticky="nsew")
        else:
            self.tree = ttk.Treeview(table_frame, columns=RESULT_COLUMNS, show="headings", style="Result.Treeview")
            for col in RESULT_COLUMNS:
                self.tree.heading(col, text=self.headings.get(col, col), command=lambda c=col: self.sort_by_column(c))
                self.tree.column(col, width=widths.get(col, 120), minwidth=60, anchor="w")

            y_scroll = ttk.Scrollbar(table_frame, orient="vertical", command=self.tree.yview)
            x_scroll = ttk.Scrollbar(table_frame, orient="horizontal", command=self.tree.xview)
            self.tree.configure(yscrollcommand=y_scroll.set, xscrollcommand=x_scroll.set)
            self.tree.tag_configure("row_even", background="#ffffff")
            self.tree.tag_configure("row_odd", background="#f5f7f9")
            self.tree.bind("<Double-1>", self.show_row_details)
            self.tree.grid(row=0, column=0, sticky="nsew")
            y_scroll.grid(row=0, column=1, sticky="ns")
            x_scroll.grid(row=1, column=0, sticky="ew")
        self._update_visible_columns(refresh=False)
        self._update_dashboard(pd.DataFrame(columns=RESULT_COLUMNS))

        footer = ttk.Frame(self)
        footer.grid(row=8, column=0, sticky="ew", padx=16, pady=(0, 12))
        footer.columnconfigure(0, weight=1)
        ttk.Label(footer, textvariable=self.status_text).grid(row=0, column=0, sticky="w")

    def _current_visible_columns(self) -> List[str]:
        """Define quais colunas aparecem na tela principal."""
        cols = CORE_COLUMNS.copy()
        if self.evaluate_ncm.get():
            cols += NCM_EVALUATION_COLUMNS
        return cols

    def _update_visible_columns(self, refresh: bool = True) -> None:
        """Atualiza a tabela quando o usuário liga/desliga avaliação de NCM."""
        self.visible_columns = self._current_visible_columns()
        if getattr(self, "_using_sheet", False) and getattr(self, "sheet", None) is not None:
            displayed = [RESULT_COLUMNS.index(col) for col in self.visible_columns if col in RESULT_COLUMNS]
            self.sheet.display_columns(displayed, all_columns_displayed=False, reset_col_positions=True, redraw=False)
            for display_idx, col in enumerate(self.visible_columns):
                self.sheet.column_width(display_idx, width=self.column_widths.get(col, 120), redraw=False)
            self.sheet.refresh()
        elif getattr(self, "tree", None) is not None:
            self.tree.configure(displaycolumns=self.visible_columns)
        if hasattr(self, "filter_column_combo"):
            options = ["Todas as colunas"] + [self.headings.get(col, col) for col in self.visible_columns]
            self.filter_column_combo.configure(values=options)
            if self.filter_column.get() not in options:
                self.filter_column.set("Todas as colunas")
        if refresh:
            self.apply_filter(update_status=False)

    def _dashboard_button(self, master, title: str, value: int | str, kind: str, color: str = UI_TEXT):
        """Cria um card clicável do painel de alertas."""
        text = f"{title}\n{value}"
        if ctk is not None:
            return ctk.CTkButton(
                master,
                text=text,
                command=lambda k=kind: self.apply_quick_filter(k),
                width=132,
                height=46,
                corner_radius=9,
                fg_color="#ffffff",
                hover_color="#eef4f8",
                text_color=color,
                border_width=1,
                border_color="#d8e0e8",
                font=("Segoe UI", 11, "bold"),
            )
        return ttk.Button(master, text=text, command=lambda k=kind: self.apply_quick_filter(k))

    def _update_dashboard(self, data: pd.DataFrame) -> None:
        """Atualiza o painel de alertas com contagem por material único.

        O painel funciona como navegação da busca atual, não como filtro
        acumulativo. Por isso ele conta o resultado completo da última busca:
        o usuário pode clicar em "Sem NCM" direto, mesmo que esteja olhando
        "Atenção" ou outro card naquele momento.
        """
        if not hasattr(self, "dashboard_frame"):
            return
        for child in self.dashboard_frame.winfo_children():
            child.destroy()

        if data is None or data.empty:
            ttk.Label(
                self.dashboard_frame,
                text="Painel de alertas: faça uma busca para ver pendências por material, NCM, textos e itens em análise.",
                style="PanelMuted.TLabel",
            ).grid(row=0, column=0, sticky="w", padx=12, pady=9)
            return

        def series_text(col: str) -> pd.Series:
            if col not in data.columns:
                return pd.Series([""] * len(data), index=data.index)
            return data[col].fillna("").astype(str).map(clean_display)

        def count_materials(mask: pd.Series) -> int:
            if mask is None:
                return 0
            mask = mask.reindex(data.index, fill_value=False).fillna(False).astype(bool)
            subset = data.loc[mask]
            if subset.empty:
                return 0
            if "CODIGO_MATERIAL" not in subset.columns:
                return int(len(subset))
            codes = subset["CODIGO_MATERIAL"].fillna("").astype(str).map(clean_display)
            filled_codes = codes[codes.ne("")]
            blank_rows = int(codes.eq("").sum())
            return int(filled_codes.nunique() + blank_rows)

        total_rows = len(data)
        materials = count_materials(pd.Series(True, index=data.index))
        critical = count_materials(series_text("QUALIDADE_CADASTRO").eq("Crítico"))
        attention = count_materials(series_text("QUALIDADE_CADASTRO").eq("Atenção"))
        ncm_div = count_materials(series_text("NCM_DIVERGENTE").ne(""))
        substancia_div = count_materials(series_text("SUBSTANCIA_DIVERGENTE").ne(""))
        sem_cas_dcb = count_materials(series_text("CAS").eq("") & series_text("DCB").eq("")) if {"CAS", "DCB"}.issubset(data.columns) else 0
        sem_ncm = count_materials(series_text("NCM").eq(""))
        dcb_anvisa_alerta = count_materials(series_text("DCB_ALERTA_ANVISA").ne(""))
        ch_pos_cadastro = count_materials(series_text("RELATORIO_CH_POS_CADASTRO").ne(""))
        marcados = count_materials(series_text("MARCADO_ANALISE").eq("SIM"))

        metrics = [
            ("Linhas", total_rows, "all", UI_TEXT),
            ("Materiais", materials, "all", UI_TEXT),
            ("Críticos", int(critical), "critical", UI_ALERT),
            ("Atenção", int(attention), "attention", "#a15c00"),
            ("NCM diverg.", int(ncm_div), "ncm", UI_ALERT),
            ("CAS/DCB diverg.", int(substancia_div), "substancia", "#a15c00"),
            ("Sem CAS e DCB", int(sem_cas_dcb), "sem_cas_dcb", "#a15c00"),
            ("Sem NCM", int(sem_ncm), "sem_ncm", UI_ALERT),
            ("DCB Anvisa", int(dcb_anvisa_alerta), "dcb_anvisa", "#a15c00"),
            ("CH pós-cad.", int(ch_pos_cadastro), "ch_pos", "#a15c00"),
            ("Em análise", int(marcados), "marked", UI_PRIMARY),
        ]
        for idx, (title, value, kind, color) in enumerate(metrics):
            self._dashboard_button(self.dashboard_frame, title, value, kind, color).grid(row=0, column=idx, padx=(10 if idx == 0 else 0, 8), pady=8, sticky="w")
        ttk.Label(
            self.dashboard_frame,
            text="Alertas contados por material único na busca atual; os cards trocam a visão e não acumulam filtros entre si.",
            style="PanelMuted.TLabel",
        ).grid(row=1, column=0, columnspan=len(metrics), sticky="w", padx=12, pady=(0, 8))

    def _apply_quick_filter_to_data(self, data: pd.DataFrame, kind: Optional[str] = None) -> pd.DataFrame:
        """Aplica o filtro rápido escolhido no painel de alertas."""
        kind = clean_display(kind if kind is not None else self.quick_filter.get())
        if data is None or data.empty or not kind or kind == "all":
            return data
        if kind == "critical" and "QUALIDADE_CADASTRO" in data.columns:
            return data[data["QUALIDADE_CADASTRO"].fillna("").astype(str).eq("Crítico")].copy()
        if kind == "attention" and "QUALIDADE_CADASTRO" in data.columns:
            return data[data["QUALIDADE_CADASTRO"].fillna("").astype(str).eq("Atenção")].copy()
        if kind == "ncm" and "NCM_DIVERGENTE" in data.columns:
            return data[data["NCM_DIVERGENTE"].fillna("").astype(str).str.strip().ne("")].copy()
        if kind == "substancia" and "SUBSTANCIA_DIVERGENTE" in data.columns:
            return data[data["SUBSTANCIA_DIVERGENTE"].fillna("").astype(str).str.strip().ne("")].copy()
        if kind == "sem_cas_dcb" and {"CAS", "DCB"}.issubset(data.columns):
            return data[(data["CAS"].fillna("").astype(str).str.strip().eq("")) & (data["DCB"].fillna("").astype(str).str.strip().eq(""))].copy()
        if kind == "sem_ncm" and "NCM" in data.columns:
            return data[data["NCM"].fillna("").astype(str).str.strip().eq("")].copy()
        if kind == "dcb_anvisa" and "DCB_ALERTA_ANVISA" in data.columns:
            return data[data["DCB_ALERTA_ANVISA"].fillna("").astype(str).str.strip().ne("")].copy()
        if kind == "ch_pos" and "RELATORIO_CH_POS_CADASTRO" in data.columns:
            return data[data["RELATORIO_CH_POS_CADASTRO"].fillna("").astype(str).str.strip().ne("")].copy()
        if kind == "marked" and "MARCADO_ANALISE" in data.columns:
            return data[data["MARCADO_ANALISE"].fillna("").astype(str).eq("SIM")].copy()
        return data

    def _quick_filter_label(self, kind: str) -> str:
        """Nome amigável do filtro rápido usado no rodapé."""
        return {
            "all": "todos os resultados",
            "critical": "cadastros críticos",
            "attention": "cadastros com atenção",
            "ncm": "NCM divergente",
            "substancia": "CAS/DCB com NCM ou controlado divergente",
            "sem_cas_dcb": "sem CAS e DCB",
            "sem_ncm": "sem NCM",
            "dcb_anvisa": "alerta DCB Anvisa",
            "ch_pos": "CH encerrada posterior ao cadastro SAP",
            "marked": "lista de análise",
        }.get(kind, kind)

    def apply_quick_filter(self, kind: str) -> None:
        """Ativa filtro rápido e atualiza rodapé com uma frase compreensível."""
        previous_kind = clean_display(self.quick_filter.get())
        label = self._quick_filter_label(kind)
        if kind != "all" and self.result_df is not None and not self.result_df.empty:
            # A prévia usa a busca completa. Assim um card consegue trocar a
            # visão diretamente, sem depender do card que estava ativo antes.
            preview = self._apply_quick_filter_to_data(self.result_df.copy(), kind=kind)
            if preview is None or preview.empty:
                self.status_text.set(
                    f"Filtro rápido: {label} não possui itens nesta busca. A tabela foi mantida para não parecer erro."
                )
                self.quick_filter.set(previous_kind)
                return
        self.quick_filter.set(kind)
        self.apply_filter(update_status=False)
        self.status_text.set(f"Filtro rápido: {label}. {len(self.filtered_df):,} linha(s) exibida(s).".replace(",", "."))

    def _on_sheet_column_select(self, event=None) -> None:
        """Ordena a tabela quando o usuário clica no cabeçalho do tksheet."""
        if not getattr(self, "_using_sheet", False) or getattr(self, "sheet", None) is None:
            return
        selected = event.get("selected") if isinstance(event, dict) else getattr(event, "selected", None)
        col_idx = getattr(selected, "column", None)
        if col_idx is None:
            col_idx = getattr(event, "column", None)
        try:
            displayed_col = int(col_idx)
            data_col = self.sheet.displayed_column_to_data(displayed_col)
        except Exception:
            return
        if 0 <= data_col < len(RESULT_COLUMNS):
            self.after_idle(lambda col=RESULT_COLUMNS[data_col]: self.sort_by_column(col))

    def _column_from_heading(self, label: str) -> Optional[str]:
        """Converte o nome visível da coluna para o nome técnico do DataFrame."""
        if label == "Todas as colunas":
            return None
        for col in self.visible_columns:
            if self.headings.get(col, col) == label:
                return col
        return None

    def apply_filter(self, update_status: bool = True) -> None:
        """Aplica filtro textual sobre a visão atual, usando a mesma lógica de asterisco."""
        data = self.result_df.copy() if self.result_df is not None else pd.DataFrame(columns=RESULT_COLUMNS)
        data = self._apply_quick_filter_to_data(data)
        filtro = self.filter_value.get().strip()
        col = self._column_from_heading(self.filter_column.get())

        if not data.empty and filtro:
            pattern = build_sap_like_text_regex(filtro)
            if col:
                values = data[col].fillna("").astype(str).map(normalize_free_search)
                mask = values.str.contains(pattern, regex=True, na=False) if pattern else pd.Series(False, index=data.index)
            else:
                use_cols = [c for c in self.visible_columns if c in data.columns]
                values = data[use_cols].fillna("").astype(str).agg(" ".join, axis=1).map(normalize_free_search)
                mask = values.str.contains(pattern, regex=True, na=False) if pattern else pd.Series(False, index=data.index)
            data = data.loc[mask].copy()

        self.filtered_df = data
        self._populate_table(self.filtered_df)
        if update_status and filtro:
            self.status_text.set(f"Filtro aplicado: {len(self.filtered_df):,} linha(s) exibida(s).".replace(",", "."))

    def clear_filter(self) -> None:
        """Limpa filtro manual e filtro rápido, preservando o resultado da busca."""
        self.filter_value.set("")
        self.filter_column.set("Todas as colunas")
        self.quick_filter.set("")
        self.apply_filter(update_status=False)
        if self.result_df is not None and not self.result_df.empty:
            self.status_text.set(f"Filtro limpo. {len(self.filtered_df):,} linha(s) exibida(s).".replace(",", "."))

    def sort_by_column(self, col: str) -> None:
        """Ordena coluna sem quebrar códigos numéricos com zeros à esquerda."""
        if self.filtered_df is None or self.filtered_df.empty or col not in self.filtered_df.columns:
            return
        reverse = self.sort_reverse.get(col, False)

        def sort_key(value: object):
            text = clean_display(value)
            text_norm = strip_accents(text).lower()
            digits = re.sub(r"\D+", "", text)
            if digits and col in {"CODIGO_MATERIAL", "CENTRO", "NCM", "CAS_DCB", "CAS", "DCB"}:
                try:
                    return (0, 0, int(digits), text_norm)
                except Exception:
                    pass
            return (0 if text else 1, 1, 0, text_norm)

        data = self.filtered_df.copy()
        data["__SORT_KEY__"] = data[col].map(sort_key)
        data = data.sort_values("__SORT_KEY__", ascending=not reverse, kind="mergesort").drop(columns=["__SORT_KEY__"])
        self.filtered_df = data
        self.sort_reverse[col] = not reverse
        self._populate_table(self.filtered_df)

    def _set_file_summary(self, message: str, level: str = "info") -> None:
        """Atualiza a mensagem de carga de forma minimalista."""
        self.file_summary.set(message)
        color_map = {
            "ok": "#2e7d32",
            "warning": "#a15c00",
            "error": "#b00020",
            "info": "#555555",
        }
        label = getattr(self, "file_summary_label", None)
        if label is not None:
            label.configure(foreground=color_map.get(level, "#555555"))

    def _set_diagnostics(self, message: str = "", level: str = "error") -> None:
        """Atualiza mensagem técnica discreta, usada só quando há algo relevante."""
        self.detected_text.set(message)
        color_map = {
            "error": "#b00020",
            "warning": "#a15c00",
            "info": "#555555",
        }
        label = getattr(self, "detected_label", None)
        if label is not None:
            label.configure(foreground=color_map.get(level, "#b00020"))

    def _store_loaded_table(self, kind: str, loaded: LoadedTable) -> None:
        """Guarda uma tabela carregada, concatenando os relatórios CH trimestrais.

        Para CL30N/MARA/MARC/MBEW vale o arquivo mais recente escolhido. O
        relatório CH é histórico: cada arquivo cobre um período, então vários
        arquivos precisam conviver na mesma base para a solicitação antiga não
        desaparecer quando o usuário pesquisa um material já cadastrado.
        """
        if kind != "RELATORIO_CH":
            self.tables[kind] = loaded
            return

        parsed = loaded.parsed.copy() if loaded.parsed is not None else pd.DataFrame()
        if loaded.path is not None:
            parsed["RELATORIO_CH_ARQUIVO"] = loaded.path.name

        current = self.tables.get(kind, empty_loaded())
        if current.parsed is not None and not current.parsed.empty:
            combined = pd.concat([current.parsed, parsed], ignore_index=True).fillna("")
            dedupe_cols = [col for col in combined.columns if col != "RELATORIO_CH_ARQUIVO"]
            combined = combined.drop_duplicates(subset=dedupe_cols if dedupe_cols else None)
            detected = (current.detected + "\n" + loaded.detected).strip()
        else:
            combined = parsed
            detected = loaded.detected
        self.tables[kind] = LoadedTable(path=loaded.path, raw=None, parsed=combined, detected=detected)

    def _load_table_paths(self, paths: Iterable[Path], *, source_label: str, reset_tables: bool = True, force_reload: bool = False) -> None:
        """Carrega, identifica, parseia e cacheia as planilhas escolhidas.

        A função atende tanto seleção manual quanto carga automática da pasta
        SharePoint/OneDrive. Quando possível, reutiliza cache local para não
        ficar relendo arquivos grandes sem necessidade.
        """
        if reset_tables:
            self.tables = {name: empty_loaded() for name in TABLE_NAMES}

        loaded_names: List[str] = []
        errors: List[str] = []
        ignored: List[str] = []
        report_files_loaded = 0
        report_rows_loaded = 0
        report_cache_files = 0
        started_at = datetime.now()
        audit_records: List[Dict[str, Any]] = []
        cache_used_count = 0
        planilha_lida_count = 0

        for item in paths:
            path = Path(item)
            try:
                cached = None if force_reload else load_table_cache(path)
                from_cache = cached is not None
                if cached is not None:
                    kind, loaded = cached
                    parsed = loaded.parsed if loaded.parsed is not None else pd.DataFrame()
                    if kind == "RELATORIO_CH":
                        parsed = parsed.copy()
                        parsed["RELATORIO_CH_ARQUIVO"] = path.name
                        loaded = LoadedTable(path=path, raw=None, parsed=parsed, detected=loaded.detected)
                    self._store_loaded_table(kind, loaded)
                else:
                    raw = read_table_file(path)
                    kind = detect_table_kind(path, raw)
                    if not kind:
                        ignored.append(f"{path.name}: não consegui identificar se é CL30N, MARA, MARC, MBEW, TEXTOS/ZSD014, DCB Anvisa, ZAUSPMAT, MARD ou Relatório CH")
                        continue
                    parsed, detected = PARSERS[kind](raw)
                    if kind == "RELATORIO_CH":
                        parsed = parsed.copy()
                        parsed["RELATORIO_CH_ARQUIVO"] = path.name
                    loaded = LoadedTable(path=path, raw=raw, parsed=parsed, detected=detected)
                    self._store_loaded_table(kind, loaded)
                    save_table_cache(path, kind, parsed, detected)
                if from_cache:
                    cache_used_count += 1
                else:
                    planilha_lida_count += 1
                audit_records.append({
                    "tabela": kind,
                    "origem": "CACHE LOCAL" if from_cache else "PLANILHA",
                    "arquivo": path.name,
                    "caminho": str(path),
                    "modificado_em": file_mtime_display(path),
                    "linhas_lidas": int(len(parsed)) if parsed is not None else 0,
                    "linhas_apos_filtro": "",
                })
                if kind == "MARD":
                    obs = " (carregada, mas não usada no resultado)"
                elif kind == "TEXTOS":
                    obs = " (usada na pesquisa por texto/código)"
                elif kind == "DCB_ANVISA":
                    obs = " (base oficial local para validar CAS/DCB)"
                elif kind == "ZAUSPMAT":
                    obs = " (complemento técnico exibido nos detalhes)"
                elif kind == "RELATORIO_CH":
                    obs = " (histórico de solicitações CH)"
                else:
                    obs = ""
                if from_cache:
                    obs += " (cache local)"
                mtime = file_mtime_display(path)
                mtime_txt = f" | atualizado em {mtime}" if mtime else ""
                if kind == "RELATORIO_CH":
                    report_files_loaded += 1
                    report_rows_loaded += int(len(parsed))
                    report_cache_files += 1 if from_cache else 0
                else:
                    loaded_names.append(f"{kind}: {path.name} ({len(parsed):,} linha(s)){mtime_txt}{obs}".replace(",", "."))
            except Exception as exc:
                errors.append(f"{path.name}: {exc}")

        if report_files_loaded:
            cache_txt = f"; {report_cache_files} via cache local" if report_cache_files else ""
            loaded_names.append(
                f"RELATORIO_CH: {report_files_loaded} arquivo(s), {report_rows_loaded:,} linha(s){cache_txt} (histórico de solicitações CH)".replace(",", ".")
            )

        material_type_filter_msg = apply_material_type_filter_to_loaded_tables(self.tables)
        if material_type_filter_msg:
            loaded_names.append(material_type_filter_msg)

        rows_after_by_table: Dict[str, int] = {}
        for table_name, state in self.tables.items():
            parsed_df = state.parsed if state is not None else None
            if parsed_df is not None:
                rows_after_by_table[table_name] = int(len(parsed_df))
        for record in audit_records:
            record["linhas_apos_filtro"] = rows_after_by_table.get(clean_display(record.get("tabela", "")), "")

        if force_reload:
            modo_carga = "PLANILHAS LIDAS AGORA - SEM CACHE"
        elif cache_used_count and planilha_lida_count:
            modo_carga = "CARGA MISTA - PLANILHA E CACHE"
        elif cache_used_count:
            modo_carga = "CACHE LOCAL"
        elif planilha_lida_count:
            modo_carga = "PLANILHAS LIDAS AGORA"
        else:
            modo_carga = "SEM CARGA"
        self.load_audit = {
            "modo_carga": modo_carga,
            "source_label": source_label,
            "force_reload": bool(force_reload),
            "data_carga": started_at.strftime("%d/%m/%Y %H:%M:%S"),
            "cache_usado": cache_used_count,
            "planilhas_lidas": planilha_lida_count,
            "tipos_permitidos": sorted(allowed_material_type_codes()),
            "filtro_tipos": material_type_filter_msg,
            "arquivos": audit_records,
            "erros": errors.copy(),
            "ignorados": ignored.copy(),
        }
        self._refresh_load_audit_status()

        self.clear_results(reset_search=False)
        missing_required = [name for name in REQUIRED_TABLES if not self.tables[name].path]
        self._refresh_detected_text()

        msg_parts: List[str] = []
        if loaded_names:
            msg_parts.append("Carregado:\n" + "\n".join(loaded_names))
        if missing_required:
            msg_parts.append("\nTabelas obrigatórias não carregadas:\n" + "\n".join(missing_required))
        if ignored:
            msg_parts.append("\nNão identificado:\n" + "\n".join(ignored))
        if errors:
            msg_parts.append("\nErros:\n" + "\n".join(errors))

        if errors or ignored:
            detalhes = []
            if errors:
                detalhes.append("Erros: " + " | ".join(errors[:3]))
            if ignored:
                detalhes.append("Não identificado: " + " | ".join(ignored[:3]))
            if len(errors) + len(ignored) > 3:
                detalhes.append("ver detalhes na janela de aviso")
            self._set_file_summary("Erro ao carregar planilhas. " + " ".join(detalhes), "error")
            self._set_diagnostics("Corrija os arquivos indicados e carregue novamente.", "error")
            self.status_text.set(f"Carga concluída com erro por {source_label}.")
        elif missing_required:
            self._set_file_summary("Planilhas carregadas com pendência. Faltam: " + ", ".join(missing_required) + ".", "error")
            self._set_diagnostics("A base está incompleta; o resultado pode ficar com campos em branco.", "error")
            self.status_text.set(f"Base carregada parcialmente por {source_label}.")
        elif loaded_names:
            self._set_file_summary("Planilhas carregadas.", "ok")
            self._set_diagnostics("")
            self.status_text.set(f"Base carregada por {source_label}. Pesquise por CAS, DCB, texto ou código do material.")
        else:
            self._set_file_summary("Nenhuma planilha carregada.", "warning")
            self._set_diagnostics("")
            self.status_text.set(f"Nenhuma base foi carregada por {source_label}.")

        if missing_required or ignored or errors:
            messagebox.showwarning("Carga concluída com atenção", "\n".join(msg_parts) if msg_parts else "Nenhum arquivo carregado.")
        elif loaded_names:
            messagebox.showinfo("Carga concluída", "Planilhas carregadas.")

    def load_multiple_tables(self) -> None:
        """Abre seletor para o usuário escolher manualmente as planilhas SAP."""
        selected = filedialog.askopenfilenames(
            title="Selecione CL30N, MARA, MARC, MBEW e opcionalmente ZSD014/TEXTOS/DCB Anvisa/ZAUSPMAT/Relatório CH",
            filetypes=[
                ("Planilhas Excel", "*.xlsx *.xlsm *.xls"),
                ("CSV", "*.csv"),
                ("Todos os arquivos", "*.*"),
            ],
        )
        if not selected:
            return
        self._load_table_paths([Path(item) for item in selected], source_label="seleção manual", reset_tables=True, force_reload=False)

    def select_sharepoint_folder(self) -> None:
        """Salva a pasta sincronizada do SharePoint/OneDrive na configuração local."""
        initial = self.sharepoint_folder.get().strip()
        selected = filedialog.askdirectory(
            title="Selecione a pasta sincronizada do SharePoint/OneDrive com CL30N, MARA, MARC, MBEW, ZAUSPMAT e opcionais",
            initialdir=initial if initial and Path(initial).exists() else None,
        )
        if not selected:
            return
        self.sharepoint_folder.set(selected)
        self.sharepoint_folder_text.set(self._sharepoint_folder_label())
        self.app_config["sharepoint_folder"] = selected
        save_app_config(self.app_config)
        self.status_text.set("Pasta SharePoint/OneDrive configurada. Use o botão 🔄 para carregar ou ⚡ para recarregar sem cache.")

    def load_from_sharepoint_folder(self, force_reload: bool = False) -> None:
        """Carrega automaticamente as planilhas mais recentes da pasta configurada."""
        folder_text = self.sharepoint_folder.get().strip()
        if not folder_text:
            self.select_sharepoint_folder()
            folder_text = self.sharepoint_folder.get().strip()
            if not folder_text:
                return

        folder = Path(folder_text)
        if not folder.exists() or not folder.is_dir():
            erro = "A pasta configurada não foi encontrada. Verifique se o SharePoint/OneDrive está sincronizado nesta máquina ou configure a pasta novamente."
            self._set_file_summary("Erro: pasta SharePoint/OneDrive não encontrada.", "error")
            self._set_diagnostics(erro, "error")
            messagebox.showerror("Pasta não encontrada", erro)
            return

        paths, missing = find_latest_table_files(folder)
        if not paths:
            erro = (
                "Não encontrei arquivos CL30N, MARA, MARC ou MBEW nessa pasta.\n\n"
                "Use nomes iniciando com CL30N, MARA, MARC e MBEW, por exemplo: CL30N.xlsx, MARA.xlsx, MARC.xlsx e MBEW.xlsx. A planilha de textos pode iniciar com ZSD014 ou TEXTOS. A base DCB pode se chamar DCB ANVISA.xlsx ou DCB_ANVISA.xlsx. A ZAUSPMAT pode se chamar ZAUSPMAT.xlsx e complementa lacunas da CL30N. Relatórios CH podem ficar na subpasta RELATORIO."
            )
            self._set_file_summary("Erro: arquivos CL30N, MARA, MARC e MBEW não encontrados.", "error")
            self._set_diagnostics(erro, "error")
            messagebox.showwarning("Arquivos não encontrados", erro)
            return

        if missing:
            messagebox.showwarning(
                "Base incompleta",
                "A pasta foi lida, mas faltam estes arquivos obrigatórios:\n" + "\n".join(missing) +
                "\n\nO programa carregará o que encontrou, mas o resultado pode ficar incompleto."
            )

        source_label = "pasta SharePoint/OneDrive sem cache" if force_reload else "pasta SharePoint/OneDrive"
        self._load_table_paths(paths, source_label=source_label, reset_tables=True, force_reload=force_reload)

    def _refresh_load_audit_status(self) -> None:
        """Atualiza a linha discreta da barra de ferramentas com a origem da carga."""
        audit = getattr(self, "load_audit", {}) or {}
        if not audit:
            self.load_audit_status.set("Carga: nenhuma base carregada.")
            return
        modo = clean_display(audit.get("modo_carga", "")) or "SEM CARGA"
        data = clean_display(audit.get("data_carga", ""))
        cache_count = int(audit.get("cache_usado", 0) or 0)
        planilha_count = int(audit.get("planilhas_lidas", 0) or 0)
        tipos_count = len(audit.get("tipos_permitidos", []) or [])
        cache_txt = "não utilizado" if cache_count == 0 else f"{cache_count} arquivo(s)"
        self.load_audit_status.set(
            f"Carga: {modo} | {data} | Cache: {cache_txt} | Planilha: {planilha_count} arquivo(s) | Tipos: {tipos_count}"
        )

    def clear_table_cache(self) -> None:
        """Limpa somente o cache das planilhas processadas, sem apagar arquivos originais."""
        cache_dir = get_table_cache_dir()
        if not cache_dir.exists():
            messagebox.showinfo("Cache local", "Não há cache de planilhas para limpar.")
            self.status_text.set("Nenhum cache de planilhas encontrado.")
            return
        if not messagebox.askyesno(
            "Limpar cache local",
            "Deseja limpar o cache local das planilhas processadas?\n\n"
            "Isso não apaga as planilhas originais do SharePoint/OneDrive.\n"
            "Na próxima carga, o DataChem lerá os arquivos novamente."
        ):
            return
        try:
            shutil.rmtree(cache_dir)
            self.status_text.set("Cache local das planilhas limpo. Use 🔄 para carregar ou ⚡ para recarregar sem cache.")
            messagebox.showinfo("Cache local", "Cache local das planilhas foi limpo com sucesso.")
        except Exception as exc:
            messagebox.showerror("Erro ao limpar cache", f"Não foi possível limpar o cache local:\n{exc}")

    def open_load_audit_details(self) -> None:
        """Abre janela com rastreabilidade da última carga realizada."""
        audit = getattr(self, "load_audit", {}) or {}
        if not audit:
            messagebox.showinfo("Detalhes da carga", "Nenhuma carga foi realizada nesta sessão.")
            return

        dialog = tk.Toplevel(self)
        dialog.title("Detalhes da carga")
        dialog.geometry("980x560")
        dialog.minsize(820, 420)
        dialog.configure(bg=UI_BG)
        self._apply_window_icon(dialog)
        dialog.columnconfigure(0, weight=1)
        dialog.rowconfigure(1, weight=1)

        header = ttk.Frame(dialog)
        header.grid(row=0, column=0, sticky="ew", padx=12, pady=(12, 6))
        header.columnconfigure(0, weight=1)
        ttk.Label(header, text="Detalhes da carga", font=("Segoe UI", 12, "bold")).grid(row=0, column=0, sticky="w")
        ttk.Label(header, textvariable=self.load_audit_status, style="Muted.TLabel").grid(row=1, column=0, sticky="w", pady=(3, 0))

        text_frame = ttk.Frame(dialog)
        text_frame.grid(row=1, column=0, sticky="nsew", padx=12, pady=(0, 12))
        text_frame.columnconfigure(0, weight=1)
        text_frame.rowconfigure(0, weight=1)

        scroll_y = ttk.Scrollbar(text_frame, orient="vertical")
        scroll_y.grid(row=0, column=1, sticky="ns")
        scroll_x = ttk.Scrollbar(text_frame, orient="horizontal")
        scroll_x.grid(row=1, column=0, sticky="ew")
        text_widget = tk.Text(
            text_frame,
            wrap="none",
            yscrollcommand=scroll_y.set,
            xscrollcommand=scroll_x.set,
            font=("Consolas", 9),
            bg="#ffffff",
            fg=UI_TEXT,
            relief="solid",
            borderwidth=1,
        )
        text_widget.grid(row=0, column=0, sticky="nsew")
        scroll_y.configure(command=text_widget.yview)
        scroll_x.configure(command=text_widget.xview)

        lines: List[str] = []
        lines.append(f"Origem da carga : {clean_display(audit.get('source_label', ''))}")
        lines.append(f"Modo da carga   : {clean_display(audit.get('modo_carga', ''))}")
        lines.append(f"Data da carga   : {clean_display(audit.get('data_carga', ''))}")
        lines.append(f"Usou cache      : {clean_display(audit.get('cache_usado', 0))} arquivo(s)")
        lines.append(f"Lidos da planilha: {clean_display(audit.get('planilhas_lidas', 0))} arquivo(s)")
        tipos = audit.get("tipos_permitidos", []) or []
        lines.append(f"Tipos permitidos: {len(tipos)}")
        lines.append(", ".join(tipos))
        filtro_tipos = clean_display(audit.get("filtro_tipos", ""))
        if filtro_tipos:
            lines.append("")
            lines.append("Filtro de tipo de material:")
            lines.append(filtro_tipos)
        lines.append("")
        lines.append("Arquivos usados:")
        lines.append("Tabela        Origem        Linhas lidas  Após filtro  Modificado em       Arquivo")
        lines.append("-" * 120)
        for record in audit.get("arquivos", []) or []:
            tabela = clean_display(record.get("tabela", ""))[:12]
            origem = clean_display(record.get("origem", ""))[:12]
            lidas = clean_display(record.get("linhas_lidas", ""))
            apos = clean_display(record.get("linhas_apos_filtro", ""))
            modif = clean_display(record.get("modificado_em", ""))[:16]
            arquivo = clean_display(record.get("arquivo", ""))
            lines.append(f"{tabela:<12}  {origem:<12}  {lidas:>12}  {apos:>11}  {modif:<16}  {arquivo}")
        ignored = audit.get("ignorados", []) or []
        errors = audit.get("erros", []) or []
        if ignored:
            lines.append("")
            lines.append("Arquivos não identificados:")
            lines.extend([f"- {item}" for item in ignored])
        if errors:
            lines.append("")
            lines.append("Erros:")
            lines.extend([f"- {item}" for item in errors])
        lines.append("")
        lines.append("Observação: esta janela mostra a origem da última carga da sessão. Ela não altera dados e não apaga arquivos originais.")

        text_widget.insert("1.0", "\n".join(lines))
        text_widget.configure(state="disabled")

    def _refresh_file_summary(self) -> None:
        """Recalcula o status de carga das planilhas obrigatórias."""
        missing_required = [name for name in REQUIRED_TABLES if not self.tables[name].path]
        loaded_required = [name for name in REQUIRED_TABLES if self.tables[name].path]

        if not loaded_required:
            self._set_file_summary("Nenhuma planilha carregada.", "info")
        elif missing_required:
            self._set_file_summary("Planilhas carregadas com pendência. Faltam: " + ", ".join(missing_required) + ".", "error")
        else:
            self._set_file_summary("Planilhas carregadas.", "ok")

    def _refresh_detected_text(self) -> None:
        """Mantém diagnósticos técnicos fora da tela principal em uso normal."""
        # Mantém a tela principal limpa. Os detalhes técnicos de mapeamento de colunas
        # continuam disponíveis internamente, mas não são exibidos na interface.
        self._set_diagnostics("")

    def _format_search_summary(self, value: object) -> str:
        """Mostra busca em massa como 'primeiro termo +N critérios' para não poluir a tela."""
        terms = split_mass_search_terms(value)
        if not terms:
            return clean_display(value)
        if len(terms) == 1:
            return terms[0]
        return f"{terms[0]} +{len(terms) - 1} criterios"

    def _refresh_search_display(self) -> None:
        """Sincroniza o campo CAS/DCB com o resumo limpo da busca em massa."""
        terms = split_mass_search_terms(self.search_value.get())
        self.search_display_value.set(self._format_search_summary(self.search_value.get()))
        if self.search_entry_widget is not None:
            self.search_entry_widget.configure(state="readonly" if len(terms) > 1 else "normal")

    def _sync_manual_search_entry(self, event=None) -> None:
        """Copia digitação manual do campo resumido para o valor real da busca."""
        if event is not None and getattr(event, "keysym", "") in {
            "Left", "Right", "Up", "Down", "Tab", "Shift_L", "Shift_R",
            "Control_L", "Control_R", "Alt_L", "Alt_R", "Return", "Escape",
        }:
            return
        typed = self.search_display_value.get().strip()
        self.search_value.set(typed)
        if len(split_mass_search_terms(typed)) > 1:
            self._refresh_search_display()

    def _enforce_text_search_limit(self, *_args) -> None:
        """Limita a busca textual para evitar consultas pesadas ou textos colados por engano."""
        if self._truncating_text_search:
            return
        value = self.text_search_value.get()
        if len(value) <= TEXT_SEARCH_MAX_CHARS:
            return
        self._truncating_text_search = True
        self.text_search_value.set(value[:TEXT_SEARCH_MAX_CHARS])
        self._truncating_text_search = False

    def open_mass_search_dialog(self) -> None:
        """Janela de entrada múltipla para colar vários CAS/DCB com conforto."""
        dialog = tk.Toplevel(self)
        dialog.title("Selecao multipla CAS/DCB")
        dialog.geometry("650x470")
        dialog.minsize(560, 380)
        dialog.configure(bg=UI_BG)
        dialog.transient(self)
        dialog.grab_set()

        dialog.columnconfigure(0, weight=1)
        dialog.rowconfigure(1, weight=1)

        header = ttk.Frame(dialog)
        header.grid(row=0, column=0, sticky="ew", padx=12, pady=(12, 6))
        header.columnconfigure(0, weight=1)
        ttk.Label(header, text="Entrada multipla CAS/DCB", font=("Segoe UI", 11, "bold")).grid(row=0, column=0, sticky="w")
        ttk.Label(
            header,
            text="Digite um CAS/DCB por linha. Use Clipboard ou Shift+F12 para distribuir valores copiados.",
            style="Muted.TLabel",
        ).grid(row=1, column=0, sticky="w", pady=(3, 0))

        body = self._card(dialog, corner_radius=12, border=True)
        body.grid(row=1, column=0, sticky="nsew", padx=12, pady=6)
        body.columnconfigure(0, weight=1)
        body.rowconfigure(2, weight=1)

        tk.Label(body, text="Valores:", anchor="w", bg=UI_PANEL, fg=UI_TEXT, font=("Segoe UI", 9)).grid(row=0, column=0, sticky="w", padx=8, pady=(8, 0))
        header_grid = tk.Frame(body, bg=UI_PANEL)
        header_grid.grid(row=1, column=0, sticky="ew", padx=8, pady=(4, 0))
        header_grid.columnconfigure(0, weight=1)
        tk.Label(header_grid, text="CAS/DCB", anchor="w", bg=UI_PANEL_SOFT, fg=UI_TEXT, padx=8, pady=4, font=("Segoe UI", 9, "bold")).grid(row=0, column=0, sticky="ew")
        tk.Frame(header_grid, height=1, bg=UI_BORDER).grid(row=1, column=0, sticky="ew")

        grid_outer = tk.Frame(body, bg=UI_PANEL)
        grid_outer.grid(row=2, column=0, sticky="nsew", padx=8, pady=(0, 8))
        grid_outer.columnconfigure(0, weight=1)
        grid_outer.rowconfigure(0, weight=1)

        canvas = tk.Canvas(grid_outer, highlightthickness=0, bg=UI_PANEL)
        canvas.grid(row=0, column=0, sticky="nsew")
        y_scroll = ttk.Scrollbar(grid_outer, orient="vertical", command=canvas.yview)
        y_scroll.grid(row=0, column=1, sticky="ns")
        canvas.configure(yscrollcommand=y_scroll.set)

        entries_frame = tk.Frame(canvas, bg=UI_PANEL)
        canvas_window = canvas.create_window((0, 0), window=entries_frame, anchor="nw")

        entry_vars: List[tk.StringVar] = []
        entry_widgets: List[tk.Entry] = []
        selected_row = tk.IntVar(value=0)

        min_rows = 15

        def collect_raw_values() -> List[str]:
            return [var.get().strip() for var in entry_vars]

        def normalize_row_count(values: List[str]) -> List[str]:
            out = list(values)
            while len(out) < min_rows:
                out.append("")
            return out

        def update_canvas_region(_event=None) -> None:
            canvas.configure(scrollregion=canvas.bbox("all"))
            canvas.itemconfigure(canvas_window, width=canvas.winfo_width())

        def focus_row(row_index: int) -> None:
            if 0 <= row_index < len(entry_widgets):
                selected_row.set(row_index)
                entry_widgets[row_index].focus_set()
                entry_widgets[row_index].select_range(0, "end")

        def render_rows(values: Optional[List[str]] = None, focus_index: Optional[int] = None) -> None:
            if values is None:
                values = collect_raw_values()
            values = normalize_row_count(values)

            for child in entries_frame.winfo_children():
                child.destroy()
            entry_vars.clear()
            entry_widgets.clear()
            entries_frame.columnconfigure(0, weight=1)

            def on_return(row_index: int):
                def handler(_event=None):
                    next_row = row_index + 1
                    if next_row >= len(entry_widgets):
                        add_rows(1, focus_index=next_row)
                    else:
                        focus_row(next_row)
                    return "break"
                return handler

            def on_paste(row_index: int):
                def handler(_event=None):
                    try:
                        clipboard = dialog.clipboard_get()
                    except Exception:
                        return None
                    terms = split_mass_search_terms(clipboard)
                    if len(terms) <= 1:
                        return None
                    current = collect_raw_values()
                    while len(current) < row_index + len(terms):
                        current.append("")
                    for offset, term in enumerate(terms):
                        current[row_index + offset] = term
                    render_rows(current, focus_index=row_index)
                    return "break"
                return handler

            for idx, value in enumerate(values):
                row_bg = UI_PANEL if idx % 2 == 0 else UI_GRID_ALT
                row = tk.Frame(entries_frame, bg=row_bg)
                row.grid(row=idx, column=0, sticky="ew")
                row.columnconfigure(0, weight=1)

                var = tk.StringVar(value=value)
                entry = tk.Entry(
                    row,
                    textvariable=var,
                    relief="flat",
                    borderwidth=0,
                    highlightthickness=0,
                    font=("Segoe UI", 10),
                    bg=row_bg,
                )
                entry.grid(row=0, column=0, sticky="ew", padx=(8, 8), ipady=3)
                tk.Frame(row, height=1, bg=UI_GRID).grid(row=1, column=0, sticky="ew")
                entry.bind("<FocusIn>", lambda _event, i=idx: selected_row.set(i))
                entry.bind("<Return>", on_return(idx))
                entry.bind("<<Paste>>", on_paste(idx))
                entry.bind("<Shift-F12>", lambda _event: (paste_list_from_clipboard(), "break")[1])
                entry_vars.append(var)
                entry_widgets.append(entry)

            entries_frame.update_idletasks()
            update_canvas_region()
            if focus_index is not None:
                dialog.after(20, lambda: focus_row(min(focus_index, len(entry_widgets) - 1)))

        def add_rows(amount: int = 5, focus_index: Optional[int] = None) -> None:
            values = collect_raw_values()
            values.extend([""] * amount)
            render_rows(values, focus_index=focus_index if focus_index is not None else len(values) - amount)

        def remove_selected_row() -> None:
            values = collect_raw_values()
            idx = selected_row.get()
            if 0 <= idx < len(values):
                values.pop(idx)
            render_rows(values, focus_index=min(idx, max(0, len(values) - 1)))

        def paste_list_from_clipboard() -> None:
            try:
                clipboard = dialog.clipboard_get()
            except Exception:
                messagebox.showinfo("Colar lista", "Nao encontrei texto na area de transferencia.")
                return
            terms = split_mass_search_terms(clipboard)
            if not terms:
                messagebox.showinfo("Colar lista", "Nao encontrei CAS/DCB no texto copiado.")
                return
            values = collect_raw_values()
            first_blank = next((idx for idx, value in enumerate(values) if not value.strip()), len(values))
            while len(values) < first_blank + len(terms):
                values.append("")
            for offset, term in enumerate(terms):
                values[first_blank + offset] = term
            render_rows(values, focus_index=first_blank)

        def apply_terms(*, run_search: bool = False) -> None:
            terms = split_mass_search_terms("\n".join(collect_raw_values()))
            self.search_value.set("\n".join(terms))
            self._refresh_search_display()
            self.status_text.set(f"{len(terms)} criterio(s) CAS/DCB carregado(s) para busca.")
            dialog.destroy()
            if run_search:
                self.search()

        def clear_terms() -> None:
            render_rows([""] * min_rows, focus_index=0)

        dialog.bind("<Shift-F12>", lambda _event: (paste_list_from_clipboard(), "break")[1])
        dialog.bind("<Shift-Key-F12>", lambda _event: (paste_list_from_clipboard(), "break")[1])

        initial_terms = split_mass_search_terms(self.search_value.get())
        render_rows(initial_terms if initial_terms else [""], focus_index=0)
        canvas.bind("<Configure>", update_canvas_region)

        footer = ttk.Frame(dialog)
        footer.grid(row=2, column=0, sticky="ew", padx=12, pady=(6, 12))
        footer.columnconfigure(0, weight=1)
        self._button(footer, "+ Linhas", lambda: add_rows(5)).grid(row=0, column=1, padx=(0, 8))
        self._button(footer, "- Linha", remove_selected_row).grid(row=0, column=2, padx=(0, 8))
        self._button(footer, "Clipboard", paste_list_from_clipboard).grid(row=0, column=3, padx=(0, 8))
        self._button(footer, "Limpar", clear_terms).grid(row=0, column=4, padx=(0, 8))
        self._button(footer, "Cancelar", dialog.destroy).grid(row=0, column=5, padx=(0, 8))
        self._button(footer, "Aplicar", apply_terms).grid(row=0, column=6, padx=(0, 8))
        self._button(footer, "Buscar", lambda: apply_terms(run_search=True), primary=True).grid(row=0, column=7)

        dialog.wait_window()

    def _search_history_entries(self) -> List[Dict[str, Any]]:
        """Lê o histórico salvo localmente e ignora entradas antigas inválidas."""
        raw = self.app_config.get("search_history", [])
        if not isinstance(raw, list):
            return []
        entries: List[Dict[str, Any]] = []
        for item in raw:
            if isinstance(item, dict):
                query = clean_display(item.get("query", ""))
                text_query = clean_display(item.get("text_query", ""))
                if query or text_query:
                    entries.append(item)
        return entries[:SEARCH_HISTORY_LIMIT]

    def _format_history_entry(self, entry: Dict[str, Any]) -> str:
        """Formata uma busca antiga para aparecer clara na janela de histórico."""
        when = clean_display(entry.get("when", ""))
        query = clean_display(entry.get("query", ""))
        text_query = clean_display(entry.get("text_query", ""))
        search_type = clean_display(entry.get("search_type", "AUTO")) or "AUTO"
        result_count = clean_display(entry.get("result_count", ""))

        parts: List[str] = []
        if query:
            parts.append(self._format_search_summary(query))
        if text_query:
            parts.append(f"texto: {text_query}")
        label = " + ".join(parts) if parts else "busca"
        suffix = f" | {result_count} linha(s)" if result_count else ""
        return f"{when} | {search_type} | {label}{suffix}"

    def _save_search_history(self, query: str, text_query: str, result_count: int) -> None:
        """Salva a busca na máquina do usuário, sem compartilhar com outras pessoas."""
        query = clean_display(query)
        text_query = clean_display(text_query)
        if not query and not text_query:
            return

        entry = {
            "when": datetime.now().strftime("%d/%m/%Y %H:%M"),
            "query": query,
            "text_query": text_query,
            "search_type": clean_display(self.search_type.get()) or "AUTO",
            "evaluate_ncm": bool(self.evaluate_ncm.get()),
            "result_count": int(result_count),
        }
        dedupe_key = (
            entry["query"].casefold(),
            entry["text_query"].casefold(),
            entry["search_type"],
            entry["evaluate_ncm"],
        )
        entries = [
            item for item in self._search_history_entries()
            if (
                clean_display(item.get("query", "")).casefold(),
                clean_display(item.get("text_query", "")).casefold(),
                clean_display(item.get("search_type", "AUTO")) or "AUTO",
                bool(item.get("evaluate_ncm", False)),
            ) != dedupe_key
        ]
        self.app_config["search_history"] = [entry] + entries[: SEARCH_HISTORY_LIMIT - 1]
        save_app_config(self.app_config)

    def open_search_history(self) -> None:
        """Abre a janela de histórico local e permite repetir uma busca anterior."""
        entries = self._search_history_entries()
        dialog = tk.Toplevel(self)
        dialog.title("Histórico de buscas")
        dialog.geometry("720x390")
        dialog.minsize(580, 320)
        dialog.configure(bg=UI_BG)
        dialog.transient(self)
        self._apply_window_icon(dialog)

        dialog.columnconfigure(0, weight=1)
        dialog.rowconfigure(1, weight=1)

        header = ttk.Frame(dialog)
        header.grid(row=0, column=0, sticky="ew", padx=14, pady=(12, 6))
        ttk.Label(header, text="Histórico de buscas", font=("Segoe UI", 11, "bold")).grid(row=0, column=0, sticky="w")
        ttk.Label(
            header,
            text="Salvo somente nesta máquina e neste usuário.",
            style="Muted.TLabel",
        ).grid(row=1, column=0, sticky="w", pady=(2, 0))

        body = self._card(dialog, corner_radius=12, border=True)
        body.grid(row=1, column=0, sticky="nsew", padx=14, pady=(0, 8))
        body.columnconfigure(0, weight=1)
        body.rowconfigure(0, weight=1)

        listbox = tk.Listbox(
            body,
            relief="flat",
            borderwidth=0,
            activestyle="none",
            font=("Segoe UI", 10),
            bg=UI_PANEL,
            fg=UI_TEXT,
            selectbackground=UI_BLUE,
            selectforeground="#ffffff",
            highlightthickness=0,
        )
        scroll = ttk.Scrollbar(body, orient="vertical", command=listbox.yview)
        listbox.configure(yscrollcommand=scroll.set)
        listbox.grid(row=0, column=0, sticky="nsew", padx=(10, 0), pady=10)
        scroll.grid(row=0, column=1, sticky="ns", padx=(0, 10), pady=10)

        if entries:
            for entry in entries:
                listbox.insert("end", self._format_history_entry(entry))
            listbox.selection_set(0)
        else:
            listbox.insert("end", "Nenhuma busca salva ainda.")
            listbox.configure(state="disabled")

        footer = ttk.Frame(dialog)
        footer.grid(row=2, column=0, sticky="ew", padx=14, pady=(0, 12))
        footer.columnconfigure(0, weight=1)

        def selected_entry() -> Optional[Dict[str, Any]]:
            if not entries:
                return None
            selection = listbox.curselection()
            if not selection:
                return entries[0]
            idx = int(selection[0])
            return entries[idx] if 0 <= idx < len(entries) else None

        def apply_history(*, run_search: bool = False) -> None:
            entry = selected_entry()
            if entry is None:
                return
            self.search_type.set(clean_display(entry.get("search_type", "AUTO")) or "AUTO")
            self.evaluate_ncm.set(bool(entry.get("evaluate_ncm", False)))
            self.search_value.set(clean_display(entry.get("query", "")))
            self.text_search_value.set(clean_display(entry.get("text_query", ""))[:TEXT_SEARCH_MAX_CHARS])
            self._refresh_search_display()
            self._update_visible_columns(refresh=False)
            dialog.destroy()
            if run_search:
                self.search()

        def clear_history() -> None:
            if not entries:
                return
            if not messagebox.askyesno("Limpar histórico", "Deseja limpar o histórico salvo nesta máquina?"):
                return
            self.app_config["search_history"] = []
            save_app_config(self.app_config)
            dialog.destroy()
            self.status_text.set("Histórico de buscas limpo nesta máquina.")

        listbox.bind("<Double-1>", lambda _event: apply_history(run_search=True))
        self._button(footer, "Limpar histórico", clear_history).grid(row=0, column=1, padx=(0, 8))
        self._button(footer, "Aplicar", lambda: apply_history(run_search=False)).grid(row=0, column=2, padx=(0, 8))
        self._button(footer, "Buscar", lambda: apply_history(run_search=True), primary=True).grid(row=0, column=3, padx=(0, 8))
        self._button(footer, "Fechar", dialog.destroy).grid(row=0, column=4)

    def _get_cas_dcb_query(self) -> str:
        """Retorna o valor bruto da busca CAS/DCB, incluindo múltiplas linhas."""
        return self.search_value.get().strip()

    def _analysis_materials(self) -> set[str]:
        """Retorna materiais marcados para análise nesta máquina/usuário."""
        raw = self.app_config.get("analysis_materials", [])
        if not isinstance(raw, list):
            return set()
        return {clean_display(item) for item in raw if clean_display(item)}

    def _save_analysis_materials(self, materials: set[str]) -> None:
        """Salva localmente a lista de materiais marcados para acompanhamento."""
        self.app_config["analysis_materials"] = sorted(materials)
        save_app_config(self.app_config)

    def _apply_analysis_marks_to_dataframe(self, data: pd.DataFrame) -> pd.DataFrame:
        """Reflete a lista local de análise dentro do resultado atual."""
        if data is None or data.empty:
            return data
        out = data.copy()
        marked = self._analysis_materials()
        if "MARCADO_ANALISE" not in out.columns:
            out["MARCADO_ANALISE"] = ""
        out["MARCADO_ANALISE"] = out["CODIGO_MATERIAL"].map(lambda value: "SIM" if clean_display(value) in marked else "")
        return out

    def toggle_analysis_mark(self) -> None:
        """Marca ou desmarca os materiais selecionados para acompanhamento."""
        selected_rows = self._selected_detail_rows()
        if not selected_rows:
            messagebox.showinfo("Lista de análise", "Selecione um ou mais materiais para marcar.")
            return

        selected_codes = {
            clean_display(row.get("CODIGO_MATERIAL", ""))
            for row in selected_rows
            if clean_display(row.get("CODIGO_MATERIAL", ""))
        }
        if not selected_codes:
            return

        marked = self._analysis_materials()
        if selected_codes.issubset(marked):
            marked.difference_update(selected_codes)
            action = "removido(s) da"
        else:
            marked.update(selected_codes)
            action = "adicionado(s) à"

        self._save_analysis_materials(marked)
        self.result_df = self._apply_analysis_marks_to_dataframe(self.result_df)
        self.apply_filter(update_status=False)
        self.status_text.set(f"{len(selected_codes)} material(is) {action} lista de análise.")

    def toggle_analysis_code(self, codigo: str) -> None:
        """Marca/desmarca um material específico a partir da tela de detalhes."""
        codigo = clean_display(codigo)
        if not codigo:
            return
        marked = self._analysis_materials()
        if codigo in marked:
            marked.remove(codigo)
            action = "removido da"
        else:
            marked.add(codigo)
            action = "adicionado à"
        self._save_analysis_materials(marked)
        self.result_df = self._apply_analysis_marks_to_dataframe(self.result_df)
        self.apply_filter(update_status=False)
        self.status_text.set(f"Material {codigo} {action} lista de análise.")

    def search(self) -> None:
        """Executa a busca do usuário e atualiza tabela, painel, rodapé e histórico."""
        cl30n = self.tables["CL30N"].parsed
        if cl30n is None or cl30n.empty:
            messagebox.showinfo("CL30N obrigatória", "Anexe a CL30N primeiro, pois CAS, DCB, controlado e fiscalização vêm dela.")
            return

        query = self._get_cas_dcb_query()
        text_query = self.text_search_value.get().strip()
        if not query and not text_query:
            messagebox.showinfo("Informe a busca", "Digite um ou mais CAS/DCB, ou use a pesquisa por texto/código para consultar o material.")
            return

        result, stats = build_results(
            query=query,
            search_type=self.search_type.get(),
            cl30n=cl30n,
            mara=self.tables["MARA"].parsed,
            marc=self.tables["MARC"].parsed,
            mbew=self.tables["MBEW"].parsed,
            textos=self.tables["TEXTOS"].parsed,
            dcb_anvisa=self.tables["DCB_ANVISA"].parsed,
            relatorio_ch=self.tables["RELATORIO_CH"].parsed,
            zauspmat=self.tables["ZAUSPMAT"].parsed,
            text_query=text_query,
        )

        if self.evaluate_ncm.get() and not result.empty:
            self.status_text.set("Validando dados mínimos e avaliando NCM...")
            self.update_idletasks()
            result = apply_ncm_embedded_suggestions(result)
            if result["NCM_OBSERVACAO"].astype(str).str.contains("Erro NCM", case=False, na=False).any():
                self._set_diagnostics("Avaliação NCM selecionada, mas houve erro no avaliador interno. Na versão beta, a avaliação usa somente base NCM local/cache.", "error")
            else:
                self._set_diagnostics("")

        self.result_df = result
        self.result_df = self._apply_analysis_marks_to_dataframe(self.result_df)
        self.apply_filter(update_status=False)

        used_type = self.search_type.get()
        if used_type == "AUTO":
            used_type = "CAS/DCB"

        termos_busca = []
        query_terms = split_mass_search_terms(query)
        if query:
            if len(query_terms) > 1:
                termos_busca.append(f"{used_type} em massa ({len(query_terms)} termos)")
            else:
                termos_busca.append(f"{used_type}: {query_terms[0] if query_terms else query}")
        if text_query:
            text_label = "Texto/Código complementar" if query else "Texto/Código"
            termos_busca.append(f"{text_label}: {text_query}")
        termo_msg = " + ".join(termos_busca) if termos_busca else "busca"

        if result.empty:
            mass_empty_msg = ""
            if stats.get("termos_pesquisados", 0) > 1:
                mass_empty_msg = f" | CAS/DCB localizados: {stats.get('termos_cas_dcb_localizados', 0)}/{stats.get('termos_pesquisados', 0)}"
            self.status_text.set(f"Nenhum material localizado por {termo_msg}{mass_empty_msg}")
            self._save_search_history(query, text_query, len(result))
            return

        materiais = result["CODIGO_MATERIAL"].replace("", pd.NA).dropna().nunique()
        centros = result["CENTRO"].replace("", pd.NA).dropna().nunique()
        base_msg = f"{len(result):,} linha(s) | {materiais:,} material(is) | {centros:,} centro(s) por {termo_msg}".replace(",", ".")

        complemento = (
            f" | Na CL30N: {stats['materiais_cl30n']} material(is); "
            f"com MARA: {stats['materiais_com_mara']}; "
            f"com MARC: {stats['materiais_com_marc']}; "
            f"com MBEW: {stats['materiais_com_mbew']}"
        )
        if stats.get("termos_pesquisados", 0) > 1:
            complemento += f" | CAS/DCB localizados: {stats.get('termos_cas_dcb_localizados', 0)}/{stats.get('termos_pesquisados', 0)}"
        if stats.get("base_relatorio_ch", 0):
            complemento += f" | Relatório CH: {stats.get('materiais_com_relatorio_ch', 0)} material(is)"
        ncm_msg = " | Dados mínimos/NCM avaliados" if self.evaluate_ncm.get() and not result.empty else ""
        cruzamento_msg = ""
        text_search_used = bool(text_query)
        if text_search_used and stats["materiais_cl30n"] > 0 and stats["materiais_com_mbew"] == 0 and self.tables["MBEW"].path:
            cruzamento_msg = " | Obs.: sem correspondência na MBEW para esses materiais; Utilização/Origem podem ficar em branco."
        ncm_divergente_msg = ""
        if {"CODIGO_MATERIAL", "NCM_DIVERGENTE"}.issubset(result.columns):
            ncm_alert_rows = result[result["NCM_DIVERGENTE"].fillna("").astype(str).str.strip().ne("")]
            if not ncm_alert_rows.empty:
                divergent_count = ncm_alert_rows["CODIGO_MATERIAL"].replace("", pd.NA).dropna().nunique()
                if divergent_count:
                    ncm_divergente_msg = f" | Atenção: {divergent_count} material(is) com alerta de NCM divergente."
        self.status_text.set(base_msg + complemento + ncm_msg + cruzamento_msg + ncm_divergente_msg)
        self._save_search_history(query, text_query, len(result))

        if not text_search_used and stats["materiais_cl30n"] > 0 and stats["materiais_com_marc"] == 0 and self.tables["MARC"].path:
            messagebox.showwarning(
                "Sem cruzamento com MARC",
                "A busca encontrou materiais na CL30N, mas nenhum desses materiais apareceu na MARC anexada.\n\n"
                "Por isso Centro/NCM podem ficar em branco. Verifique se a MARC foi exportada com todos os materiais da CL30N pesquisada."
            )
        elif not text_search_used and stats["materiais_cl30n"] > 0 and stats["materiais_com_mbew"] == 0 and self.tables["MBEW"].path:
            messagebox.showwarning(
                "Sem cruzamento com MBEW",
                "A busca encontrou materiais na CL30N, mas nenhum desses materiais apareceu na MBEW anexada.\n\n"
                "Por isso Utilização/Origem podem ficar em branco. Verifique se a MBEW foi exportada com todos os materiais da CL30N pesquisada."
            )

    def clear_results(self, reset_search: bool = True) -> None:
        """Limpa tabela e, quando solicitado, limpa também os campos de busca."""
        if reset_search:
            self.search_value.set("")
            self.search_display_value.set("")
            if self.search_entry_widget is not None:
                self.search_entry_widget.configure(state="normal")
            self.text_search_value.set("")
        self.result_df = pd.DataFrame(columns=RESULT_COLUMNS)
        self.filtered_df = pd.DataFrame(columns=RESULT_COLUMNS)
        self._populate_table(self.filtered_df)
        if reset_search:
            self.status_text.set("Resultado limpo. Faça uma nova busca por CAS/DCB em massa ou texto/código.")

    def _export_label(self, col: str) -> str:
        """Traduz nome técnico da coluna para o cabeçalho amigável do Excel/CSV."""
        return self.headings.get(col, col)

    def _ordered_export_columns(self, data: pd.DataFrame) -> List[str]:
        """Define ordem de exportação pensando em leitura no Excel."""
        ordered = list(self.visible_columns)

        def insert_after(anchor: str, col: str) -> None:
            if col not in data.columns or col in ordered:
                return
            try:
                pos = ordered.index(anchor)
                ordered.insert(pos + 1, col)
            except ValueError:
                ordered.append(col)

        insert_after("CENTRO", "CENTROS_DO_ITEM")
        insert_after("NCM", "NCMS_DO_ITEM")
        insert_after("NCM_DIVERGENTE", "SUBSTANCIA_DIVERGENTE")
        insert_after("SUBSTANCIA_DIVERGENTE", "SUBSTANCIA_DIVERGENTE_REGRA")
        insert_after("SUBSTANCIA_DIVERGENTE_REGRA", "SUBSTANCIA_DIVERGENTE_CHAVE")
        insert_after("SUBSTANCIA_DIVERGENTE_CHAVE", "SUBSTANCIA_DIVERGENTE_NCMS")
        insert_after("SUBSTANCIA_DIVERGENTE_NCMS", "SUBSTANCIA_DIVERGENTE_CONTROLADOS")
        insert_after("SOLICITACAO_PADRONIZACAO", "RELATORIO_CH_SOLICITACAO")
        insert_after("RELATORIO_CH_SOLICITACAO", "RELATORIO_CH_CENTRO")
        insert_after("RELATORIO_CH_CENTRO", "RELATORIO_CH_OBSERVACAO_CENTRO")
        insert_after("RELATORIO_CH_OBSERVACAO_CENTRO", "RELATORIO_CH_POS_CADASTRO")
        insert_after("RELATORIO_CH_POS_CADASTRO", "RELATORIO_CH_POS_CADASTRO_SOLICITACAO")
        insert_after("RELATORIO_CH_POS_CADASTRO_SOLICITACAO", "RELATORIO_CH_POS_CADASTRO_DATA")
        insert_after("RELATORIO_CH_POS_CADASTRO_DATA", "RELATORIO_CH_POS_CADASTRO_WORKFLOW")
        insert_after("RELATORIO_CH_POS_CADASTRO_WORKFLOW", "RELATORIO_CH_POS_CADASTRO_OBSERVACAO")
        insert_after("RELATORIO_CH_POS_CADASTRO_OBSERVACAO", "RELATORIO_CH_QTD_ENCERRADAS")
        insert_after("RELATORIO_CH_QTD_ENCERRADAS", "RELATORIO_CH_ULTIMA_ENCERRADA")

        detail_cols = [
            "ALERTAS_CADASTRO",
            "PROXIMA_ACAO",
            "SUBSTANCIA_DIVERGENTE",
            "SUBSTANCIA_DIVERGENTE_REGRA",
            "SUBSTANCIA_DIVERGENTE_CHAVE",
            "SUBSTANCIA_DIVERGENTE_NCMS",
            "SUBSTANCIA_DIVERGENTE_CONTROLADOS",
            "NOME_FABRICANTE",
            "PUREZA",
            "APRESENTACAO",
            "CONCENTRACAO_TEXTO",
            "INGREDIENTES",
            "TIPO_REGISTRO",
            "ESTRUTURA_MOLECULAR",
            "CLASSE_CL30N",
            "DATA_CADASTRO_SAP",
            "TEXTO_GERAL",
            "TEXTO_QM",
            "TEXTO_SD",
            "TEXTO_PEDIDO_COMPRAS",
            "ORIGEM_CENTRO",
            "MTUSE",
            "MTORG",
            "MATCH_POR",
            "ZAUSPMAT_COMPLEMENTO",
            "ZAUSPMAT_GGREM",
            "ZAUSPMAT_NOME_GENERICO",
            "ZAUSPMAT_ESTADO_FISICO",
            "ZAUSPMAT_FORMA_FARMACEUTICA",
            "ZAUSPMAT_LIMS",
            "ZAUSPMAT_PROPAGADO",
            "ZAUSPMAT_UDATE",
            "ZAUSPMAT_UTIME",
            "ZAUSPMAT_ERNAM",
            "ZAUSPMAT_AENAM",
            "ZAUSPMAT_ATWRT_OLD",
            "RELATORIO_CH_DATA_CRIACAO",
            "RELATORIO_CH_STATUS",
            "RELATORIO_CH_WORKFLOW",
            "RELATORIO_CH_QTD_ENCERRADAS",
            "RELATORIO_CH_ULTIMA_ENCERRADA",
            "RELATORIO_CH_POS_CADASTRO_SOLICITACAO",
            "RELATORIO_CH_POS_CADASTRO_DATA",
            "RELATORIO_CH_POS_CADASTRO_WORKFLOW",
            "RELATORIO_CH_POS_CADASTRO_OBSERVACAO",
            "RELATORIO_CH_RESPONSAVEL",
            "RELATORIO_CH_ARQUIVO",
            "RELATORIO_CH_CENTRO_ORIGINAL",
            "RELATORIO_CH_NCM",
            "RELATORIO_CH_TIPO_MATERIAL",
            "RELATORIO_CH_DESCRICAO",
            "RELATORIO_CH_DADOS_COMPLEMENTARES",
            "RELATORIO_CH_CARACTERISTICAS",
            "RELATORIO_CH_MATERIAL_CONTROLADO",
            "RELATORIO_CH_CLASSIFICADO_POR",
            "RELATORIO_CH_GRUPO_MERCADORIAS",
            "RELATORIO_CH_UNIDADE_PEDIDO",
            "RELATORIO_CH_UNIDADE_BASICA",
            "RELATORIO_CH_UTILIZACAO",
            "RELATORIO_CH_ORIGEM_MATERIAL",
            "RELATORIO_CH_CONDICAO_ARMAZENAMENTO",
            "RELATORIO_CH_DESCRICAO_COMPLETA",
            "RELATORIO_CH_PRINCIPIO_ATIVO",
            "RELATORIO_CH_PORTARIA_344",
            "RELATORIO_CH_OBSERVACOES",
            "RELATORIO_CH_FAMILIA",
            "RELATORIO_CH_GRUPO",
            "RELATORIO_CH_SUBGRUPO",
        ]
        ncm_cols = [col for col in NCM_EVALUATION_COLUMNS if col in data.columns]
        ordered += detail_cols + ncm_cols
        hidden_export_cols = {
            "TEXTO_CONSOLIDADO",
            "DETALHE_COMPLETO",
            "ALERTA_NCM",
            "DATA_CADASTRO_SAP_SORT",
            "NCM_DIVERGENTE_DETALHE",
            "SUBSTANCIA_DIVERGENTE_DETALHE",
            "SUBSTANCIA_DIVERGENTE_MATERIAIS",
            "SUBSTANCIA_DIVERGENTE_CENTROS",
        }
        ordered += [col for col in RESULT_COLUMNS if col not in ordered and col in data.columns and col not in hidden_export_cols]
        return [col for col in dict.fromkeys(ordered) if col in data.columns and col not in hidden_export_cols]

    def _build_export_dataframe(self, data: pd.DataFrame) -> pd.DataFrame:
        """Monta exportação completa com campos analíticos, sem colunas narrativas gigantes."""
        if data is None or data.empty:
            return pd.DataFrame()
        data = data.copy()
        data = apply_concentration_hints(data)
        data = apply_ncm_divergence_flags(data)
        data = apply_substance_consistency_flags(data)
        data = apply_registration_quality_flags(data)
        centers_by_material: Dict[str, str] = {}
        ncms_by_material: Dict[str, str] = {}
        alert_by_material: Dict[str, str] = {}
        if {"CODIGO_MATERIAL", "CENTRO"}.issubset(data.columns):
            for codigo, group in data.groupby("CODIGO_MATERIAL", dropna=False):
                codigo_text = clean_display(codigo)
                if not codigo_text:
                    continue
                centers = [
                    clean_display(value)
                    for value in group["CENTRO"].dropna().tolist()
                    if clean_display(value)
                ]
                centers_by_material[codigo_text] = " | ".join(dict.fromkeys(centers))
                if "NCM" in group.columns:
                    ncms = [
                        clean_display(value)
                        for value in group["NCM"].dropna().tolist()
                        if clean_display(value)
                    ]
                    unique_ncms = list(dict.fromkeys(ncms))
                    ncms_by_material[codigo_text] = " | ".join(unique_ncms)
                    if len(unique_ncms) > 1:
                        alert_by_material[codigo_text] = "NCM diferente entre centros: " + " | ".join(unique_ncms)
            data["CENTROS_DO_ITEM"] = data["CODIGO_MATERIAL"].map(lambda value: centers_by_material.get(clean_display(value), ""))
            data["NCMS_DO_ITEM"] = data["CODIGO_MATERIAL"].map(lambda value: ncms_by_material.get(clean_display(value), ""))
            data["ALERTA_NCM"] = data["CODIGO_MATERIAL"].map(lambda value: alert_by_material.get(clean_display(value), ""))
        export_cols = self._ordered_export_columns(data)
        out = data[export_cols].copy()
        return out.rename(columns={col: self._export_label(col) for col in export_cols})

    def _build_export_detail_text(
        self,
        row: pd.Series,
        centers_by_material: Dict[str, str],
        alert_by_material: Dict[str, str],
    ) -> str:
        """Gera o texto 'Detalhe Completo' usado na exportação."""
        codigo = clean_display(row.get("CODIGO_MATERIAL", ""))
        values = dict(row)
        if codigo:
            if centers_by_material.get(codigo):
                values["CENTRO"] = centers_by_material[codigo]
            if alert_by_material.get(codigo):
                values["ALERTA_NCM"] = alert_by_material[codigo]

        detail_order = [
            "CODIGO_MATERIAL",
            "NOME_MATERIAL",
            "QUALIDADE_CADASTRO",
            "MARCADO_ANALISE",
            "ALERTAS_CADASTRO",
            "PROXIMA_ACAO",
            "TIPO_MATERIAL",
            "CAS",
            "DCB",
            "UNIDADE_MEDIDA",
            "STATUS_MATERIAL",
            "FISCALIZACAO",
            "LISTA_CONTROLE_PORTARIA",
            "CONTROLADO",
            "CENTRO",
            "NCM",
            "NCM_DIVERGENTE",
            "SUBSTANCIA_DIVERGENTE",
            "SUBSTANCIA_DIVERGENTE_REGRA",
            "SUBSTANCIA_DIVERGENTE_CHAVE",
            "SUBSTANCIA_DIVERGENTE_NCMS",
            "SUBSTANCIA_DIVERGENTE_CONTROLADOS",
            "SUBSTANCIA_DIVERGENTE_MATERIAIS",
            "SUBSTANCIA_DIVERGENTE_CENTROS",
            "SOLICITACAO_PADRONIZACAO",
            "RELATORIO_CH_SOLICITACAO",
            "RELATORIO_CH_CENTRO",
            "RELATORIO_CH_OBSERVACAO_CENTRO",
            "RELATORIO_CH_DATA_CRIACAO",
            "RELATORIO_CH_STATUS",
            "RELATORIO_CH_WORKFLOW",
            "RELATORIO_CH_RESPONSAVEL",
            "RELATORIO_CH_ARQUIVO",
            "RELATORIO_CH_CENTRO_ORIGINAL",
            "RELATORIO_CH_NCM",
            "RELATORIO_CH_TIPO_MATERIAL",
            "RELATORIO_CH_DESCRICAO",
            "RELATORIO_CH_DADOS_COMPLEMENTARES",
            "RELATORIO_CH_CARACTERISTICAS",
            "RELATORIO_CH_MATERIAL_CONTROLADO",
            "RELATORIO_CH_CLASSIFICADO_POR",
            "RELATORIO_CH_GRUPO_MERCADORIAS",
            "RELATORIO_CH_UNIDADE_PEDIDO",
            "RELATORIO_CH_UNIDADE_BASICA",
            "RELATORIO_CH_UTILIZACAO",
            "RELATORIO_CH_ORIGEM_MATERIAL",
            "RELATORIO_CH_CONDICAO_ARMAZENAMENTO",
            "RELATORIO_CH_DESCRICAO_COMPLETA",
            "RELATORIO_CH_PRINCIPIO_ATIVO",
            "RELATORIO_CH_PORTARIA_344",
            "RELATORIO_CH_OBSERVACOES",
            "RELATORIO_CH_FAMILIA",
            "RELATORIO_CH_GRUPO",
            "RELATORIO_CH_SUBGRUPO",
            "NOME_FABRICANTE",
            "PUREZA",
            "APRESENTACAO",
            "CONCENTRACAO_TEXTO",
            "INGREDIENTES",
            "TIPO_REGISTRO",
            "ESTRUTURA_MOLECULAR",
            "CLASSE_CL30N",
            "TEXTO_GERAL",
            "TEXTO_QM",
            "TEXTO_SD",
            "TEXTO_PEDIDO_COMPRAS",
            "ORIGEM_CENTRO",
            "MTUSE",
            "MTORG",
            "MATCH_POR",
            "ZAUSPMAT_COMPLEMENTO",
            "ZAUSPMAT_GGREM",
            "ZAUSPMAT_NOME_GENERICO",
            "ZAUSPMAT_ESTADO_FISICO",
            "ZAUSPMAT_FORMA_FARMACEUTICA",
            "ZAUSPMAT_LIMS",
            "ZAUSPMAT_PROPAGADO",
            "ZAUSPMAT_UDATE",
            "ZAUSPMAT_UTIME",
            "ZAUSPMAT_ERNAM",
            "ZAUSPMAT_AENAM",
            "ZAUSPMAT_ATWRT_OLD",
        ] + [col for col in NCM_EVALUATION_COLUMNS if col in row.index]

        lines: List[str] = []
        for col in dict.fromkeys(detail_order):
            text = clean_display(values.get(col, ""))
            if not text:
                continue
            label = self._export_label(col)
            lines.append(f"{label}: {text}")
        return "\n\n".join(lines)

    def _build_material_summary_dataframe(self, data: pd.DataFrame) -> pd.DataFrame:
        """Cria uma aba resumida por material, útil para análise sem repetição por centro."""
        if data is None or data.empty or "CODIGO_MATERIAL" not in data.columns:
            return pd.DataFrame()

        rows: List[Dict[str, str]] = []
        for codigo, group in data.groupby("CODIGO_MATERIAL", dropna=False):
            codigo_text = clean_display(codigo)
            if not codigo_text:
                continue

            def first_value(col: str) -> str:
                if col not in group.columns:
                    return ""
                for value in group[col].tolist():
                    cleaned = clean_display(value)
                    if cleaned:
                        return cleaned
                return ""

            def unique_values(col: str) -> List[str]:
                if col not in group.columns:
                    return []
                values: List[str] = []
                seen: set[str] = set()
                for value in group[col].tolist():
                    cleaned = clean_display(value)
                    if cleaned and cleaned not in seen:
                        seen.add(cleaned)
                        values.append(cleaned)
                return values

            centros = unique_values("CENTRO")
            ncms = unique_values("NCM")
            row: Dict[str, str] = {
                "Código Material": codigo_text,
                "Descrição": first_value("NOME_MATERIAL"),
                "Risco": first_value("QUALIDADE_CADASTRO"),
                "Lista análise": first_value("MARCADO_ANALISE"),
                "Alertas Cadastro": join_unique_values(unique_values("ALERTAS_CADASTRO")),
                "Próxima ação": first_value("PROXIMA_ACAO"),
                "Tipo de material": first_value("TIPO_MATERIAL"),
                "CAS": join_unique_values(unique_values("CAS")),
                "DCB": join_unique_values(unique_values("DCB")),
                "Status DCB Anvisa": first_value("DCB_STATUS_ANVISA"),
                "Alerta DCB Anvisa": join_unique_values(unique_values("DCB_ALERTA_ANVISA")),
                "DCB Anvisa": first_value("DCB_SUGESTAO_ANVISA"),
                "CAS Anvisa": first_value("DCB_CAS_ANVISA"),
                "Classificação Anvisa": first_value("DCB_CLASSIFICACAO_ANVISA"),
                "Unidade de medida": first_value("UNIDADE_MEDIDA"),
                "Status": first_value("STATUS_MATERIAL"),
                "Tipo de fiscalização": join_unique_values(unique_values("FISCALIZACAO")),
                "Lista Controle/Portaria": join_unique_values(unique_values("LISTA_CONTROLE_PORTARIA")),
                "Controlado": first_value("CONTROLADO"),
                "Centro": " | ".join(centros),
                "NCM": ncms[0] if len(ncms) == 1 else " | ".join(ncms),
                "NCM Divergente": first_value("NCM_DIVERGENTE") or ("ATENÇÃO" if len(ncms) > 1 else ""),
                "CAS/DCB Divergente": first_value("SUBSTANCIA_DIVERGENTE"),
                "Regra CAS/DCB": join_unique_values(unique_values("SUBSTANCIA_DIVERGENTE_REGRA")),
                "Chave CAS/DCB": join_unique_values(unique_values("SUBSTANCIA_DIVERGENTE_CHAVE")),
                "NCMs encontrados CAS/DCB": join_unique_values(unique_values("SUBSTANCIA_DIVERGENTE_NCMS")),
                "Controlado encontrado CAS/DCB": join_unique_values(unique_values("SUBSTANCIA_DIVERGENTE_CONTROLADOS")),
                "Solicitação CH": join_unique_values(unique_values("RELATORIO_CH_SOLICITACAO")),
                "Centro CH": join_unique_values(unique_values("RELATORIO_CH_CENTRO")),
                "Obs. CH": join_unique_values(unique_values("RELATORIO_CH_OBSERVACAO_CENTRO")),
                "Status CH": join_unique_values(unique_values("RELATORIO_CH_STATUS")),
                "Data criação CH": first_value("RELATORIO_CH_DATA_CRIACAO"),
                "Data cadastro SAP": first_value("DATA_CADASTRO_SAP"),
                "CH pós-cadastro": first_value("RELATORIO_CH_POS_CADASTRO"),
                "Solicitação CH pós-cadastro": first_value("RELATORIO_CH_POS_CADASTRO_SOLICITACAO"),
                "Data CH pós-cadastro": first_value("RELATORIO_CH_POS_CADASTRO_DATA"),
                "Workflow CH pós-cadastro": first_value("RELATORIO_CH_POS_CADASTRO_WORKFLOW"),
                "Obs. CH pós-cadastro": join_unique_values(unique_values("RELATORIO_CH_POS_CADASTRO_OBSERVACAO")),
                "Qtd CH encerradas": first_value("RELATORIO_CH_QTD_ENCERRADAS"),
                "Última CH encerrada": first_value("RELATORIO_CH_ULTIMA_ENCERRADA"),
                "Origem Centro": join_unique_values(unique_values("ORIGEM_CENTRO")),
                "Texto Geral": join_unique_values(unique_values("TEXTO_GERAL")),
                "Texto QM": join_unique_values(unique_values("TEXTO_QM")),
                "Texto SD": join_unique_values(unique_values("TEXTO_SD")),
                "Texto Pedido Compras": join_unique_values(unique_values("TEXTO_PEDIDO_COMPRAS")),
                "Apresentação": join_unique_values(unique_values("APRESENTACAO")),
                "Concentração/teor": join_unique_values(unique_values("CONCENTRACAO_TEXTO")),
                "Match": join_unique_values(unique_values("MATCH_POR")),
            }
            for col in NCM_EVALUATION_COLUMNS:
                if col in group.columns:
                    row[self._export_label(col)] = first_value(col)
            rows.append(row)

        return pd.DataFrame(rows)

    def _build_substance_divergence_dataframe(self, data: pd.DataFrame) -> pd.DataFrame:
        """Cria uma aba analitica para CAS/DCB divergente, sem texto gigante em uma celula.

        A coluna curta "CAS/DCB divergente" continua dizendo apenas ATENCAO no
        resultado principal. Quando o analista precisar entender o motivo, esta
        aba mostra uma linha por material/centro envolvido, com regra, chave,
        NCM e controlado separados para filtro, PROCV/XLOOKUP e tabela dinamica.
        """
        if data is None or data.empty:
            return pd.DataFrame()

        prepared = data.copy()
        prepared = apply_substance_consistency_flags(prepared)
        prepared = apply_registration_quality_flags(prepared)
        if "SUBSTANCIA_DIVERGENTE" not in prepared.columns:
            return pd.DataFrame()

        mask = prepared["SUBSTANCIA_DIVERGENTE"].fillna("").astype(str).str.strip().ne("")
        subset = prepared.loc[mask].copy()
        if subset.empty:
            return pd.DataFrame()

        columns = [
            "SUBSTANCIA_DIVERGENTE_REGRA",
            "SUBSTANCIA_DIVERGENTE_CHAVE",
            "CODIGO_MATERIAL",
            "NOME_MATERIAL",
            "CAS",
            "DCB",
            "CENTRO",
            "NCM",
            "CONTROLADO",
            "SUBSTANCIA_DIVERGENTE_NCMS",
            "SUBSTANCIA_DIVERGENTE_CONTROLADOS",
            "QUALIDADE_CADASTRO",
            "PROXIMA_ACAO",
        ]
        export_cols = [col for col in columns if col in subset.columns]
        if not export_cols:
            return pd.DataFrame()

        out = subset[export_cols].copy()
        for col in out.columns:
            out[col] = out[col].map(clean_display)
        sort_cols = [
            col
            for col in [
                "SUBSTANCIA_DIVERGENTE_REGRA",
                "SUBSTANCIA_DIVERGENTE_CHAVE",
                "CODIGO_MATERIAL",
                "CENTRO",
                "NCM",
            ]
            if col in out.columns
        ]
        if sort_cols:
            out = out.sort_values(sort_cols, kind="mergesort")
        out = out.drop_duplicates().reset_index(drop=True)
        return out.rename(columns={col: self._export_label(col) for col in out.columns})

    def _build_ncm_divergence_dataframe(self, data: pd.DataFrame) -> pd.DataFrame:
        """Cria uma aba enxuta para NCM diferente entre centros do mesmo material.

        Em vez de escrever "Centros/NCM: ..." em uma celula longa, cada centro
        fica em sua propria linha. Isso deixa claro qual item e qual planta estao
        com NCM diferente, sem obrigar o analista a quebrar texto manualmente.
        """
        if data is None or data.empty or "CODIGO_MATERIAL" not in data.columns:
            return pd.DataFrame()

        prepared = apply_ncm_divergence_flags(data.copy())
        rows: List[Dict[str, str]] = []
        for codigo, group in prepared.groupby("CODIGO_MATERIAL", dropna=False):
            codigo_text = clean_display(codigo)
            if not codigo_text:
                continue
            ncms = [
                clean_display(value)
                for value in group.get("NCM", pd.Series(dtype=object)).dropna().tolist()
                if clean_display(value)
            ]
            unique_ncms = list(dict.fromkeys(ncms))
            has_alert = len(unique_ncms) > 1 or (
                "NCM_DIVERGENTE" in group.columns
                and group["NCM_DIVERGENTE"].fillna("").astype(str).str.strip().ne("").any()
            )
            if not has_alert:
                continue

            centers = [
                clean_display(value)
                for value in group.get("CENTRO", pd.Series(dtype=object)).dropna().tolist()
                if clean_display(value)
            ]
            centers_text = " | ".join(dict.fromkeys(centers))
            ncms_text = " | ".join(unique_ncms)
            for _, row in group.iterrows():
                rows.append({
                    "CODIGO_MATERIAL": codigo_text,
                    "NOME_MATERIAL": clean_display(row.get("NOME_MATERIAL", "")),
                    "CENTRO": clean_display(row.get("CENTRO", "")),
                    "NCM": clean_display(row.get("NCM", "")),
                    "NCM_DIVERGENTE": clean_display(row.get("NCM_DIVERGENTE", "")) or "ATENÇÃO",
                    "CENTROS_DO_ITEM": centers_text,
                    "NCMS_DO_ITEM": ncms_text,
                    "TIPO_MATERIAL": clean_display(row.get("TIPO_MATERIAL", "")),
                    "CONTROLADO": clean_display(row.get("CONTROLADO", "")),
                    "ORIGEM": clean_display(row.get("ORIGEM", "")),
                })

        if not rows:
            return pd.DataFrame()
        out = pd.DataFrame(rows).drop_duplicates().reset_index(drop=True)
        sort_cols = [col for col in ["CODIGO_MATERIAL", "CENTRO", "NCM"] if col in out.columns]
        if sort_cols:
            out = out.sort_values(sort_cols, kind="mergesort").reset_index(drop=True)
        return out.rename(columns={col: self._export_label(col) for col in out.columns})

    def _build_relatorio_ch_history_dataframe(self, data: pd.DataFrame) -> pd.DataFrame:
        """Monta uma aba com todas as solicitações CH encerradas dos materiais exportados.

        A tela principal mostra só uma solicitação CH principal para não repetir
        informação em cada centro. Esta aba é o histórico auditável: uma linha
        por solicitação encerrada, deixando claro quando houve algo depois da
        criação SAP do material.
        """
        if data is None or data.empty or "CODIGO_MATERIAL" not in data.columns:
            return pd.DataFrame()

        table_state = self.tables.get("RELATORIO_CH") if hasattr(self, "tables") else None
        report = getattr(table_state, "parsed", None)
        if report is None or report.empty or "MATNR_KEY" not in report.columns:
            return pd.DataFrame()

        material_keys = {
            strip_material_key(value)
            for value in data["CODIGO_MATERIAL"].dropna().tolist()
            if strip_material_key(value)
        }
        if not material_keys:
            return pd.DataFrame()

        sap_context: Dict[str, Dict[str, str]] = {}
        for codigo, group in data.groupby("CODIGO_MATERIAL", dropna=False):
            codigo_key = strip_material_key(codigo)
            if not codigo_key:
                continue

            def first_value(col: str) -> str:
                if col not in group.columns:
                    return ""
                for value in group[col].tolist():
                    cleaned = clean_display(value)
                    if cleaned:
                        return cleaned
                return ""

            def unique_join(col: str) -> str:
                if col not in group.columns:
                    return ""
                values = [clean_display(value) for value in group[col].tolist() if clean_display(value)]
                return " | ".join(dict.fromkeys(values))

            sap_context[codigo_key] = {
                "descricao": first_value("NOME_MATERIAL"),
                "centros": unique_join("CENTRO"),
                "data_cadastro": first_value("DATA_CADASTRO_SAP"),
                "data_cadastro_sort": first_value("DATA_CADASTRO_SAP_SORT"),
                "ncm": unique_join("NCM"),
            }

        subset = report.copy()
        subset["MATNR_KEY"] = subset["MATNR_KEY"].map(strip_material_key)
        subset = subset[subset["MATNR_KEY"].isin(material_keys)].copy()
        if subset.empty:
            return pd.DataFrame()
        if "RELATORIO_CH_STATUS" not in subset.columns:
            subset["RELATORIO_CH_STATUS"] = ""
        subset = subset[subset["RELATORIO_CH_STATUS"].map(is_ch_closed_status)].copy()
        if subset.empty:
            return pd.DataFrame()

        sort_cols = [col for col in ["MATNR_KEY", "RELATORIO_CH_DATA_SORT", "RELATORIO_CH_SOLICITACAO_SORT"] if col in subset.columns]
        if sort_cols:
            subset = subset.sort_values(sort_cols, ascending=[True, False, False][: len(sort_cols)], kind="mergesort")

        rows: List[Dict[str, str]] = []
        for _, source in subset.iterrows():
            mat = strip_material_key(source.get("MATNR_KEY", ""))
            ctx = sap_context.get(mat, {})
            sap_date = parse_ch_sort_date(ctx.get("data_cadastro_sort", "")) or parse_ch_sort_date(ctx.get("data_cadastro", ""))
            ch_date = parse_ch_sort_date(source.get("RELATORIO_CH_DATA_SORT", "")) or parse_ch_sort_date(source.get("RELATORIO_CH_DATA_CRIACAO", ""))
            payload = {col: clean_display(source.get(col, "")) for col in subset.columns}
            post_cadastro = bool(sap_date is not None and ch_date is not None and ch_date > sap_date and is_ch_followup_after_creation(payload))
            centro_ch = center4_from_text(source.get("RELATORIO_CH_CENTRO", "")) or center4_from_text(source.get("RELATORIO_CH_CENTRO_ORIGINAL", ""))
            centros_sap = clean_display(ctx.get("centros", ""))
            centros_sap_list = [center4_from_text(value) for value in centros_sap.split("|") if center4_from_text(value)]
            centro_ok = bool(centro_ch and centro_ch in centros_sap_list)

            obs: List[str] = []
            if post_cadastro:
                obs.append("CH encerrada posterior ao cadastro SAP.")
            if centro_ch and centros_sap_list and not centro_ok:
                obs.append(f"Centro CH {centro_ch} não aparece nos centros SAP desta busca ({centros_sap}).")
            elif centro_ch and not centros_sap_list:
                obs.append(f"Centro CH {centro_ch}; linha SAP sem centro para comparar.")

            rows.append({
                "Código Material": mat,
                "Descrição SAP": clean_display(ctx.get("descricao", "")),
                "Data cadastro SAP": clean_display(ctx.get("data_cadastro", "")),
                "Centros SAP na busca": centros_sap,
                "NCM SAP na busca": clean_display(ctx.get("ncm", "")),
                "Solicitação CH": clean_display(source.get("RELATORIO_CH_SOLICITACAO", "")),
                "Data criação CH": clean_display(source.get("RELATORIO_CH_DATA_CRIACAO", "")),
                "Status CH": clean_display(source.get("RELATORIO_CH_STATUS", "")),
                "Workflow CH": clean_display(source.get("RELATORIO_CH_WORKFLOW", "")),
                "Centro CH": centro_ch,
                "NCM CH": clean_display(source.get("RELATORIO_CH_NCM", "")),
                "Responsável CH": clean_display(source.get("RELATORIO_CH_RESPONSAVEL", "")),
                "Arquivo relatório CH": clean_display(source.get("RELATORIO_CH_ARQUIVO", "")),
                "Pós-cadastro SAP": "ATENÇÃO" if post_cadastro else "",
                "Observação": " ".join(obs),
            })

        if not rows:
            return pd.DataFrame()
        return pd.DataFrame(rows).drop_duplicates().reset_index(drop=True)

    def _ask_export_model(self) -> Optional[str]:
        """Pergunta qual modelo de arquivo o usuário quer gerar."""
        dialog = tk.Toplevel(self)
        dialog.title("Modelo de exportação")
        dialog.geometry("480x310")
        dialog.minsize(430, 280)
        dialog.configure(bg=UI_BG)
        dialog.transient(self)
        dialog.grab_set()
        self._apply_window_icon(dialog)

        selected = tk.StringVar(value="complete")
        ttk.Label(dialog, text="Escolha o modelo de exportação", font=("Segoe UI", 11, "bold")).pack(anchor="w", padx=16, pady=(14, 4))
        ttk.Label(dialog, text="A planilha será gerada a partir do resultado filtrado atual.", style="Muted.TLabel").pack(anchor="w", padx=16, pady=(0, 10))

        options = [
            ("complete", "Cadastro completo + detalhes"),
            ("visible", "Visão atual da tela"),
            ("alerts", "Somente alertas e pendências"),
            ("marked", "Somente lista de análise"),
            ("summary", "Resumo por material"),
        ]
        body = self._card(dialog, corner_radius=12, border=True)
        body.pack(fill="both", expand=True, padx=16, pady=(0, 10))
        for idx, (value, label) in enumerate(options):
            ttk.Radiobutton(body, text=label, variable=selected, value=value).grid(row=idx, column=0, sticky="w", padx=14, pady=(10 if idx == 0 else 4, 4))

        footer = ttk.Frame(dialog)
        footer.pack(fill="x", padx=16, pady=(0, 12))
        footer.columnconfigure(0, weight=1)
        result: Dict[str, Optional[str]] = {"model": None}

        def choose() -> None:
            result["model"] = selected.get()
            dialog.destroy()

        self._button(footer, "Cancelar", dialog.destroy).grid(row=0, column=1, padx=(0, 8))
        self._button(footer, "Continuar", choose, primary=True).grid(row=0, column=2)
        dialog.wait_window()
        return result["model"]

    def export_results(self) -> None:
        """Exporta resultado filtrado em XLSX, CSV ou TSV conforme escolha do usuário."""
        if self.filtered_df is None or self.filtered_df.empty:
            messagebox.showinfo("Sem resultado", "Faça uma busca com resultado antes de exportar.")
            return

        model = self._ask_export_model()
        if not model:
            return

        data_to_export = self.filtered_df.copy()
        if model == "alerts":
            mask = pd.Series(False, index=data_to_export.index)
            if "ALERTAS_CADASTRO" in data_to_export.columns:
                mask = mask | data_to_export["ALERTAS_CADASTRO"].fillna("").astype(str).str.strip().ne("")
            if "NCM_DIVERGENTE" in data_to_export.columns:
                mask = mask | data_to_export["NCM_DIVERGENTE"].fillna("").astype(str).str.strip().ne("")
            if "SUBSTANCIA_DIVERGENTE" in data_to_export.columns:
                mask = mask | data_to_export["SUBSTANCIA_DIVERGENTE"].fillna("").astype(str).str.strip().ne("")
            data_to_export = data_to_export.loc[mask].copy()
        elif model == "marked":
            if "MARCADO_ANALISE" in data_to_export.columns:
                data_to_export = data_to_export[data_to_export["MARCADO_ANALISE"].fillna("").astype(str).eq("SIM")].copy()
            else:
                data_to_export = data_to_export.iloc[0:0].copy()

        if data_to_export.empty:
            messagebox.showinfo("Sem dados", "Não há dados para o modelo de exportação escolhido.")
            return

        summary_df = self._build_material_summary_dataframe(data_to_export)
        substance_divergence_df = self._build_substance_divergence_dataframe(data_to_export)
        ncm_divergence_df = self._build_ncm_divergence_dataframe(data_to_export)
        ch_history_df = self._build_relatorio_ch_history_dataframe(data_to_export)
        if model == "visible":
            visible_cols = [col for col in self.visible_columns if col in data_to_export.columns]
            export_df = data_to_export[visible_cols].copy().rename(columns={col: self._export_label(col) for col in visible_cols})
        elif model == "summary":
            export_df = summary_df.copy()
        else:
            export_df = self._build_export_dataframe(data_to_export)

        model_suffix = {"complete": "completo", "visible": "visao", "alerts": "alertas", "marked": "analise", "summary": "resumo"}.get(model, "resultado")
        default_name = f"datachem_alpha_{model_suffix}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
        selected = filedialog.asksaveasfilename(
            title="Salvar resultado",
            defaultextension=".xlsx",
            initialfile=default_name,
            filetypes=[
                ("Excel", "*.xlsx"),
                ("CSV separado por ponto e vírgula", "*.csv"),
                ("Texto separado por tabulação", "*.tsv"),
                ("Todos os arquivos", "*.*"),
            ],
        )
        if not selected:
            return

        try:
            out_path = Path(selected)
            if out_path.suffix.lower() == ".csv":
                export_df.to_csv(out_path, index=False, sep=";", encoding="utf-8-sig")
            elif out_path.suffix.lower() == ".tsv":
                export_df.to_csv(out_path, index=False, sep="\t", encoding="utf-8-sig")
            else:
                with pd.ExcelWriter(out_path, engine="openpyxl") as writer:
                    export_df.to_excel(writer, index=False, sheet_name="RESULTADO")
                    if model != "summary" and not summary_df.empty:
                        summary_df.to_excel(writer, index=False, sheet_name="RESUMO_MATERIAL")
                    if model != "summary" and not substance_divergence_df.empty:
                        substance_divergence_df.to_excel(writer, index=False, sheet_name="DIVERGENCIA_CAS_DCB")
                    if model != "summary" and not ncm_divergence_df.empty:
                        ncm_divergence_df.to_excel(writer, index=False, sheet_name="NCM_DIVERGENTE")
                    if model != "summary" and not ch_history_df.empty:
                        ch_history_df.to_excel(writer, index=False, sheet_name="HISTORICO_CH")
                    for sheet_name, sheet_df in [
                        ("RESULTADO", export_df),
                        ("RESUMO_MATERIAL", summary_df),
                        ("DIVERGENCIA_CAS_DCB", substance_divergence_df),
                        ("NCM_DIVERGENTE", ncm_divergence_df),
                        ("HISTORICO_CH", ch_history_df),
                    ]:
                        if sheet_name not in writer.sheets:
                            continue
                        ws = writer.sheets[sheet_name]
                        for idx, col in enumerate(sheet_df.columns, start=1):
                            max_len = max([len(str(col))] + [len(str(v)) for v in sheet_df[col].head(500).tolist()])
                            ws.column_dimensions[ws.cell(row=1, column=idx).column_letter].width = min(max(max_len + 2, 10), 55)
                        ws.freeze_panes = "A2"
                        ws.auto_filter.ref = ws.dimensions
            messagebox.showinfo("Exportação concluída", f"Resultado salvo em:\n{out_path}")
        except Exception as exc:
            messagebox.showerror("Erro ao exportar", str(exc))

    def _selected_detail_rows(self, _event=None) -> List[Dict[str, str]]:
        """Obtém materiais selecionados na tabela, evitando abrir detalhe duplicado."""
        rows: List[int] = []
        seen_rows: set[int] = set()

        if getattr(self, "_using_sheet", False) and getattr(self, "sheet", None) is not None:
            row_idx = getattr(_event, "row", None)
            if row_idx is None and _event is not None:
                try:
                    row_idx = self.sheet.identify_row(_event, exclude_index=True, allow_end=False)
                except Exception:
                    row_idx = None
            try:
                for box, _kind in self.sheet.get_all_selection_boxes_with_types():
                    r1, _c1, r2, _c2 = box
                    for selected_row in range(int(r1), int(r2)):
                        if selected_row not in seen_rows:
                            seen_rows.add(selected_row)
                            rows.append(selected_row)
            except Exception:
                pass
            if row_idx is None:
                selected_rows = list(self.sheet.get_selected_rows(return_tuple=True))
                for selected_row in selected_rows:
                    try:
                        selected_row = int(selected_row)
                    except Exception:
                        continue
                    if selected_row not in seen_rows:
                        seen_rows.add(selected_row)
                        rows.append(selected_row)
            if row_idx is None:
                selected = self.sheet.get_currently_selected()
                row_idx = getattr(selected, "row", None)
            try:
                row_idx = int(row_idx)
            except Exception:
                row_idx = None
            if row_idx is not None and row_idx not in seen_rows:
                rows.insert(0, row_idx)
        else:
            if getattr(self, "tree", None) is None:
                return []
            selected = self.tree.selection()
            if not selected:
                return []
            for selected_item in selected:
                if not selected_item.startswith("row_"):
                    continue
                try:
                    row_pos = int(selected_item.replace("row_", ""))
                except Exception:
                    continue
                if row_pos not in seen_rows:
                    seen_rows.add(row_pos)
                    rows.append(row_pos)

        records: List[Dict[str, str]] = []
        seen_materials: set[str] = set()
        for row_idx in rows:
            if row_idx < 0 or row_idx >= len(self._table_row_records):
                continue
            record = dict(self._table_row_records[row_idx])
            material_key = clean_display(record.get("CODIGO_MATERIAL", "")) or f"row:{row_idx}"
            if material_key in seen_materials:
                continue
            seen_materials.add(material_key)
            records.append(record)
        return records

    def show_row_details(self, _event=None) -> None:
        """Abre detalhes dos materiais selecionados na tabela principal."""
        selected_rows = self._selected_detail_rows(_event)
        if not selected_rows:
            return
        for row in selected_rows:
            self._open_row_details(row)

    def _position_companion_window(
        self,
        window: tk.Toplevel,
        owner: tk.Toplevel,
        *,
        width: int = 800,
        height: int = 620,
    ) -> None:
        """Posiciona uma janela complementar ao lado da janela de origem.

        A consulta online é material de apoio. Então ela deve nascer ao lado do
        detalhe do material, e não em cima dele, para o analista comparar SAP x
        fontes públicas sem ficar alternando janela toda hora.
        """
        try:
            owner.update_idletasks()
            screen_w = owner.winfo_screenwidth()
            screen_h = owner.winfo_screenheight()
            owner_x = owner.winfo_rootx()
            owner_y = owner.winfo_rooty()
            owner_w = max(owner.winfo_width(), 1)
            margin = 14

            width = min(width, max(660, screen_w - margin * 2))
            height = min(height, max(420, screen_h - margin * 4))

            right_x = owner_x + owner_w + margin
            left_x = owner_x - width - margin
            if right_x + width <= screen_w - margin:
                x = right_x
                y = owner_y
            elif left_x >= margin:
                x = left_x
                y = owner_y
            else:
                # Quando a tela não comporta lado a lado, desloca em cascata.
                x = min(max(margin, owner_x + 42), screen_w - width - margin)
                y = min(max(margin, owner_y + 42), screen_h - height - margin)

            window.geometry(f"{width}x{height}+{x}+{y}")
        except Exception:
            window.geometry(f"{width}x{height}")

    def open_public_api_lookup(self, row: Dict[str, str], parent: Optional[tk.Toplevel] = None) -> None:
        """Abre a consulta online manual de apoio químico/regulatório.

        Importante: esta tela não atualiza o cadastro e não roda sozinha. Ela
        apenas apresenta dados de fontes públicas/cache local para ajudar o
        analista a investigar o material selecionado.
        """
        owner = parent if parent is not None and parent.winfo_exists() else self
        dialog = tk.Toplevel(owner)
        dialog.title("Consulta online opcional")
        dialog.minsize(660, 420)
        dialog.configure(bg=UI_BG)
        dialog.transient(owner)
        self._position_companion_window(dialog, owner)
        self._apply_window_icon(dialog)

        panel = self._card(dialog, corner_radius=12, border=True)
        panel.pack(fill="both", expand=True, padx=14, pady=14)
        panel.columnconfigure(0, weight=1)
        panel.rowconfigure(0, weight=1)

        text_box = tk.Text(panel, wrap="word", font=("Segoe UI", 10), relief="flat", borderwidth=0, bg=UI_PANEL, fg=UI_TEXT, padx=12, pady=10)
        scroll = ttk.Scrollbar(panel, orient="vertical", command=text_box.yview)
        text_box.configure(yscrollcommand=scroll.set)
        text_box.grid(row=0, column=0, sticky="nsew")
        scroll.grid(row=0, column=1, sticky="ns")
        text_box.tag_configure("title", font=("Segoe UI", 10, "bold"))
        text_box.tag_configure("error", foreground=UI_ALERT)
        text_box.insert(
            "end",
            "Consulta online acionada manualmente. As fontes abaixo servem como apoio rápido; elas não alteram o SAP e não substituem a análise do cadastro.\n\n"
        )
        text_box.insert("end", "Resumo das fontes\n", ("title",))
        for source_name, source_goal in PUBLIC_API_SUMMARY:
            text_box.insert("end", f"- {source_name}: {source_goal}\n")
        text_box.insert("end", "\nAs consultas usam cache local para reduzir chamadas repetidas.\n\n")

        def add_section(title: str, content: object, *, error: bool = False) -> None:
            if isinstance(content, list):
                content_text = "\n".join([clean_display(item) for item in content if clean_display(item)])
            else:
                content_text = clean_display(content)
            if not content_text:
                return
            text_box.insert("end", f"{title}\n", ("title",))
            tag = ("error",) if error else None
            if tag:
                text_box.insert("end", content_text.strip() + "\n\n", tag)
            else:
                text_box.insert("end", content_text.strip() + "\n\n")

        cas = clean_display(row.get("CAS", ""))
        material = clean_display(row.get("NOME_MATERIAL", ""))
        dcb = clean_display(row.get("DCB", ""))
        query = cas or dcb or material
        regulatory_query = dcb or prepare_opsin_query(material) or cas or material

        # 1) PubChem - melhor ponto de partida por CAS, com fallback por DCB/nome.
        if query:
            try:
                add_section("PubChem - propriedades e sinônimos", query_pubchem(query))
            except Exception as exc:
                add_section("PubChem", f"Não foi possível consultar agora.\nErro: {exc}", error=True)
            try:
                add_section("PubChem PUG-View - segurança/GHS", query_pubchem_safety(query))
            except Exception as exc:
                add_section("PubChem PUG-View", f"Não foi possível consultar segurança/GHS agora.\nErro: {exc}", error=True)

        # 2) DCB Anvisa local - usa a base já carregada, sem internet.
        try:
            local_lines = []
            for label, key in [
                ("Status", "DCB_STATUS_ANVISA"),
                ("Alerta", "DCB_ALERTA_ANVISA"),
                ("DCB oficial", "DCB_SUGESTAO_ANVISA"),
                ("CAS oficial", "DCB_CAS_ANVISA"),
                ("Classificação", "DCB_CLASSIFICACAO_ANVISA"),
                ("Nº DCB", "DCB_NUMERO_ANVISA"),
            ]:
                value = clean_display(row.get(key, ""))
                if value:
                    local_lines.append(f"{label}: {value}")
            if local_lines:
                add_section("DCB Anvisa - base local", local_lines)
        except Exception:
            pass

        # 3) GSRS/NCATS - identidade regulatória, UNII, códigos e sinônimos.
        if regulatory_query:
            try:
                add_section("GSRS - identidade regulatória e sinônimos", query_gsrs(regulatory_query))
            except Exception as exc:
                add_section("GSRS", f"Não foi possível consultar agora.\nErro: {exc}", error=True)

        # 4) NCM oficial Siscomex + BrasilAPI como complemento.
        ncm = ncm_only_digits(row.get("NCM", ""))
        if ncm:
            try:
                add_section("NCM - Receita Federal/Siscomex oficial", query_siscomex_ncm(ncm))
            except Exception as exc:
                add_section("NCM - Receita Federal/Siscomex oficial", f"Não foi possível consultar agora.\nErro: {exc}", error=True)
            try:
                add_section("NCM - BrasilAPI complementar", query_brasilapi_ncm(ncm))
            except Exception as exc:
                add_section("NCM - BrasilAPI complementar", f"Não foi possível consultar agora.\nErro: {exc}", error=True)

        # 5) ChEBI - nomes, fórmulas e identificador ChEBI.
        if query:
            try:
                add_section("ChEBI - entidades químicas", query_chebi(query))
            except Exception as exc:
                add_section("ChEBI", f"Não foi possível consultar agora.\nErro: {exc}", error=True)

        # 6) NCI/CADD - resolvedor de identificadores químicos.
        if query:
            try:
                add_section("NCI/CADD - resolvedor químico", query_nci_cadd(query))
            except Exception as exc:
                add_section("NCI/CADD", f"Não foi possível consultar agora.\nErro: {exc}", error=True)

        # 7) OPSIN - mais útil para nome químico/IUPAC do que para nome comercial.
        opsin_query = clean_display(row.get("ESTRUTURA_MOLECULAR", "")) or material or dcb
        if opsin_query:
            try:
                add_section("OPSIN - nome químico para estrutura", query_opsin(opsin_query))
            except Exception as exc:
                add_section("OPSIN", f"Não foi possível consultar agora.\nErro: {exc}", error=True)

        # 8) ChEMBL - apoio para moléculas bioativas/fármacos.
        if query:
            try:
                add_section("ChEMBL - moléculas bioativas", query_chembl(query))
            except Exception as exc:
                add_section("ChEMBL", f"Não foi possível consultar agora.\nErro: {exc}", error=True)

        # 9) RxNorm/DailyMed/openFDA - mais úteis para produto acabado/regulatório.
        product_query = dcb or prepare_opsin_query(material) or material
        if product_query:
            try:
                add_section("RxNorm - conceitos de medicamentos", query_rxnorm(product_query))
            except Exception as exc:
                add_section("RxNorm", f"Não foi possível consultar agora.\nErro: {exc}", error=True)
            try:
                add_section("DailyMed - rótulos SPL", query_dailymed(product_query))
            except Exception as exc:
                add_section("DailyMed", f"Não foi possível consultar agora.\nErro: {exc}", error=True)
            try:
                add_section("openFDA - rótulos de medicamentos", query_openfda_drug_label(product_query))
            except Exception as exc:
                add_section("openFDA", f"Não foi possível consultar agora.\nErro: {exc}", error=True)

        # 10) EPA CompTox - exige chave individual; deixa preparado.
        if query:
            try:
                add_section("EPA CompTox - identidade química e toxicologia", query_epa_comptox(query))
            except Exception as exc:
                add_section("EPA CompTox", f"Não foi possível consultar agora.\nErro: {exc}", error=True)

        text_box.insert(
            "end",
            "Observação: resultados online são apoio de consulta; valide sempre nas fontes oficiais, no SAP e com as áreas responsáveis antes de decidir cadastro, NCM, fiscal, regulatório ou segurança química."
        )
        text_box.configure(state="disabled")

    def _open_row_details(self, row: Dict[str, str]) -> None:
        """Mostra as informações consolidadas de um material em abas de leitura."""

        codigo_material = clean_display(row.get("CODIGO_MATERIAL", ""))
        item_rows = pd.DataFrame()
        if self.result_df is not None and not self.result_df.empty and codigo_material:
            item_rows = self.result_df[
                self.result_df["CODIGO_MATERIAL"].fillna("").astype(str).map(clean_display).eq(codigo_material)
            ].copy()

        detail = tk.Toplevel(self)
        detail.title("Detalhes do material")
        open_details = [
            child for child in self.winfo_children()
            if isinstance(child, tk.Toplevel) and str(child.title()).startswith("Detalhes do material")
        ]
        offset = min(len(open_details) * 28, 220)
        detail.geometry(f"820x580+{120 + offset}+{90 + offset}")
        detail.minsize(560, 400)
        detail.configure(bg=UI_BG)
        self._apply_window_icon(detail)

        detail_header = ttk.Frame(detail)
        detail_header.pack(fill="x", padx=14, pady=(12, 6))
        ttk.Label(
            detail_header,
            text=f"Material {codigo_material or '-'}",
            font=("Segoe UI", 11, "bold"),
        ).pack(anchor="w")
        material_desc = clean_display(row.get("NOME_MATERIAL", ""))
        if material_desc:
            ttk.Label(detail_header, text=material_desc, style="Muted.TLabel").pack(anchor="w", pady=(2, 0))

        detail_panel = self._card(detail, corner_radius=12, border=True)
        detail_panel.pack(fill="both", expand=True, padx=14, pady=(0, 10))
        detail_panel.columnconfigure(0, weight=1)
        detail_panel.rowconfigure(0, weight=1)

        notebook = ttk.Notebook(detail_panel)
        notebook.grid(row=0, column=0, sticky="nsew")
        text_boxes: Dict[str, tk.Text] = {}

        def create_tab(tab_key: str, title: str) -> tk.Text:
            tab = ttk.Frame(notebook)
            tab.columnconfigure(0, weight=1)
            tab.rowconfigure(0, weight=1)
            box = tk.Text(
                tab,
                wrap="word",
                font=("Segoe UI", 10),
                relief="flat",
                borderwidth=0,
                bg=UI_PANEL,
                fg=UI_TEXT,
                padx=12,
                pady=10,
                selectbackground=UI_BLUE,
                selectforeground="#ffffff",
            )
            scroll = ttk.Scrollbar(tab, orient="vertical", command=box.yview)
            box.configure(yscrollcommand=scroll.set)
            box.grid(row=0, column=0, sticky="nsew")
            scroll.grid(row=0, column=1, sticky="ns")
            box.tag_configure("label", font=("Segoe UI", 10, "bold"))
            box.tag_configure("alert_label", font=("Segoe UI", 10, "bold"), foreground=UI_ALERT)
            box.tag_configure("alert_value", foreground=UI_ALERT)
            notebook.add(tab, text=title)
            text_boxes[tab_key] = box
            return box

        detail_tabs = [
            ("geral", "Geral"),
            ("cadastro", "Cadastro"),
            ("fiscal", "Fiscal/NCM"),
            ("dcb_anvisa", "DCB Anvisa"),
            ("centros", "Centros"),
            ("textos", "Textos"),
            ("alertas", "Alertas"),
            ("tecnico", "Técnico"),
        ]
        for tab_key, title in detail_tabs:
            create_tab(tab_key, title)

        def tab_for_col(col: str) -> str:
            # A aba Geral recebe tudo. As demais só organizam por assunto para
            # facilitar leitura quando o material tem muitos textos/alertas.
            if col in {"DCB_STATUS_ANVISA", "DCB_ALERTA_ANVISA", "DCB_SUGESTAO_ANVISA", "DCB_CAS_ANVISA", "DCB_CLASSIFICACAO_ANVISA", "DCB_NUMERO_ANVISA"}:
                return "dcb_anvisa"
            if col in {"RELATORIO_CH_OBSERVACAO_CENTRO", "RELATORIO_CH_POS_CADASTRO", "RELATORIO_CH_POS_CADASTRO_OBSERVACAO"}:
                return "alertas"
            if col.startswith("RELATORIO_CH_"):
                return "tecnico"
            if col in {"NCM", "NCM_DIVERGENTE", "LISTA_CONTROLE_PORTARIA", "FISCALIZACAO", "CONTROLADO", "SOLICITACAO_PADRONIZACAO"} or col in set(NCM_EVALUATION_COLUMNS):
                return "fiscal"
            if col in {"CENTRO", "ORIGEM", "ORIGEM_CENTRO", "MTUSE", "MTORG"}:
                return "centros"
            if col.startswith("TEXTO_"):
                return "textos"
            if col in {"QUALIDADE_CADASTRO", "ALERTAS_CADASTRO", "PROXIMA_ACAO", "MARCADO_ANALISE", "SUBSTANCIA_DIVERGENTE", "SUBSTANCIA_DIVERGENTE_REGRA", "SUBSTANCIA_DIVERGENTE_CHAVE", "SUBSTANCIA_DIVERGENTE_NCMS", "SUBSTANCIA_DIVERGENTE_CONTROLADOS", "SUBSTANCIA_DIVERGENTE_MATERIAIS", "SUBSTANCIA_DIVERGENTE_CENTROS", "SUBSTANCIA_DIVERGENTE_DETALHE"}:
                return "alertas"
            if col.startswith("ZAUSPMAT_"):
                return "tecnico"
            if col in {"MATCH_POR", "CLASSE_CL30N", "NOME_FABRICANTE", "PUREZA", "APRESENTACAO", "CONCENTRACAO_TEXTO", "INGREDIENTES", "TIPO_REGISTRO", "ESTRUTURA_MOLECULAR"}:
                return "tecnico"
            return "cadastro"

        def insert_detail(label: str, value: object, *, alert: bool = False, tab: str = "cadastro") -> None:
            text = clean_display(value)
            if not text:
                return
            label_tag = "alert_label" if alert else "label"
            value_tag = "alert_value" if alert else None

            def write_to_box(text_box: tk.Text) -> None:
                text_box.insert("end", f"{label}: ", (label_tag,))
                if value_tag:
                    text_box.insert("end", f"{text}\n\n", (value_tag,))
                else:
                    text_box.insert("end", f"{text}\n\n")

            geral_box = text_boxes.get("geral")
            if geral_box is not None and tab != "geral":
                write_to_box(geral_box)
            write_to_box(text_boxes.get(tab) or text_boxes["cadastro"])

        if not item_rows.empty and "CENTRO" in item_rows.columns:
            centers: List[str] = []
            seen_centers: set[str] = set()
            sort_cols = [c for c in ["CENTRO", "NCM"] if c in item_rows.columns]
            center_rows = item_rows.sort_values(sort_cols, kind="mergesort") if sort_cols else item_rows
            for _, item_row in center_rows.iterrows():
                centro = clean_display(item_row.get("CENTRO", ""))
                if not centro or centro in seen_centers:
                    continue
                seen_centers.add(centro)
                centers.append(centro)
            if centers:
                row["CENTRO"] = " | ".join(centers)
            if "NCM" in item_rows.columns:
                ncm_values = [
                    clean_display(value)
                    for value in item_rows["NCM"].dropna().tolist()
                    if clean_display(value)
                ]
                unique_ncms = list(dict.fromkeys(ncm_values))
                if len(unique_ncms) == 1:
                    row["NCM"] = unique_ncms[0]
                elif len(unique_ncms) > 1:
                    center_ncm_pairs: List[str] = []
                    seen_pairs: set[str] = set()
                    for _, item_row in center_rows.iterrows():
                        centro = clean_display(item_row.get("CENTRO", ""))
                        ncm = clean_display(item_row.get("NCM", ""))
                        if not ncm:
                            continue
                        pair = f"{centro}: {ncm}" if centro else ncm
                        if pair not in seen_pairs:
                            seen_pairs.add(pair)
                            center_ncm_pairs.append(pair)
                    detalhe_ncm = "NCM diferente entre centros: " + " | ".join(unique_ncms)
                    if center_ncm_pairs:
                        detalhe_ncm += "\nCentros/NCM: " + " | ".join(center_ncm_pairs)
                    if not clean_display(row.get("NCM_DIVERGENTE", "")):
                        row["NCM_DIVERGENTE"] = "ATENÇÃO"
                    if not clean_display(row.get("NCM_DIVERGENTE_DETALHE", "")):
                        row["NCM_DIVERGENTE_DETALHE"] = detalhe_ncm

        # Mostra primeiro as colunas visíveis, depois os campos técnicos ocultos.
        ordered_cols = self.visible_columns + [col for col in RESULT_COLUMNS if col not in self.visible_columns]
        hidden_detail_cols = {
            "TEXTO_CONSOLIDADO",
            "ALERTA_NCM",
            "NCM_ALERTA",
            "NCM_DIVERGENTE_DETALHE",
            "SUBSTANCIA_DIVERGENTE_REGRA",
            "SUBSTANCIA_DIVERGENTE_CHAVE",
            "SUBSTANCIA_DIVERGENTE_NCMS",
            "SUBSTANCIA_DIVERGENTE_CONTROLADOS",
            "SUBSTANCIA_DIVERGENTE_MATERIAIS",
            "SUBSTANCIA_DIVERGENTE_CENTROS",
            "SUBSTANCIA_DIVERGENTE_DETALHE",
        }
        detail_value_overrides = {
            "SUBSTANCIA_DIVERGENTE": "ATENÇÃO - há variação de NCM ou Controlado em outro material com o mesmo CAS/DCB. Use o card CAS/DCB divergente ou exporte o resultado para ver a lista completa.",
        }
        allowed_ch_detail_cols = {
            "RELATORIO_CH_OBSERVACAO_CENTRO",
            "RELATORIO_CH_POS_CADASTRO",
            "RELATORIO_CH_POS_CADASTRO_SOLICITACAO",
            "RELATORIO_CH_POS_CADASTRO_DATA",
            "RELATORIO_CH_POS_CADASTRO_WORKFLOW",
            "RELATORIO_CH_POS_CADASTRO_OBSERVACAO",
        }
        wrote_any = False
        if clean_display(row.get("ZAUSPMAT_COMPLEMENTO", "")) and "ZAUSPMAT_COMPLEMENTO" not in ordered_cols:
            try:
                ordered_cols.insert(ordered_cols.index("MATCH_POR") + 1, "ZAUSPMAT_COMPLEMENTO")
            except ValueError:
                ordered_cols.append("ZAUSPMAT_COMPLEMENTO")

        for alert_col in ["NCM_DIVERGENTE"]:
            if clean_display(row.get(alert_col, "")) and alert_col not in ordered_cols:
                try:
                    ncm_pos = ordered_cols.index("NCM")
                    ordered_cols.insert(ncm_pos + 1, alert_col)
                except ValueError:
                    ordered_cols.append(alert_col)
        for col in ordered_cols:
            if col in hidden_detail_cols:
                continue
            # A CH ajuda a rastrear a solicitação, mas na tela de detalhes ela
            # deve aparecer só como observação. Os demais campos continuam vivos
            # na tabela/exportação para análise, sem pesar a leitura do cadastro SAP.
            if col.startswith("RELATORIO_CH_") and col not in allowed_ch_detail_cols:
                continue
            value = clean_display(detail_value_overrides.get(col, row.get(col, "")))
            if value:
                is_alert = col in {"NCM_DIVERGENTE", "DCB_ALERTA_ANVISA", "SUBSTANCIA_DIVERGENTE", "RELATORIO_CH_POS_CADASTRO", "RELATORIO_CH_POS_CADASTRO_OBSERVACAO"}
                label = self.headings.get(col, col)
                insert_detail(label, value, alert=is_alert, tab=tab_for_col(col))
                wrote_any = True
        if not wrote_any:
            text_boxes["geral"].insert("1.0", "Sem detalhes adicionais para a linha selecionada.")
            text_boxes["cadastro"].insert("1.0", "Sem detalhes adicionais para a linha selecionada.")
        for box in text_boxes.values():
            if not box.get("1.0", "end-1c").strip():
                box.insert("1.0", "Sem informações nesta aba.")
            box.configure(state="disabled")

        buttons = ttk.Frame(detail)
        buttons.pack(pady=(0, 12))

        def copy_details() -> None:
            content = text_boxes["geral"].get("1.0", "end-1c").strip()
            if not content or content == "Sem informações nesta aba.":
                parts: List[str] = []
                for tab_key, title in detail_tabs:
                    if tab_key == "geral":
                        continue
                    tab_content = text_boxes[tab_key].get("1.0", "end-1c").strip()
                    if tab_content and tab_content != "Sem informações nesta aba.":
                        parts.append(f"[{title}]\n{tab_content}")
                content = "\n\n".join(parts)
            detail.clipboard_clear()
            detail.clipboard_append(content)
            copy_button.configure(text="Copiado")
            detail.after(1200, lambda: copy_button.configure(text="Copiar tudo") if copy_button.winfo_exists() else None)

        copy_button = self._button(buttons, "Copiar tudo", copy_details)
        copy_button.grid(row=0, column=0, padx=(0, 8))
        self._button(buttons, "Consulta online", lambda r=dict(row), p=detail: self.open_public_api_lookup(r, parent=p)).grid(row=0, column=1, padx=(0, 8))
        self._button(buttons, "Marcar análise", lambda c=codigo_material: self.toggle_analysis_code(c)).grid(row=0, column=2, padx=(0, 8))
        self._button(buttons, "Fechar", detail.destroy).grid(row=0, column=3)


    def _populate_table(self, data: pd.DataFrame) -> None:
        """Renderiza o DataFrame na tabela e aplica cores discretas de alerta."""
        max_rows = 5000
        dashboard_data = (
            self.result_df
            if self.result_df is not None and not self.result_df.empty
            else (data if data is not None else pd.DataFrame(columns=RESULT_COLUMNS))
        )
        self._update_dashboard(dashboard_data)
        display_data = data.head(max_rows) if data is not None and not data.empty else pd.DataFrame(columns=RESULT_COLUMNS)
        self._table_row_records = []
        table_rows: List[List[str]] = []

        for _, row in display_data.iterrows():
            values = [clean_display(row.get(col, "")) for col in RESULT_COLUMNS]
            record = {col: values[col_idx] if col_idx < len(values) else "" for col_idx, col in enumerate(RESULT_COLUMNS)}
            self._table_row_records.append(record)
            table_rows.append(values)

        if getattr(self, "_using_sheet", False) and getattr(self, "sheet", None) is not None:
            self.sheet.set_sheet_data(
                table_rows,
                reset_col_positions=False,
                reset_row_positions=True,
                redraw=False,
                reset_highlights=True,
            )
            self.sheet.headers([self.headings.get(col, col) for col in RESULT_COLUMNS], redraw=False)
            displayed = [RESULT_COLUMNS.index(col) for col in self.visible_columns if col in RESULT_COLUMNS]
            self.sheet.display_columns(displayed, all_columns_displayed=False, reset_col_positions=True, redraw=False)
            for display_idx, col in enumerate(self.visible_columns):
                self.sheet.column_width(display_idx, width=self.column_widths.get(col, 120), redraw=False)
            try:
                alert_col = RESULT_COLUMNS.index("NCM_DIVERGENTE")
                for row_idx, record in enumerate(self._table_row_records):
                    if clean_display(record.get("NCM_DIVERGENTE", "")):
                        self.sheet.highlight_cells(row=row_idx, column=alert_col, fg="#b00020", bg=False, redraw=False)
            except ValueError:
                pass
            try:
                quality_col = RESULT_COLUMNS.index("QUALIDADE_CADASTRO")
                colors = {"Crítico": "#b00020", "Atenção": "#a15c00", "OK": "#0b7a4b"}
                for row_idx, record in enumerate(self._table_row_records):
                    quality = clean_display(record.get("QUALIDADE_CADASTRO", ""))
                    if quality in colors:
                        self.sheet.highlight_cells(row=row_idx, column=quality_col, fg=colors[quality], bg=False, redraw=False)
            except ValueError:
                pass
            try:
                marked_col = RESULT_COLUMNS.index("MARCADO_ANALISE")
                for row_idx, record in enumerate(self._table_row_records):
                    if clean_display(record.get("MARCADO_ANALISE", "")):
                        self.sheet.highlight_cells(row=row_idx, column=marked_col, fg=UI_PRIMARY, bg=False, redraw=False)
            except ValueError:
                pass
            self.sheet.refresh()
        else:
            if getattr(self, "tree", None) is None:
                return
            for item in self.tree.get_children():
                self.tree.delete(item)
            self.tree.configure(displaycolumns=self.visible_columns)
            for idx, values in enumerate(table_rows):
                tag = "row_odd" if idx % 2 else "row_even"
                item_id = f"row_{idx}"
                self.tree.insert("", "end", iid=item_id, values=values, tags=(tag,))

        if data is not None and len(data) > max_rows:
            self.status_text.set(self.status_text.get() + f" | Exibindo primeiras {max_rows:,} linhas. Exporte para ver tudo.".replace(",", "."))


def main() -> None:
    """Ponto de entrada do aplicativo desktop."""
    app = ConsultaCasDcbApp()
    app.mainloop()


if __name__ == "__main__":
    main()
