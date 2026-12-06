import React, { useState, useEffect, useMemo, useRef } from "react";
import {
  ShoppingCart, Package, BarChart3, History, Settings as SettingsIcon,
  Plus, Trash2, Search, Printer, X, Smartphone, AlertTriangle, Check,
  Minus, RotateCcw, Store, Phone, MapPin, Ban, ChevronRight, ChevronLeft, Download, Upload, LogOut,
  FileSpreadsheet, Camera, RefreshCw, Users, Image as ImageIcon, Clock, Globe, Bell, ArrowLeftRight, Link2, Delete
} from "lucide-react";
import { BarChart, Bar, XAxis, YAxis, ResponsiveContainer, Tooltip, CartesianGrid, Cell } from "recharts";
import { supabase } from "./supabaseClient.js";
import * as XLSX from "xlsx";
import { createWorker } from "tesseract.js";

const THEME = {
  "--bg": "#F1EDFC",
  "--surface": "#FFFFFF",
  "--surface2": "#F6F3FD",
  "--border": "#E8E2F9",
  "--text": "#1E1B2E",
  "--muted": "#8B87A3",
  "--accent": "#7C4DFF",
  "--accentSoft": "rgba(124,77,255,0.12)",
  "--success": "#2ED573",
  "--successSoft": "rgba(46,213,115,0.13)",
  "--danger": "#FF5C7A",
  "--dangerSoft": "rgba(255,92,122,0.12)",
  "--warning": "#D97706",
  "--warningSoft": "rgba(217,119,6,0.14)",
};

const FONT_UI = "'Inter', sans-serif";
const FONT_DISPLAY = "'Plus Jakarta Sans', sans-serif";
const FONT_MONO = "'JetBrains Mono', monospace";

const PHONE_LOW = 2;
const ACCESSORY_LOW = 5;

// Master data -- disamain persis sama sistem spreadsheet yang udah kepake
const BRAND_OPTIONS = ["Samsung", "iPhone", "Xiaomi", "Oppo", "Vivo", "Realme", "Infinix", "Redmi", "Huawei", "Poco", "Google", "Iqoo", "Camon", "Lainnya"];
const KONDISI_OPTIONS = ["Baru", "Second", "Rekondisi"];
const KELENGKAPAN_OPTIONS = ["Fullset", "Unit + Charger", "Unit Only"];
const SUMBER_OPTIONS = ["Supplier", "Trade-in Customer", "Lainnya"];
const PAYMENT_OPTIONS = ["Tunai", "Transfer", "Kredit/Cicilan", "QRIS"];
const KAS_MASUK_CATEGORIES = ["Penjualan HP", "Modal Masuk", "Lain-lain"];
const KAS_KELUAR_CATEGORIES = ["Pembelian Barang", "Operasional", "Gaji", "Sewa Tempat", "Lain-lain"];
const BULAN_LABELS = ["Januari", "Februari", "Maret", "April", "Mei", "Juni", "Juli", "Agustus", "September", "Oktober", "November", "Desember"];

const LOGO_DATA_URI = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAgAAAAIACAYAAAD0eNT6AABYbklEQVR42u2995vdV3Xv/zrTJI16t2xjYxsbY7ABgwsGhwCBFBJyUwg3JDc39d4/6Vue7y0BQi/B2JQQCBBCIEAC2IB7t9wkq0vT5/vDWvt+9hzNSCPpnJlTXq/nOc9II1mWztmf/X6vtddauzU5OdlCREREhooR3wIRERENgIiIiGgARERERAMgIiIiGgARERHRAIiIiIgGQERERDQAIiIiogEQERERDYCIiIhoAEREREQDICIiIhoAERER0QCIiIiIBkBEREQ0ACIiIqIBEBEREQ2AiIiIBkBEREQ0ACIiIqIBEBEREQ2AiIiIaABEREREAyAiIiIaABEREdEAiIiIiAZARERENAAiIiKiARARERENgIiIiGgARERERAMgIiIiGgARERHRAIiIiIgGQERERAMgIiIiGgARERHRAIiIiIgGQERERDQAIiIiogEQERERDYCIiIhoAEREREQDICIiIhoAERER0QCIiIiIBkBEREQ0ACIiIqIBEBEREQ2AiIiIaABEREREAyAiIqIBEBEREQ2AiIiIaABEREREAyAiIiIaABEREdEAiIiIiAZARERENAAiIiLSA4z5FoisGa1lvrfo2yIiZgBEhkv8z/V9ERENgIiIiGgARPqdllkAEVlvrAEQWRuxr7+2aM7+F6rvWw8gIhoAkQGK8ovoj7b92kL1exaq72sEREQDINKnol8Yye+P5Wu0ivbngbn8WoR/se3P0QyIiAZApA9Ev071j+RrHNgEbAEm87mbB04Bp/M1m1mA+Ur0NQMiogEQWcOo/WL+21b1GslIfwzYCGwDDgBXAnvSBJwBDgEvAi8Ar1RGYK7KBixWwn+uOgHNgYhoAEQuUfxb5xH69q+16I8DG4DNKfz7gWuA1wBXATvTFEwDR4DngUeBx/PHr2RmYCbNwHxmBhZpagYWlhF/hwyJyIVtgJOTk7YgyTALf2sFUYemTba1TITfHuWXFP9eYBdwGXBFvkrkvwWYyP92IUX+NHAYOAg8na9iBI6mSTjdZgjm8r+vDcFilSFY1AiIiAZAFPvzi38dwY8s8xpPoZ+oIvwi+DuB3Sn8e1L49wI7gO1Eun9jlR1oP9NfSGGfysj/WBqCw8DLaQxeqn5+NH/fmcwilCLCec4+MljQBIiIBkCGPcpfXEb0x1Lgxyphn8jXpvzeBJHK31K9tudrZ4p9+fnW/O82VKahdAGMLvP3qgW7CHipAZhOU3A8swCHgGfz9TxRN/AycLLNDCwsYwZqU6AREBENgAyF+I+0fW+kEv06kt9OpO635893ZPS+OX+8LX88WQn9pozuJ9oEf6QS/vq1HO3iXLICdXagZAhOpBE4mEbgifz6cmYIThJHBTMsPSaYbxN+TYCIaABkIMV/pBL79jP7DSnaW4iU/T4ibV/O6Xek0G+pxH2yTeTHqz9vtO3/t5zpWMmcLCfGi8tkB0qGYD6NwEmaAsInibqBJ4BnMmNwkqgbmObsrgINgIgAdgHI4Ih+/SqiXFL45bWVOK/fTVTnXw1cnsK/uxL9sUrsW5XQ10cHi8tE960LEP7VZC/qyYAlazFWGZjt+Xc/kF93ZkbgpTQIx6tMwrzLREQ0ADJI1FH+KJGW31VF8yWlv4WmWG93/p6dRGp/Y2YG6kl9o20ZhZU6BFYS7QsxL4urMAznqmOYqP7uJWsBTcdAOQ4w+hcRDYAMjPiX6vrtwLXAG4HXEe13O9IQFIHcUAlkiabr44Hlzuvry3ta5xDmSx0otLiKrED5fcWcbKh+rXQDlOOJUj8wTdQEzCv+IqIBkH6lffhOSYe/GngP8M4U/z00/fbniqxb54i2z/d7zvdrXGBWYLUXAY2w9EiANDk7WdoFUGYMnCBqAqz1ERENgPS1AShCNpER/i3AB4B3ZdS/gaUp+26bkfV8L+oMyGRmQUqx4BlipsCLxFAhDYCIaACkr8V/JCPeVwPvBn6LSPtvoyn+W63YLfbov/Ncf7fWMtmAify6rfr3zxNFgM+kCZjC64ZFRAMgfSj+pap/S0b9fwT8GlEBP8G5e+1XG8UvduHv3cn/dnGZXxtd5ufle2do2gRPVn9GC02AiAbAt0D6SPy3A28F/jSj/+0s7cNfC8Fe7OCfdTF/v8UVMgGjNHUP5f04RVxA9AAxKMhjABHRAEhfCD+V+O8BfgX4EPC2FP+RDor/WkT1nfz/110JCyxtWyy/Zz/wKqLl8SDREeAxgIgAMDo+Pm5UIL0q/qWv/XLg/cBfZwZga4cj/35+j9q/V88tGCHO/p8AnksDsMilty2KiBkAka4IWxGvDUQK+/3AHwOvzWzAqAK2ohmosyKbiTHHB2huJJzz7RIRDYD0qpiVmf1XA78H/AFwPU2LnzTv1eI5jMA40Rmwl2gTXIv2SBHRAIhctPhvzMj/j4AP5o8V/3ObgPaJhOW9LEOCNtPcbWAXgIhoAKQnKMI+mpHqNcDvp/hfnZGskeuFG4NWGqftNHMSREQ0ANKT4n8DkfL/QEb+40b+FyT67QZgLLMAJYNS7gkwAyCiARBZ9yh1jEhR30qk/d9DtLAp/pf23hbB35AvMwAiogGQnhGocaJI7e3Ah4ke/22sT4//ILHYlgGY1ACIiAZAekH8R3P97SXm+X+YmOm/mYsb6ytnv8fFBGykaQP0fRURDYCsuSDVkf9EJf5/CrwhI1XFv3Pvd33EMqEBEBENgKwHizQX1WwCrgV+g6j0f00VoUrnjcCE76+IaACkW5F9u9iPLPP7xojz/TcSxX7vAq6ojIF05/MZJ2oAJrCuQkQ0ANIF8a/T/HUqvxT77QBuI8777yYG1JiWXpsMwFbsqhARDYB0QfRr4S8V/KXQb2tG+ncAv020+23BC33W4rMqGYDNVQZAwyUiGgC5aPGvo/tWJfilwG8S2E1cRnNjiv+b0ghsUojW9DMrRwAbfc9FRAMglyr+rUrwR1P0N2dkv4cY4fu6FP8biBvp6qhfIVq7DEDJxFhnISIaALkkUanT+3W0fw1R3X9tiv6VaQYmaa7xNeW/fjj+V0Q0AHJRkWQR/yL8W4BdxMz+m4A3p/jvIy6g2ViJvlF/dz+fIvD1j8trHpgG5jQBIqIBkIsRmCL+G4mK/lcRA3xuzq9XEwV/G9qifYf7rO3n1B71zwKn0wQs+DaJiAZAVisqi1UUv5Fo33s18FbgTmKQz36iBmC8ivYV/d5gBjgBnKmyAiKiARA5bzRZxH+CSO1fR1zac1eK/640BmNtUb+sPwvAFHAsjcC8b4mIaABkteI/mpH9NqLQ7y7gHcD1mQ3YYNTfsywSqf8TxFGA0b+IaABk1ZF/GSRzAHhLRv/XVeI/qvj3rPgvEKl/DYCIaADkvOLfXvG/ibi5740Z/V+v+PeF+EOk/E8BJysDoAkQEQ2AnFP8x1P8DxBT/N5JVPvvVvz74vNcIFr/jgHH0wwo/iKiAZBl5/qXyXFlwM/+SvzfnJmAjYp/X2QA6iOAM2kGREQ0AIr/WcJfzvw3EAV/l2XEf3eK/2VY8NdPn2/5fOaI9P88HgGIiAZA8WfphL+xfG0g2vquBW4hru99Q0b+m/P3KP79kQEozLQZABERDcAQi399i1+Z7rclo/zXEUN+3kAM/NnB0rG+in//mIAyA+BM2+cvIhoAGWIjUN/it5uY6f+GFP/XEjP9N9Ok/b3Ip7/Efx54BXiS6ARYwFHAIqIBGProv5z1bwEuJy7zeSMx1/9amja/co2saf/+YSHF/xjwY+B+og2wPgLwKEBEAyBDJv5FyMtY31cRVf53Eqn/AzQX+tRRv+LfX5H/MeB7wBeBx4g6gAXFX0Q0AMMn/FTR/xjR4ncAuJWo8i+FfpMsvdBH8e+vyH+BmPr3L8DfAT/Kn9sCKCIagCGmvtRnR0b8dwCvJ/r9N9Fc6KP495/4z1fi/xHgh8DRFH/b/0REAzCE0X99pe8YUdh3HU2L3/6M/GvxX1T8+4Yy8OcQ8G3gYyn+J1P8bf8TEQ3AkEf/Za7/5cSlPm/OHxfxbxn596X4z2ek/2Xgo0TR32kc/CMiGoChzwLULX87gRuJwr8raM78y0wA6T/xPwN8lzjz/ylLx/4q/iKiARgy0a9/PNIm/ncR5//bK/E34u8/8S9z/n+U4v8zYvDPvOIvIhoAxb9E/juI4T6/Qpz97yem+znXv38j/xPAvwF/SxT+ncKCPxHRAAy1+Ndp/w1EX/+1Gfm/jej9n/Tz70sWUtzPAD8A/meK/1E88xcRDcBQR/3lHL+I/zbg6hT+t+ePN9NM98Pov++i/xng58DHK/GfwzG/IqIBGDrxb4/8y61+24HXpPjfTRwB7KAZ9KP491/0PwM8DHyCaPk7Uom/kb+IaACGMPIvKf9RIr2/E7iBSPvfCVyfhmACz/37VfxngSeATwFfBQ4r/iKiAdAIlCl/k8CeFPy3pwG4NiN/xb8/mc/Xc8A9RL//C2kIPPMXEQ3AkEb/RfxHiar+XUSL3zsy8r+WKAJU/PuP0uo3AzwFfB74HHG975SRv4hoADQCpc9/OzHi9+3Euf81+b36Sl/pD4q4TwEPAJ8BvgI8C0xjr7+IaACGPvovZ/+biN7+NxIjfq/KyF/x78/In4z8fwb8b+DrxKz/aaz2FxENgNAM+tlOFP3dmpH/Ns6+1lf6Q/xL2v/nKf6l4G+WpWl/o38R0QAMaRagvCYz4n8Tcf6/i2gDHMX5/v0m/vPERT4PEFf6fmUF8RcR0QAMMSMZ5ZcZ/7cQxwAbjPz7UvzniHG+PyKu9P0WkfZ3vK+IaADkrCzARIr+64gRv5s4+2pf6Y/I/wzwYyLt/50q8lf4RUQDIEsYJQr9Xgu8nuj/L+1+0j8sACeBHxKz/b9DjPedwYI/EdEASBX1l9a/MWA3kf6/MqN/R/z2F+XM/weV+B/D2f4i0mWMFPuPxbYMwB6i6n9HGgLP/vvnc5wnUvz3E2f+/6z4i4gZADlXBqB8HQUuJ87+N2ro+kr8S6vfIzQX+xylqfYXEdEAyLKMEL3+1wL7aIb9GP33h/ifAR4E/o6Y7V9X+4uIaABk2ei/jP69gij+24rT/vpJ/KeBXxBp/y8DLyr+IrIeUaT0l4CU1P9O4DbgJpZe9CO9Lf6zwKPAJ4khPy/hkB8RMQMgqzBso0Tq/07gt4gaAMW/98V/MSP/h4gz//sy8i8X+yj+IqIBkLOoW/82ERf+/FF+LSN/pbfFf4qo9v8kkfY/SBQBKv4iogGQ80b/G4BXA79HXPe7TfHvefGfzyj/fuCjwD8AL1TiLyKiAZAVo/9S9Hc58LvA+4gBQIp/b4t/me3/70TB3zeJav+61c/oX0Q0ALKiARgD9gK/CfwBUf0/Vv269B5lvO+3iVv9vk/0+dcX+yj+IqIBkGUpRX9bgHcAHyT6/scU/p6mpP1/DPwt8C/ACbzVT0Q0ALJK8W8R5/43p/jfRHPVr/QepdVvjqba/weV+DvhT0Q0ALIidcX/RuKmvw8RRX+bceBPL7NAVPs/nJH/N2jS/oq/iGgA5LziP5rifx3R7vcbwHZM/fcy80Rl/y+I8b73AS9jm5+IaABkFeJPiv8EccPfh4iq//1G/j0f+c8BTwKfTvF/gaj2V/xFRAMg5xT+WvyvJHr9f5+46W9c8e9ZSrvfC8CXKvGfxoK/Xn3O/ExENAA9RRH/3cC7gQ+kERjDor9ejvwXgFeIAT+fB54jjgKc7d9bwt9awbyJaABkXTeoeszva4F3ERP/FP/ejvwXiSK/bwGfJS75UfxFRAMgqxaSkfwsdgNvIdr9NuElP70c+c8Dh4F/JIr+fkJM/bPivzej/1b1cw2aiAagZ6L/Vgr+dcQVv3ux6K9XKUN+ngLuBb5AtP2dVvx79hkbqV6LlQlAIyAaAFmvyIQq+t9GpP+vSTPQ0gD0ZOQ/AzxIzPb/CnGr31QVVbYUlZ55tsrPR4lC2nGads25/HGrMgJ+dqIBkDXPAIwD+4AbM/q33783I/954PEU/y8Sff7TLL3VTwHprWdrjJipsSW/zhCTGadoJjei+IsGQNYyQmlV0f9W4PrMAGzBW/56MfKfBp5I8b8HeBEL/nrxmVpse7Y2ELU1VwE7iQuansnPr7RwLlb/HZo50QDIWm1cExn930S0/ZVZ/1b/rz8lQpwCfknM9v8SzZAfxX/9xP5cpnqEyKptSvF/PXALMVDrGPAAUbT5PEtrNxbbhL82FH7OogGQjm1iJUKZJFr+XkfUAVj53zuU8+JfElf6fiVFQ/HvLeEfWSbq35yC/zrgrvy6PQX/QJqDH2cm4FR+zuWYZ7kBTi2zAqIBkE5tYiX630/c9ndNmgENQG+J/8NEm9+9wEuV+Fvtv/aCX75fv0Yq4d9EHKftJ1L+rwXeSByv7cmswFxmBXamEfglcbTzClEbcKYtI7DQZgicKCgaALlk8R8jzvuvB95MHAOUkb+LmoB1pZz5l2r/exT/dYvu25+bYpBHaS7N2gzsAK5II31dvq4kimq35rM1kp/dpnz2XpXP3sNEcedTxCTHI2kE6m6BxTYjsJL4awpEAyDn3OzKGeU+4mzyutzE2geWyPqI/zzwLDHd7z4s+Ovms9BueNuH99SC357i355R/OUZ8V+bX/cSx2mb8jmrJ2qO5s/L8dte4AbgUBqAJ9IMHCS6PGozMFuZgXYjWMzByCpMgogGYIjFv2w+VwFvINKTE1j4t96Ujf1wCv+9WPC3FhH/aNvzMVKJ9Aaa1P62FOz9+fWyjPr3ECn97fl7JyrDMLKMqV5MYzCaf345NriWmMT5cr6eTyPwYvU6QtQRTFXrojYFiyv8G107ogEY8g2vbEQTuYG9iTgCKK1/Rv/rH/kfJYr9Pp0R4VS1wUtnn4U6uh/L52I8o/udVYR/FU06fx+wK3/PZPXfjFSiXxcHrmQ62jsGylHCrvx/zWXUf4poHTycWaEn8/VUGoRSNzBVraEFswCiAZCakUr8txFVyW+lOfu3+G/9xf8w8HXgo8BDin/XjcBIPg9FfLdnNH8FcSx2RYr/gTQEmyrBZ5lnZuQ8mYb27y+2/Tej+b2J6jPfletjjjiuO5qZgMeBnwOPAE8TRwgnq8yAw6FEAyBnmYCNGWG8NaP/SRz80wvi/wrwNaLo74GM6iz26774byEK+C4nivLKWf41NKn9zTQp+xHOfcUvF2CkW6v8tZJdmMjndXf+fa8mCkV/SnQTHKSpGZjGYyPRALjZ0aQ5J3JTuw14G5HSNPpfX/Gfzcj/q0Sv/88zkptz8+7as1DGX5de/WuIQVjXEuf6l+dzsjGj/lLEt9Jz0urw33Gl75fswBjNoKEdNLUH4/l7yjyBWT9y0QAM72ZX/3iUKDa6CXgnTeW/t/6tn/jPEOe6XyWm/P2Spg/cM9zuiX+Zz3+AmNJ3M3Ektj8FdWtG2mPnEf/WGj/LxQSU7MXW/PuNVsJ/hqUthA4QEg3AkFMKjfYDd6QJ2Kb4rxslOnsS+Bzw98CjuXGvNAlOOmOGy7OwjTgCu4O4BOvy/N6GfI2z9BrfIqKtHvi3lL9DmdtRWgmPE/UBLxNZpLpt0HHCogEYQsrAki0Z5bwljUDdmyxrQ2nVmgYeAz6V4v8MFvythfiXTNgm4vz8duDWzASUYT0lom6P+lvrEPmfz9SXPbQcZdxAFAQ+SdQCTGvwRQMwvJteiRZK4d+dGfVsokkbukGsHQtED/cDxHjfr9L0+Sv+3X8OivgfSPG/g7gHYwtLa2FalcCuV9p/tf++ktHYShQx3kRMFjyYWQCRnsUItPsbxBhN298biapme/7XnvmMyB4A/gdxq9/zOOGvW+u+XfzLrP5dRDvd24jiv5L2r8/6lxve04vPS21WJohiwKvTCGzJf5PPuWgAhngTnCDON28lWpwm3BTWJfKfI3q3PwV8g6j8N/Jfm+egTNzbSRT93U2c+29jadp/JWPc6oN/40j+G/emCdheZTXweRcNwHBsdu3v72Rudm+qon/f97UV/3Lm/wliyt/LLB3WogHonOFtn/RX2uX2EBmw9xHp//1V5L/cM9Qv92LUf9/xFP6riAFfE1U2wzUmPYc1AN3ZCOrN7zLixrGrc8MzElh78X8wI/8vEmn/9klt0jnjW6//UiC3j7jz4t1EHcwVNHUwg5ANK//eRaLep8wy2Ex0BrS3EYpoAIZgU9xAUxi0w+h/zcV/jqjKLtX+zyn+ayKExfxuSbG/BXgHMf3yCiIrNs5gHYXVpr/cJ7CVuEa6pfiLBmC4NsLS+ncDzdm/4r+24v9SRv33pviX8ay4GXc8+i9rvlT6byeGXd1GpPxvJNL+JfIfVEYr47OLuDRIRAMwJJQzv3Ei9XljbgQO/VkbFlP8jwH/DNyTWYAZnO7XLfEvwl/a4a4CXpvC/5YqGq7P/AexELZkATYRxYB7aAoB7TQRDcCQCFCpet5LnAVuwMr/tXrvF4iJfg8A9xET/iz4647YtV/qcxnNsKs3ED3++4hz8dE2E9wa4PdkNDMgO2iOOkQ0AEOyMZZNcS9L+/6l+8wS6f5vAv9ODGMx7d8doSt1LvuJVP8dxFz/q2guyClHX6u5xW9QTGi59XMzzSwAEQ3AEBmAyYx+tuLZ/1pQrvU9CnyfSP+/RBwHmH7t7PqGpu/9KuA/Ae8nbvMrV/fWM/z7paWvk+aodEBMuGREAzB8m+NGIgW40QhgTcR/ATgF/AL4J2Loz1Ql/lZhd07cyvq+GvgD4D8T6f4xend2/1pF/+VVrgweddmIBmD4MgCbaCadDdMmuB6b7kKK/ZMp/j8h+q/nfHu6Iv6biDG+vw98MMV/0Nr6OvF+TeARgGgAhvJ93Uqcg064AXQ98p8i2q2+DnyLGPYzXf26dEb8S3Hr9cCHgQ8QFf6K/9nvV8kA+N6IBmDINspyAdBOrALuduQ/TVzn+zXgy0TV/2mWnvub+u+M+G/MyP9PgT8kaly82Gp5yjyE8v64BkUDMASUEajb8Uawbgk/lfi/DHyXmPH/CFEHMF8ZADfeSxP/sqYniIK/3wN+txJ/C1xXNgATWAQoGoCh2zTLpSCb3SC7wjwx2OeFFP/7iHn/x2kG/ij8nYv+J4hz/j8iiv4OKP4rGtPyvpUuifpCIBENwBBsmhuJ6X+TWAXcSeoz/6eJXv+vAPcT7X8zmPrvVNRfIv9xYpjVHwAfyizAuOK/qgzARpbWAHgUIBqAAd88ywyA7fm1fvCNAi4t6i9T/p4C/iEj/4eAE8QAIMW/c5S0/07gvWkArsaq9gt9/6wBEg3AEBmAkgHYxtILgNwELo6Szp8npvo9UUX+DxFpf2/46/w6HiU6We4kzv2vxXqWc63Req2W97DUAPh+iQZgCDbN4vw3Z+S0wYf/kjfW+RT4V4Cfpfh/N43AyWUif6P/zkSvk8CbgT8Bbs21bNp/eeFfaT8YwzHgogEYushpB3EE4BCgS9tc54iWvmeA7wH/SFzy83J+f5al09fk4o1rmWFfUtfXA38MvB3HWV+MGagDAteoaACGhNGM/rfl+1s2AE3AhUf+J1Lwvw58u4r6Z9IcuKF2NuovlevXEBX/70ojaxX7xa/hWdepaAAGP4oqr/E0AFvTDCj+F8ZCivsR4F+Avwd+BLxI9P3PcfbVvm6wly7+ZXrl64kRv79N3GZpu9/q94B6Pc4RBavTvjWiARgeNgF7iCFARk4XxnxumM8S6f7PE5f7tFf5K/yXLlaFMrBmN/BO4mKftxLHWIr/6kW/PfqfzXV7BsdRiwZgaCKpyTQAmxiua1AvNepfTPF/JKP+LwGPET3/88uIvuJ/6eJVbvW7DHgfUfB3c7V25eJMQJlVcYyYTOl11KIBGJINdSvNHQBGT+dnsRL/h4G/I2b6P1eJf/37FKbOGNUWcd5/FZHu/yBwI1b7X6oJWGwzAFOKv2gABvvhL19HiQmAu6r3VsE6t/iX4T4/Az6R4v8STW//wjL/jVzaei3i/2riVr/foxny4+TKS2c+I/8jaQA8AhANwBBsrHULoOf/qzMAU8CPgf8F/BPR4jfP0rS/dM6olhG1VxKV/h/KH3ve33lTe4zIbLmORQMwBA9+qaTeqPifl4WM8h/KyP+bwGGW9vZLZ6ln+/8OUe1/OQ6r6ZTBar+pcgrbVUUDMBQPfxn9qQE4P3NEL/+jwMeJPn/Fv7vrswz4OQD8J6Lg7xqWXlYjnXmvSwbgpAZANADDE11tII4ANAArU1r9fpGR/71Ej/8cVkt3Q4zqyH8n8JvAfyFm+yv+nafMADhOtAHOVd8X0QAMcAZgY2YALABcnpL2fxj4CHGhz4s01/hKd8R/lJhLcSfwhxn5W/DXPeaI838zANLzUat07r2czAzAhG/HspHRPNHe9/kVxN+NsvMmYDTX5S3Emf8bMvJX/LvHNHCI5qZKM1tiBmCAI/9yvrqfKKryfT078p8j2vvuyVcRf6v9Ox/11+K/Ebghxf9umhHVZqe6Y3LniHqWp4CjNEcAGlwxAzDA7+M24Caalio32LPF/yvA53JznDEy6pr4l5+PETMp3gn8KjGh0rXZvXW+QPT//5w45jrpGhcNwOBvvOPEIJXbcpN1g202xflK/D9JtP1NuTF2fU2O0dzsdydR/T/u2uxa5F+m//0S+A7wNHEU4DqXnsVUdWdM1K6MsG4DNuMQIGiq/Z8hKv0/S8z5P41p/26L/2g+27uBNwGvwc6Ubov/aeA/iLbW7xLn/65z0QAMuPhvIK5QfS+wD1OsVNHQ/cBnMvp/Lg1B2RTdGDsn+OVrq4r+txFn/2+mudYX12ZX1voZ4IfENMtvA6/QXFvtOhcNwABuuiXS2pPR/w2YYi0b4gyRCv1b4GvEEcCc4r9m0f8m4AriWt8biS4A+/27t9YfAj5KjLI+gjMtRAMw8BvtCJHuv5Wort6Gqf/S5/8o8DHgq8Rsfwv+uhv912tyA5GJuh24K43ABNb7dJpyj0W5wfJbNFX/8749ogEY7I13A3A98IH8Osx91XUR1MPEhL8vsfRWP+mO+Ndp/0ki3X878GvA62gGUxn9d9boTgEP0Ay0eplmlLWIBmBAKZPVdgHvzihryxBH/7X4/5wogvoy0edfNsSWG2NXo/4i/vuJM//3AW8kRv9OtJkFuTTmM8p/hDjiqq+vLs+CiAZggA3AGHG2+i6ivWqY38f6HPRjy4i/Z/7dMwJlLW4CLiPO/N9DHEvtJrJUFqV2dq3PES1+n6E54ppznYsGYDg23VZGVm8nxqoO8/lqEf/HMvK/l6VpfzfE7kT9RfzHiTqU/USv/68TI3/3pykYweK/Tkb+s8DjwKeBL7jWRQMwXMJfiqxuIgr/dg2x+C9W0dCnOPvM3w2xO+I/QjN6eitwVUb87yN6/ncRPf+Kf+fX+mNEtf89wLM4ylo0AEOzCZd0676M/m9geNOr5WKfw0Sb373A84r/mq3BDcB24LqM/O8islG7aTJSin9nKGn/Z4lhVl9k6UwLEQ3AkLCVpu1v55BusnXR348zGnoSx552M/ov/f0TRMp/H1Hhfxdx7n81zS2Uo4p/x5jPKP9p4g6Lzxj5iwZguCjR1Dhx0c+7gNcyvEN/yrn/U0QR1C9xtn83xX+kEv/txGz/W6uofx/RATBu5N8V8X+YuMPiHpr5/hb8iQZgwDff9gd8AngVUf2/leFs+yvR/yngp8Ts83LjGW6KXTMA47nmriGOn96RJnQ3Uew3qvh33OTOpcn9BFHw9zxNlktkYKJbOb/olUErO4lU6zAP/Sln/w/RtEAZ/XfHgJZ1twm4PCP/O4n6E8W/e+I/S5zzfx64L8V/RqMrZgCGlzJjfVjb/harzfElIh16yoioK1F/+XFZcweIwT5vy8i/VPqP4iU/nRb/0tb6WeLcv6T9PfMXDcCQbsqtSgSHeRNYTANwiLjxbNbl0RXxr1v9dhNn/W8nCv9K5D+GGbxOUvr8HyLG+96XWYAZTa5oAIQ2IzCsTBNHAEfdGLtqOMeJEdOvycj/jcS0v804279b4v8kUfD3JeAg3mMhGgBJRom068QQb74LwDGiOOowXn7Sjei/Pve/KiP/txEFqJtpqv3r/04zcGniPw08keL/95X41wbXdS4agCHemMeJNqwNDG/qdZ4o/Hs8jYDnop1bY6028T8A3Ea0+12V2YBxzi72U/wvzdDOEhf7fIIY8vMMXl8tGgBZISobG8KNt70A8AWi93/ejbIj4l+q+EuWaS9wM9Hud90ykb/C3xnxnycG+3zmHJG/iAZgyKP/enMexvPX8u+dJm76O+RG2bXIfy9xpe97idn+O9rWnMLfGUM7m4L/uYz8D+I0S9EAuDGv8PMyg32YZwCcISqjj7P0ul+5OFNZ3+q3lSjyezPwa8SI3/14sU83Iv9yidVniXP/J3G8r2gAZAXKJr2h2oiH8QjgVGYATi8T/btxXrj4j+a62kbM878NeGdG/nsU/44zn6/niCt9P0kUtCr+ogGQ875XE0OYAVisvp5kafW/G+bFGYGS8t+Q4n8tUe1fev330GSbFP/ORf5liuV9LB3y41GWaADknIwynB0ArWrzPAocwfG/l/Jelit9J4mJfjdU4v8aotNknGbEr3RG/GeIAtavAB8n2v7qCX+aLNEAyFmbQb1pjzG8VwCXCYDH0wAsJ24aguXfl+XE/wAx4e9u4HaWtvqNKP4dFf85otr/74lz/4dpbrCs17iIBkCkbWMsBuAEUQjohnlxRqBkkXYTbX7vJs79L6eZ8Kf4d3btztNU+5eCvzN45i+iAZBVb6TTxBFA+/Q/06erj/7LMKnXEsV+twNXsHS8r+9l5yL/2Yz8v0AM+nmcs1v9NAGiARA5h/gvEJX/rxBnqYsr/D5ZWfzHiFa/VxPT/W4HriSOA8axz7+TlNn+jwOfIq71faoSf4v+RDQAcgEb6snMAMwpUqsS/lr8y7W+lwO3Emn/K2gmSyr+nY38S9r/M/lyvK/IMnjWKKvJAMwR5//HjZ4u2AyUa313AjcBdxJtf1tYeqWv4t858X+ZuNHvCzRX+s67dkXMAMiFbailheoIcQHQHM4AOFfkX38t46N3EkV/7yKu9d1DU+2v8Hdurc5l5H8PTavfFJ75i2gA5KI31jPEBMDjlQGQ5SP3esTvRqLi/ybgPUTqfz/NPAnFv7OR/7PEhL/PAI+ytM9fRDQAskpKlD+fwv8icQxgGvXcZqBu99sF3JiR/x3ErH/H+3ZH/F/KyP/TwGOc3ecvIhoAucDNdYYYAPQ8cReAm+rK4j/C2b3+7yHO/a+mudZX4e/c+pxLc3of0edfR/4Y/YtoAOTiMgALGUm9lK9plj//H8ZNtv0639Lqt5k447+ZuNXvTpYO+rHiv3PiP5vG9EtEn/9DNAV/iv/6PxvDvkdoAKSvxb8YgCMsHQE87A9za5mofyJF/grg9cCvElf6Xk70+lvx37m1WY6mDgFfJgr+ynhfxb+3hL/91/xcNAB9v/kMy8O8mBHVaSyoWu79Ga2i/r3EZT63Etf53pjfm8Qpf90wp68AXyfS/g8Thap2qPTOs9FqE30/Fw3AQGw+w+hiS6TbajMHw7q51Wf9+4grfG8lWvxeQxwBbMmsgOLfOeo+/38A/jfwc6I2xT7/9Y/6W23PR8l4lc+mvDQCGoC+3XwWh+zh3kCMsJ2kuZ9+mDe6MtN/MzHW925irv8NKfxlut8otvp1+vlbAA4DXwU+Ctxfib+isnaRfR0EtNpeZfbFtnwWFonjw5NEFrFVmQA/Mw1A30X/wxbpbsood3c+2MNsAIr47wbeDLyPmOtfz/Rvz5SgCbhkSgR5DPgmceZfi/8wPp9rve7bDcAozRHYeAYKm4nW1yuJ66135ef2HPAg0Z55hGYss9kADUDfiP+wnf+Xh7zcXX9VuvpD1Uaw2BYNDPomOEEU9b0f+AAx4GcbSwv8Rqo1o/B3JvIvaf9vAh8BfpLiP+fb01XK1dSlyHVLmt89wI58bc3vl187QMy72J3/DcT8kMeA7wPfIbo1TtDcLOrRjQagL8R/2ExAiXj3ESnu/cS0tZnqvWgN8L+/3ggncnP7Q+BPib7+CVYe6qP4d0b8Z4nLfL4EfDYjydNG/l1Z74ttkf5YrvF9xBXWt+bXVxHXWm/JyH+i+r3l+Kte//sygLgl/4x7gH8mWotn2vZaP1MNQM8agWHcFEbyQb86o98HMvoapn//hjQ/HwD+mLjMZwzP+Lv9vM0Rff6fI6r9nySq/T3z717EX76O5XP/WmKY1dvzxztT6FvnMb6tZf7sy/LPuiz3km9kZqAu4lxkuIuMNQA9HI0MYxFgXe1+VW4K5VKglSKIQdoQN2TE83vAh4gq/3Gs7O/2szZHnB1/PsX/caKIzFkU3X/eJ9Pwvx34DaK7Zfcy6/5Csl4lKzCZmYB9xLyMLwI/JIo7p/FYRwPQo9HIAsPbajSWzv8a4tzvhRTHQT0SqauZLwc+CPxJGiDb+rrLPJH2f4q4zveTGSXOGPl3ba0XgR4jUvu3A38EvI049pqgMwWtJWO2KQ3GHuA64F7gH4FHWNrVYW2ABqDnIpNh3CBKN8DeNACjAxz117UPe4DfzM3w1VUUo/h3T/zniTP/zxAX+zzJyiOo5dKFv+jAeD7bdwP/lRhhvYXOH3PVRwdbM7uwN4OLzwL/ThQIzq0QiJ3r56IBWNMHZ5gMQIkOtgywCNbFT7uA9xJp/2toKqKle+a6XOxzD3Hu/zRNwekCng13Y72XCv8rgHcT2a5biZa+1ho8a+X//dtpuP+eOBJ4gWa08+IyGQHNgAagq9QV7vXGM6wLbTwNwK58aE8P0CZYf9ajGZm8C/gz4pxyQvHv6nMGkfZ/libt/0QKwJzPXteCmFEis3ddGt3fIjJdm9bQ5Jds2y7i/oxXAz/I1y+IToEz+ZqlKRRcaDMGI8usEdeLBqBjm9Qwn0mN5L99e7r1zUSabr7Po7LlbvTbCLwhN8RbcjO02r+7z9Y8UfD3qXw9iQVh3Y68y1q/Dvhzosh1L0tH+K7l/tIisos3EoOEbk8D8ABRAPoMcf/DqTSGxRwulxlS+DUAXdmk6v73YRr0Uv6tW4nhN1cQE73mKlPU7w9dSf1fBvw6kQbdRFPvIJ2nHu97L3Hu3y7+buadN7xF/K9O4f+dSvxH1/HvVo4kthEth5enGX+KKBB8hMgSvUAMJDtFc0nZXFuQ5rpZBaPj4+NGNueODKFJC78pBXBySKPCkq47lhHbSZozulYff85l0M9O4Fdoiv7GjPy7Rtm0XwS+Qsz2fxT7/Lv9/I4Rra1XA3+Qr6vyuR7tkb9jPXlzK9EyeIBox92bmYKxtn2nPiZyCqcGoGMGoK6Cv4E4E+5GdWy/vB8bifO6U+nGz9B/M71bnH25z7aM+j9EzPmfxIr/bkb+s0SR3+eBvyPGw/bjWuqXtV7Ev0T+HwT+M1Hg2ms1LnU2oMzi2Ex0KeyhuWa7/PpyNQGiAeiYASi34l2VBmD3EEeHo0QtwG7iTO55muIc+uA9ab++dDzN3bXA7xI3++2hOR7z+eh85D+f5vGTNEN+SuQvnV/rRfw3A9cT46w/mPvZRI8HM/X1wuNpYDbRjB2GOJqdyX1orm0daSY1AB3JAIyl6N1EpKOGbSBMbYZKm9we4jjgJeIsbqGPPtv6kpO9xIjS9/fJptjPkX8p+PsMUfD3FFb7d9uwl3P124jOlvcThXa9vM7b9+D2/biO/KeJrqQpmoFR9Vhh0QBcdJRYfl4mw11HpNCGNUVcD8rZTxQETgEHM4rrF2NXzhh3AW8liqFuzs/Vs//uiP8M0d73CWLIT2n1G9YJm2v1nG4nMlv/PY3uPpoz/1YfPK/LGYE67T9L1COdomkXdHCUBqCjD1JJF19GpIt3DrFQ1FmRvUS17jHiTHe27cFr9cjfd7nIfycxiex3iLGnO3DUb7fEf46o8P87YuLbkzRZIzfq7j2f23Jt/w1R4Lqlj/etOqJfqNbVGaIt+XgagdIZIBqAjolHyQJsJy6EqWdkD/N7WO4J2E1UdL/I0nRur0X+5drSHRnx/xZx6ckBos6jbJ7SGUp0/0IK/6eJtP+MUX/XxX8rMdL3L4F3pPiP9vG/qzYCpTV7PgX/ZAYhR7CTRAPQQUbaHqwJ4pz4GhwS06pMwJ4U0VPAy0RqtxfScPW5YSn420tU/H8go6JXEcc7zvrvfORfJvx9nkj9P9Em/m7SnRf/8TTldwN/nQZ3W5/uVa0V9uTFth9PpQF4Oc3ArGtLA9CNxVjE7gaaYwCG3ASUtPp+oj5imij0OsPZxwHLvTqRnVnuNVJlbsaJKuhXZTT0u8BdRA3Dxur3+jx0VvyfTOH/FFHt761+3QtUSoCymxhl/Te5xrfQ++f9qzEBy11FXAK0eeII4AXgKEvrAHymNQAdEZkidNuJdpoDKSxWjDdCuzvflyNpAqZX8RC2LvJ1vg2jPu/fRhRwvotI+785MwEbFP+uiP88URj66RT/p/FsttsmvBzHvZu40e82mn751gD8G89lfhYy8n+WpV1JGk0NQMcMQFlsZZjG1TTHAMOcBWjPBOwiKo2PECM7pzj7cqVuZwDK/eab8+9ySwr/+4DXETUAGzDt32kWiRqQF4iLfT6O433XYn8azUj/V4kz/7fm2h8doLXdOse/H5rM47NEW6AGQAPQ0UVXZwJ2EnUAO1JozAI0Bqkck1yRm/6htkzASPVazgysJq1f/7j+80q6f1OVqXkPUel/d35mW1jaA+3n1rnIf5Yo8vtciv+jVeTvZtz5oKSI/+aM+P87UfW/mcHtUlppnyhZpyeJegDX3HnwMqCLi26O58b2KNEWOGEW4CwTsIm4O2FTCu5XWHrH90j10C60icjiebIMrWW+V5uPLTR1Gm8H7iAGn2xlaeeGn1XnKLP9nyHS/p8lCv4U/+4+Z6NEmv9G4MO51icZ/E6W2gSUGS3biWO9kvkQDUBHxb8Mn5jKje4XGWFuy6iz/W75YabcNf5a4nKdXcCPKxNQ3qMZIl031/aqRaNO6Y/lez1WRTgTRDp/Y34WV2Sk//o0Abvy18c0al2L/Eva/0tExf+T9M90yH4V/3LE9XriDotfTZM7TNnI0UrLJomMbF330M/XlWsAekT46+ETrRStw8D9aQD2pcBMKCzLmoAiwncRcwKmKoE/QxTvnKGZ5DVFM9GLyuFPZnS/qRL8UpOxpTIAu/K1tU34W4p/V8S/tPrdQ1T8P44T/rop/KQJ3gK8BfjTFP/dQxD5tgdZi1WAUG4PHNbbWjUAa2QC5lO0ngB+mgK3DWsBVjIBG4ijkr007Tkl1T9Pc4lHfanHbP64/BnlIpCJKgNQbgMbbXuNVF9N93c/8n+aSPl/FngM0/7dFL8idtuIQr8/J8b8bq/W/DC+J6VFewP9MeZYA9CnJqCI1gxxG95DuemVjgDFZnkTUPfjt7+v7Xd5L3L2EKH2AkBW8dWJft0V/wWi5epLxOU+5cy/1yZBDorQjbSJ/38hBlkNq/gv9x6NL7PHiAag42ZgLrMATwG/JGbKb8sH0TqAsxmp3rtzva+s8PtaK/yYc/w+6Z74zxLHOV+iGfIz1Rb5awI6K/7jRIr7LqLP/+0p/l5e1bxPY74fGoC1yAKUaygPpQF4hqWDgeTCBbr9XE+B7z3Kkc1TRLFfSfufoTnWUfg7+6zUN1feRaT970wzYMaxea9KBmDMPfjCojK5MBNQvs7nxvcckf48iWefnXyYOzk2WDoT+c/nev80cbPfo5X4G/V3T/z3ElMs/5Lo89/iM7GqfUM0AF0xASULMJtZgMeJyXeOOpVBFv8XgS8Sg36eYWnBn+LfeUEr433fA/wFcDtNn7sFxysbANEArIkJKIOBHiNaoZxBLYO41ucy8v9cRv7tZ/4agM4KWenz30YU+v0F0fLX7xf7dFP4a9O03MAw0QB0JTJqPwZwM5RBWt9zaW4/DXyESPuXW/3s8++O+I+k+N8B/BkxVXMSC9xWMqitNuPke6QBWNNN8jAx/ew4HgPI4Kzr+Vzb9xHV/o9m5D/n29P1yP92otr/dmIGhuNtlw+s6ml/Y0TNhO+VBmBNFmNJj54g0qIvGhXJAEX+zxPV/h8DHmHpEZdZrs7vx+VWv7cBf0NM+NumoK1oBBZXMFBq2yqwDbBzi3GKuInqIFEYuMG3Rfpc/J8hrvT9BEtv9ZPuiv9bgL8iJvxtUcwuiPYJoKIB6Lr4l1TpMaIjYBYvBpL+jaoWgJeJIT8fJzJbtfgb+XeOViVcm4iLff6Y6PffjJX+F/I+evnPRbhOufQNk9wcTxPnpVN4DCD9uZ7n0sR+lTjzb7/S182186JVxP+mFP/30Iz3VfzPbZxqwa/bs+3EMgOw5pwhZqOfcvFJn1Hf6vdVIu3/EE3Bn4a28+JV0v6TwM3ErX6/SQz9UfxXfu+WGxNeBH+G5YtU3Y81AF2NnEr0dIwoCKyjJR9k6WXmaVr9PkX0+j9ebaRunp0X/1Gaav83AR8G3ktzpa/Z2Qs3A8UAnMKJrBqAddpITxBHAUZM0k/i/xwx17/c6jflJto1ysU+u4B3AH9EVP3vppkBIBeWBShr+TSRidW4agDWLPovKaiFNADHcgGOG/1LD1PS/k9l1P/pSvzLenb9dla46tn+7yWu9L2FZryvXJwZKGf/Z6oMgHUAGoA1NwOngKM056btd9SL9Ir4z6Xgf5zo9W+f7Y8baMdEqo7896T4/2WKfxlc4x5x8VmAcgR7Kk3A/HmyBYKppm4YgCliGuCMb4f08DqdJ4b8fI7o9a/FX7ojWGNE2v9dxJn/zcS8EMX/0oxVuwGYwmFVZgDW0QAcJc6iSiuPSC9F/rPACxn1f5Y4ApjBM/9uiVRJ++8Bfp2o9n8jjvft9N5bDECZVikagDVdgIu5+A4RlwLN01xM4VAgWW9Kwd8TGfV/mqj2V/y7F52OptDvB34rxf91RN+/GdjO7r8zGXh5I6sGYM0XX3ngZ4lhQMdzs53IX/dhl/WO/OeJUdWfSfF/ymipq5TI/0CK/58Qw34mDAY6vv+Wvfd0frWGZZULVDqbAZgHjgCvpCM18pdeEP85mvG+XwCeNvLv6r5aLqXZBfwa8J+BG/HMv5vMs3RwletaA7BmlDT/XBqAl3IxWogi6y3+s0Sf/xeAv2PpbP9F12jHnv/6AppRYCvR5/8nxIz/je65XXvvF3K/PZXrXVaBRwCdzwAsEun/l3EgkPRG5P80Ue3/eeBhmiE/rs3umICxFP/bU/zfUEX+0p29twwBWm4KoOZWA7BmzBN9qIeIoUBusrKe4v8C8EWagj8n/HWPkvbfDtxGDPm5g5j1r/h3f72fzD13FrNaGoB1ZLoyAG62sh4mdI7o8/8CcbHPY3irXzcj/1FiyM9u4J1Etf9biVn/pv27G/2X9uuXiNorxwBrANbVic7kQjzC2bdSiXR7/c0Sg30+T1zu8xhLx/tKZ8W/7vP/NeAvsM9/rQ3vMeIyqyPYBbBqdKadd6Ok6J8gagFMR8laiv9CRkJfSvFvL/iz+ryz+2d9sU+J/G9R/NfcABxOA3ASpwCaAeiBTfg0zUhgF6KsxbqbJ46e7kvxf4Kl431dh52P/sts//cRBX9vwmr/td5rp4lal+eJ+iuzXBqAdaVkAA7lglw0+pIub4Ql7X8fcbnPQ7kxzrkhdlz0S/S/gaUT/m5K8XdfXdvo/0Sa3RdojrrKZ6Xp1QCsGfW1lFNEHcAZF6GskfiXW/2erCIh117nGUmhvxJ4P3Gxz2uN/Ndlry1ZryeJ83+LXDUAPbEpTxNHABoA6Wb0U1r9vkD0+ren/aWz0f9o7puXAR8A/hi4IbMBiv/am4BpYsjVM8Sxqx0AGoCeWJhzxK2Ax7EVULoX+R8k+vzrM/+Fah1K58S/9PnvoUn7v4aoA/B4b+332PncXx/n7PS/618DsK6Lc5Y4mzrJ0iIsNwq51LVFrq9nM+r/NNHq52z/7gg/lfjvAH41I/8i/lb7r/36L+3WL+Xar/v/PQLQAKzrAi3u9Ey60vbNRORSI5+XgXsr8Tft3z3qCX930dzqN45p//V6Bkqn1bM06X/nXGgAesqhzrK0DdAMgFwKpdXvJeDLwCdphvx49tmd6H8kI/xtwN3AXxMz/jcZ+a/b3rqY++ph4FGi/W8G2101AD3mUM8QxwBuztIJ8Z/Nze5e4la/B3ONmfbvnviPpfi/A/hvwJ2K/7p+JsUEnyRqXh5k6dXrPgcXgOmr7ixSqkV6kLihysUpl2Io54mi0m9m5P8gTdGT66p7kf9m4Fai4O924mIf9831DaymiKK/nwGPnCPI8rnQAKzLIi2vk8RAludYOp9a5EKj/zmi2vmfWDrb32Ol7kX+W4A3E33+d6X4t3y/19UEzxJz/x8E/oOl0/8WVwjGRAOwJgu0/lqc6i+BbxPDKkzVysVGPaeAX+R6Op1ryZnnnRX+Wvy3Elf6/hXwXqL6f1RRWdegqkz9exj4bj4Pr6QpWGh7HnwmNADrZgIWqqjteeBrwD+nc9UEyMVsfIdy43vFNdQV8S9fx4CdGfH/DXG73y7Ff9331Pk0vk+l+P+IKIadOsfz4DOiAVhX6izAF4Cf0gxqcXHKatdQ6Xc+yNnDThSlzu2FEyn2v0Jc6ftOovVvFIv+1vsZmCOq/n8C/IBo/ztDc9eF1/9eBHYBrI1zPQ58n7g45AAxQGTCt0hWuY7OAE8TtSTTbnIdj/7LeN/dwK8D/4W41W9zGgNN1vqt/foI7CEik1oK/2YVfjMAvb6Ai3s9AnyduKf9RZpzK5FzMZ9r57HMAswa8XRU/EeIgT67iXT/XxFn/1sU/56J/meJqv8fEJX/h4ms2EK1x4oGoOdNwIvAPUQl9xE8CpDVrZvDxLSzEzjrvBvivwN4OzHh72YiO6f49070f5oY+POTNMFl6qVdMBqAvlnM87lwHwE+QxSxTOle5RwCRUY6B/NV2p1cM50R/zLb/1eAPyf6/b3Vr7cMwBxRAHs/MfindMAsaoQ1AP3GAjEb4MfEDPcHc4E7w11W2gRP58Z3kKXjTuXixb+Vkf9O4F00E/62YrV/r6x7cm88SXS//EcagfYLrxT/S8AiwLVd1CVldZwoZrmGKAzcX0UlInUEdAx4kpgCOIs9zp2O/P8CeCuO9+018S/dLwdT/B9fJvr3OTAD0Jebeklr/QPwnTQE9nZLOwtErcjzRBW0qf9LNwBlvO/tRLX/WxT/nlz3CzRDf36a++Wc4q8BGJQFPpOL+1OZDdAESLtRnCcKR19kadWzXLz4bwRuIWb7v41I+7sP9ta6r6P/HxMFgCfxUrWO4xHA+ixyaCZb/TA3pR0014yWDUuGmxli4Mkhzm7/k9WJfnmORokCv+uADxHp/yL+Pmu9tT+WWqlHgQeAl9sMsM+AGYCBWOjlxsB/J44CXslF7oYki0SXyIs06X83vgs3AFSR/zXAHwLvIyb8Kf69FxiVI9JjaQCex1svzQAM4GJv0dxudYQ453oW2JMbk+bMNXKibQOUC4/+y5n/G4APAr9JTOMc9RnrSfEv7dIvE3P/j9CM+xUNwMCZgHLe9QxR7X0j0aLktaPDvTbK4Kjncn0stq0bo6Hzi/84MdHvNuCviWE/OxT/nl3zxQCcphl9XSr/pQv4EPTGwi9nXs9iulfis5/NDfBQtQG6JlYn/mXCX32l77uIcb+Kf29G/9BkRI/m2j+CtS8agCFhihhzeUzHO/QbYqkNaR//a0ZodeI/Bmwjhvv8OXB3ZgKctdHbQdB87oOHidn/dkZ1GY8AeoN5Yszrc2kCrswIxs1qeA3ASzS3ntn7fH7hLwFNudL3HUSf/x1pBiz46+0MQDkKPZbG9xkiGzrf9nv9DDUAA7X4y3nuDHHmW4q+Jl3wQxsJTRPjf5+gOf939vnqxH8/8O4U/zfTDPnxOept8S9n/y8SxX8vsbT639oXDcBAU1pfXspswKIGYGgNwNGM/sv1v3Juypn/PqLK/8PEsJ+Nin/Pi3/JeM0Qx14vELVQx/DK9DV5cKR3Nv4TxDHAMRf+0K6DOSIL9CBxFuoZ6Lmj/yL+u4FfB/4r8MaM/McU/55f72XNn0nD+3gagBP5fVz/GoBhoBiAJ4k0mGMvh3MzPJ3R/6M4//9cwl96/CdobvX7M6Lf39n+/RH9L1Tif4hI/T+WWYDTmt/u4xFA7zwMi8TZ7yFiCMacb83QrYMy+/9nmQWYdRNcVvypIv+dwF3AnwA3pyEw6u99yrqeycDnxbbof2aZte9zoAEY6AzAHHH++wrN1a8yHJF/mQXxYBqAI5rAFSniv4OY6f9nxJW+G438+yLYqU3AdO53TxGV/y8Tma+5tudDuvQgSe+IQDEAB/MhKMZABjuiLZHQC8TtZ0/lxlgPQHETXNrnvwP4VeBviFv9tiv+fSH+dc//dO53TxFHXk+k8Z3C8b8agCF8QEoU+GQ6YR+A4aEYgKdzDZj6Xyr8RfxHib7+t2XkfxvRMmu1f38Y3Xrefyl6/gWR+TqY35uu1r8GWAMwNJRhGI8Q12CewhTYsJlAP+uV96pRYrzvW4lWv9uItL9Hmf2TAVggjjdPpeA/QBx5leh/mqYA2mehy4yOj4/rmtffGbc/KNP59UpgbxXd+FkN9uY4RxRBPU4zBW1xhXUyTM9HGfKzMyP/vyDO/rcb+ffVGi91TieI8/6fAN/NDEA5+5/VAGgAht0IzBM94GeAy4grgseHXAgGXfxbKXKLxBHQodwI54f4eahb/XYRM/3/Kr+W8b5mMXufUssynyL/NFHr8t2M/l8k2v5W6nrRCGgAhk4UponBGNPANbkBOs98cIWuiN0mogbgaeIylLkhfl9GaSb8lfG+dwKbibS/4t8/+1k5938Z+Cnwvfxai/8CnvtrABSE//MQlBsCNwCvIW400wQM9mc/nuL2MlEgdYamGHRxiN6H0uq3H/ht4la/N1Xi7zPQP+JfOpyOAw8B3wF+RMy6OFmJ/4JRvwZAlj4AZ1IMtgNXpRmwHmAwRY+MejfmhvkUcRQw2xYZtQb8fahn+3+ASPu/Hi/26VfKbafPAP8K/DNxzFXEf96oXwMgK7vnk8SwjF3AFSkQmoDBNQHj+RmX2einq+ioNcAmoD3t/xsZ+b+eqANQ/PtzDyvzTX4GfIso+jtGdDwtKPoaADm3IJR7Al4hCgIvzw1x0KPBYf3MS0HgFPDLzAK0p0gHNfKfSPH/deLM/2bMevV7ADNDHGf9C/ADYt7FFM660ADIqh+k0hlwmDgX3ZeRkhvjYBqAsYx4nyaOAqYY3NaoIv4bgQNE2v8vaC72se6lfynDzR4AvkHUAJSb/haW2edEAyArOOlZoh7gEHH96T6jo4HPApwkBkMdYzBaAlsriP8Gosbl94kJfzfm9xzv2797Fin0h4iWv+8RVf/TDF9hqwZAOvJQzeYDdYQ4DrjMTMDgPp/5mT5DTE2bYrDOTMuaHc/I/3eJCX/Xp/kx8u//6H+OyGL9Y2YBSmurg340AHKRD1UxAUeJosB9OC1wULMA4xkxPUUc//T7JSmttsh/nMhmvT8j/+uryN+13P8ByxngfiL9/ySe/WsA5JI3z2ICXiLO0y4nOgRGjZoGavOEqAXYTBwFPJVfy1jVVp+u37rafwcx5OcviTN/r/QdnPU7l6b1O/k6rPhrAKQzkWG5OOhFIq22NyMpjwMGy+y1iEK4zUTW5yBLrwpu9eG/p4z33U3M9P9z4C1Y8DdI4r9AtK/eD9xLdLOc0QBoAKRzD1l9j/zhNAH7KxOAm2nfU27B207chHeEyPzM0F/nqK0qo7GBOPMvaf9b0+CY9h+cfam0sH6eGPxzhGbiH31mXjUA0pMbanHa0xkZHs6N1RbBwfmM646A/UTR52ki8zNFf9UDjNJU+/8h8F9pWv0U/8Fhhhj28z+Br2WA0i7+ogGQDhiAOhPwInHb1pVEh4CFgYNlBMbTAFxBFIA+k597e5Tdi3//Iv7XAH8A/ClwXf6bFP/Bif5L1f//Av4+96Qy7lc0ANKhDbWd0nLzcv74aqLAys11cD7zESKFvjsN3kvVBluMYKsH/9515P/7wIeAV9MMO3J99j9l/zkMfBH4JJGVnOvhtakB0AAMXEZgKkVhMTfZrZV4yGB8zmNEvccVxPHPKyydFNjqkb/nKE0Xw/XAH1fib5//YIr/fcDHgEc5+xIr0QBIlym9t8/n5nolcY2wkdbgGIBiAvansI4T56ynemTDrbMVO4G3EsV+/ylNywQeTQ2q+H+EOP+3318DIOuw8ZaHshSKjeSmu9WIa6A+59IdsDMj6kXiwpWTLJ0W2FrGPHRr3bWL/3bgHUSx33toBlZpRgdH/OeJMdXfIM79H6Bp9xMNgKxDBqA8nCczMpwgzl+3aAIGivJZbiGGQY0QNSDHlzEBrXOI9sVkIFptf24R/jry/xXiUp93pBkoZ/4yGPvMIlGM+h3gfwM/qcR/wbdIAyDr+3DOpxg8nxmAa4hJa5ciANKbJmAbUVW/jSgOPNoWhbWWMQKti3id678rl/ocAN6bkf+daVDGsA5l0PaXk8A3gf8B/Ig4gpo3+tcASO88qAvEuOBXaFrInBEweCZgJE3eq1JwD1aZgNWI/fmEvf3nI20/H09z+Srgt4lLfcqAnzHX2kDtKfNE++m/Af8v8P0U/1LxLxoA6QHqmoDj6dj30wwKMhMweJ/3pjR6G9P4le6AMn63TtOX8/iRNmFvf421vcYz0p+ohH8n8Brgd4APAq8DJvHIaVDF/yHgb4F/ynVmwV8fMuZbMPAPLDRHAf+SG/IC8LaMFM0EDJbZG02T99tEXcAPgIeJKu0p4oy2RGqz1YY+W23iiyztNhivXhNpMrZUBmJbRv5vAu7I/69tfoNFqSk5QxT6fRz4B+KoyXY/DYD0gXM/Cnw7f76RaM+axMKsQTIBRXD3Ae8kRu0+S3Np1AlidsBcGoKT+b2TRBp3Jn9tLNfIZAr8lnxtI44adqTIb8yf7yWGE22psgoyOPtHEf8fVZH/YZYO+hENgPR4JuAE8D3i+uAtwE25iRutDQ5FfCeJVP3eFP3pSuBLC9cZomX0VJqA0r89mv/95nxN5jrZmMI/UWUAxqqvDp0aTPGfAR4EPkq0/L1SrSPRAEiPi3/JAkDczPX1FIcP01zIgiZgoExAMXVlFG/ZzBfa1kfZyOdojgFabeJe/3kjnF08iMI/sOI/BTwCfIKo+n+lba1In2IR4HA/1M8Rd8zvydeYJmAgjUA9OKiO2tuL+jamEZzMr5uqaH+cswsHz2UKpP/3iQUiQ3Q/MeHvXqLF1DN/DYD0KfU1wsUEvExzwcyYG/lAfuaraf1bqQvgXC2BrpXBFP/53B/uJ878v9wm/qb+NQDSp2JQP+jTRIHYixn57c3Iz419eI3B+eYFyOBH/lPAz4iLfb5KZApnaboBXAsaAOnzB7087LPEyOAniFTwlZoAkaHdF04BPyTG+36tEn/P/DUAMoAUE3CIaBkrfd12B4gMX+T/Q+D/oWn188xfAyBDkg04SlT57iYmym0wEyAyFOI/S7T6/X9Etf9RbPXTAMhQUQYGPU9zy9xGTYDIQIv/GeAXRMHfV2mG/HixjwZAhoxyHPBcmoADmQnwOEBk8MS/nPn/T+LM/yWc8KcBkKFlIV+vEN0B26tMgCZAZHDEfwr4SYr/P+J4Xw2ACEvvDzhE3PZ2Bc1xgIj09/M9TZz5f4yYDFqP91X8NQDiJsF8RgUvZxbgchwWJNLvkf808PMU/6/QDPlR/DUAIv+HMiP+MHFZzJXETXOjmgCRvjT0s8BDxMU+9xHHfNOKvwZAZCXmiKOAM8S0wF14d4BIv4n/DPAo8PEU/+fze7b6aQBElqXcHzAFHMzXJmA/zgkQ6QfxL9X+PyZa/e5dRvyN/jUAIitS+oWfBR4DthKFgZoAkd4W/xPAd4H/i6baX/HXAGgAZNUZgLJJzBMVw88TEwMdFiTSuwZgGvgR8H+nCTiBE/5EAyAXuaGUbMARoi5gkhgW5JwAkd6K/KeAnwL/C/gWcFzxFw2AXOrmUoqKXgaezu8foLlFcMS3SWRdWMhn8zjwr8SQn2+kYVf8RQMgHWOOOA54OjeWfURtgCZAZH3Ef44Y4PVPxMU+382fz1cGXkQDIBdNq9pMSrTxLNFjfIAYHzyiCRBZc/E/TNzm91Fixv+xfEYd7ysaAOmoCVisXifSBMwQhYE7aAYGiUj3KEb8RaLF7yPAf7C04E/xFw2AdHUTOk3cIjiXJmAbTg0U6cazVkz4fCX+9xB9/j/PZ3FO4RcNgKzFhlQqj08TLYKzRE3ATpwaKNIp0a9/XEb7vkRc6PMx4BfEvA7T/qIBkHUxAqeI44DjNKODS02Aa07kwkV/oXrNEf39R4jRvl8GPp2Rfy3+IhoAWXMWKhNwJE3A7swEaAJEVmekS1ZtNkX/DFHRfzDF/lvA54GvEtM5T9NU+4uckzHfAunS5lU2rUPE6FFS+G8lBgeN+jaJrCj8dbQ/k8J+lEj1P0nc5vdgRv8v5K8Xk4DRv2gAZL03sZHclI5kpDJB3BtwS37VBIgsFewi/nOV8L+Sov9YCv4jRKFtuaK7XOVr5C8XhEcAslab2jRRpXwKuIyoCbA7QGTpc1LO9o8Taf5HgO+ngf4X4P40A4fzWZpN4bfNTzQA0tMZgTMZuRwF9qQJGM/f4zqUYRb/EvWfIcZrPwL8APhn4HvEef/BfHZOK/yiAZBep1V9LanNaaJF8DAxKGgvcTRgJkCG2QTMp/i/APyyTfifTeE/Q3POv4AtfqIBkD4zA8UEvJBGYBsxK0ATIMMo/OXs/hSRHftxiv8PiDP/kuqfYek5/3IzAUQ0ANLTlMhlJk3Ac8Q1wvuI7gBNgAxT1D9H0y77A+ICn3/Pnx8jrvOdr8yCoi8aABkIIzBHtAkezAzA5ZoAGQLhL69Zoor/2RT9bwE/I4plT1ZR/6IRv2gAZNA2wmIEjmYmAKJDYDNLhwW5RmWQhH+eOAY7SrT1/RtxZe9P0xCfTHPQLv4Kv2gAZOA2xXJ/+RP5dRuwlZhTca716dqVfjK6ZahPafH7KU173y+I6v9a/E35iwZAhmKTnCeuLn2aSIm2gO3EwKC6i2BxFVGRa1p6xdyWwr1Z4qz/+RT7HwDfBn4EPEUU+52hqfBX/EUDIENFaYV6MY3ANDEnoERO00RR1NwyhmC5fmjXtqwHC5XwTxPFfC8Rvf3/llH/vxGjfMt5/3Sb8Cv60nVak5OTbpLSE2ux+joObCKKAm8CXk0MDprMjMAWYn7Atvz5xvy1jfnfjRNTBr10SNbDxJaLsA4T2awniJT/k2kCDhLZrtLXP8/y5/2aANEAyFCagFGauwM2VeI/ThQJ7gZ2puhvTUNwGXAtcFX+2gTNuGGRtYj854jZ/f9BjPB9qBL8E8T5/0z+vnbht9Jf1hQvA5JeYpHmvL+kT8vZ6QjN5UFjaQRKpF+bguuAO4E70ghs0gTIGqzb0tZ3GPgmcA/wAHER1gxL+/7t65eewBoA6YeNtWye89UmOkPUA5xOg1DOWZ+hmaBWTME4zhaQ7q3RcvX1M8B9wMeJ4r5S2FfG97ZH/SsJv2ZANAAy9LSWMQL1Xenz1Y/ncqM9nRvv48T561YcNSzdFf/pjPb/FvgMkfY/1Sb455vdr+iLBkBkGQNwvk0Yzm67OkO0XB1ME3AZUS9gYaB0UvxniCt6/wfwpVxvZ1jdZT2KvmgARC7BACxHOVsto4ZfII4B9hPFhJgNkEugRPSniGK/jwBfIwb5zNBc2FMLfUvhFw2AyNpFaKV24BBxJHCKuIJ4K02b4KUYDRmu9VTEf5Y4Xvoykfb/FnHsNKO4iwZApLc27XmiNetR4s6BCWAXzZGAJkBWayaPAz8BPgp8gri85wTNcCoNgGgARHqIOmX7HDGQpUUUB9YXD/ksyOIK4j9HHCV9I6P+fyDO+6cr8RfRAIj08OY+QxwJPEGMYN2cr7E2AVhcIaLzeRkskW8fJV1/LbMojgA/Bz6fUf9/EJdWlSl+ir/0JQ4CkmHb9OeJVsFHcmP/JfBe4DbgCqJIsH1uQHuGYLlsgVcX995nvVKP/eIywl/69Mt9E1Mp8s8TbX3fJ9L9pdBvNVX+Ij2No4BlKNd9ivp4Cv4VwK3AW4lRwjtZeqfAJqJeYLwyB6PLmIJiFhYvwiAsah4uOHpfLppvF/pCe2Q/Q7TrnSGGSJUxvS8RGaLDRMr/mTQBh2guolpQ+EUDINL/JmAsX9uIy4cOEAWCW4m7ByaJzoE9+Xu259dN+esTaQrKnzNaGQSqr+1Zg5UMwnI/Xxzg7MLiOf69i+eI7Jc7qllg6ZCokqKvI/tTGdkfytfL+TqaJuBIfj2V5qCc8Zc/CyN/0QCIDIYJKK8i4OPVq3yv3EA42WYCtqRR2JEZgm1EPcFklTXYlCZhgqW3FNa3Fa50xLC4Qpahn5/ZduFcqP6ti20/XuDsyY/zlbjP0lwTPZ2ifaoS+uMp4qczyi/ifyR/7WT+Wj2ud7nJffOsXBMi0rdYAyDDTB1FFgGYaRPZkeprEe5iEMrthOW4YEv+uBQWbktzUMzC5jQM5fdsqF4TlQEZq/5/9f93tDIM/WAIzhXBw9JLceaqr3Ntwl5S9VMp2iVCP0mTvi/fO0FzgdTp6s+qX8vdxLewwt/RG/pEAyAyBGZgpQivPX0/0pY9KCI9Vgn1WJtBmMyMwMb88db8OpnmYEv+2pYqa1BMRjEU26vfN1YZgXPVHKy1kaKK4tvf2zp6L1F6idBPVSJfBL0I/Mkquj9VRe3lMqhZll64s8jSW/dqgW+/iGe1Aq/4iwZAZECzAJxDTNu/N8/KqfmRNtNQR/Ct6sd1zUB9PLCpMg7l6KDUIewnahQOEHcb7Mrswoa2rMFyxqXVpfeu/cbGuUqQZyuxPpNCfpRIv79CFNwdr6L5M1XEP1VlAeqb9EqmoD4WaBf5dnFfbTSvyIsGQERTsGrxa4+6F5b53uIqhHlkmexC/fOxKkNQzMCVaQb2EwWMpVBxc5VFGGPlo4NLFf4yFvcEzcVLLxFn7EXUD9OctZ+ofny6Tdzb0/ELK7zPC+cR8wtJ2Sv4ogEQkbO4GJFc7XWvrVX+v5dL6x+qDMGGFPptKf6XAbsrc3BZ/vgy4shhIs1Ae3Hhav9trTbhP07MU/gh8FPgqYzsT3P2mftim8gvrhCln0+YFzso4i1NgQz1JmcXgMiamooL6fdvneN77XUIpYBwIk3BjipTcC1wQ369kphzUOoIWqswA3WKfzpF/kHgx8C/EYNyXiFS9/PLROkLqxDuCxHe2oyIiAZAZCgzEytNKKyPDjYRBYR70wS8AbgJeHUahC1pHNqNQD0H/yQxFOenwL8C9xP3KhyhuQVvNUJvpC2iARCRLhiClbINpQZgA3FkcBlwIzEC+TbgujQJoyxN9Z8CniZG4X4nDcDz54j2FXoRDYCI9KBJKFmB0nGwD7gZuBu4gygm3JBR/QsZ6X+POOd/JjMB9bAcU/EiGgAR6SNDUA8Z2kQcBdwEvIY4EjgJPA48nEbgFEvH4S74NopoAESk/xhp+3G5HGlj/rgU/NV9947DFRkgbAMUGU4W2n48QnNpTqEWeyN+EQ2AiAywIXD2vYgGQESGEEVfZEgY8S0QERHRAIiIiIgGQERERDQAIiIiogEQERERDYCIiIhoAEREREQDICIiIhoAERER0QCIiIiIBkBEREQ0ACIiIqIBEBEREQ2AiIiIaABEREREAyAiIiIaABEREdEAiIiIaABEREREAyAiIiIaABEREdEAiIiIiAZARERENAAiIiKiARARERENgIiIiGgARERERAMgIiIiGgARERHRAIiIiIgGQERERDQAIiIiogEQERERDYCIiIhoAERERDQAIiIiogEQERERDYCIiIhoAEREREQDICIiIhoAERER0QCIiIiIBkBEREQ0ACIiIqIBEBEREQ2AiIiIaABEREREAyAiIiIaABEREdEAiIiIiAZARERENAAiIiIaABEREdEAiIiIiAZARERENAAiIiKiARARERENgIiIiGgARERERAMgIiIiGgARERHRAIiIiIgGQERERDQAIiIiogEQERERDYCIiIhoAEREREQDICIiIhoAERERDYCIiIhoAEREREQDICIiIhoAERER0QCIiIhIH/L/A9hzHQZfwt1NAAAAAElFTkSuQmCC";

const genId = () =>
  typeof crypto !== "undefined" && crypto.randomUUID
    ? crypto.randomUUID()
    : Date.now().toString(36) + Math.random().toString(36).slice(2, 8);

function generateSalt() {
  const arr = new Uint8Array(16);
  crypto.getRandomValues(arr);
  return Array.from(arr).map((b) => b.toString(16).padStart(2, "0")).join("");
}
async function hashPin(pin, salt) {
  const encoder = new TextEncoder();
  const data = encoder.encode(`${pin}:${salt}`);
  const hashBuffer = await crypto.subtle.digest("SHA-256", data);
  return Array.from(new Uint8Array(hashBuffer)).map((b) => b.toString(16).padStart(2, "0")).join("");
}

const rp = (n) => "Rp" + Math.round(n || 0).toLocaleString("id-ID");
const todayStr = () => new Date().toISOString().slice(0, 10);
const fmtDate = (iso) =>
  new Date(iso).toLocaleString("id-ID", { day: "2-digit", month: "short", year: "numeric", hour: "2-digit", minute: "2-digit" });

/* ---------------- Supabase data layer ---------------- */
function rowToProduct(row) {
  return {
    id: row.id,
    type: row.type,
    name: row.name,
    brand: row.brand || "",
    category: row.category || "",
    costPrice: Number(row.cost_price) || 0,
    sellPrice: Number(row.sell_price) || 0,
    stockQty: Number(row.stock_qty) || 0,
    imeiUnits: row.imei_units || [],
    imageUrl: row.image_url || null,
  };
}
function productToRow(p) {
  return {
    id: p.id,
    type: p.type,
    name: p.name,
    brand: p.brand || "",
    category: p.category || "",
    cost_price: Number(p.costPrice) || 0,
    sell_price: Number(p.sellPrice) || 0,
    stock_qty: p.type === "accessory" ? Number(p.stockQty) || 0 : 0,
    imei_units: p.type === "phone" ? p.imeiUnits || [] : [],
    image_url: p.imageUrl || null,
  };
}
function rowToTx(row) {
  return {
    id: row.id,
    invoiceNo: row.invoice_no,
    date: row.date,
    customerId: row.customer_id || null,
    customerName: row.customer_name,
    referral: row.referral || null,
    employeeId: row.employee_id || null,
    employeeName: row.employee_name || null,
    items: row.items || [],
    subtotal: Number(row.subtotal) || 0,
    discount: Number(row.discount) || 0,
    pointsRedeemed: Number(row.points_redeemed) || 0,
    pointsDiscount: Number(row.points_discount) || 0,
    pointsEarned: Number(row.points_earned) || 0,
    total: Number(row.total) || 0,
    tax: Number(row.tax) || 0,
    taxPercent: Number(row.tax_percent) || 0,
    grandTotal: Number(row.grand_total) || Number(row.total) || 0,
    paymentMethod: row.payment_method,
    cashGiven: Number(row.cash_given) || 0,
    change: Number(row.change) || 0,
    status: row.status,
    returns: row.returns || [],
    publicToken: row.public_token || null,
  };
}
function txToRow(tx) {
  return {
    id: tx.id,
    invoice_no: tx.invoiceNo,
    date: tx.date,
    customer_id: tx.customerId || null,
    customer_name: tx.customerName,
    referral: tx.referral || null,
    employee_id: tx.employeeId || null,
    employee_name: tx.employeeName || null,
    items: tx.items,
    subtotal: tx.subtotal,
    discount: tx.discount,
    points_redeemed: tx.pointsRedeemed || 0,
    points_discount: tx.pointsDiscount || 0,
    points_earned: tx.pointsEarned || 0,
    total: tx.total,
    tax: tx.tax || 0,
    tax_percent: tx.taxPercent || 0,
    grand_total: tx.grandTotal || tx.total,
    payment_method: tx.paymentMethod,
    cash_given: tx.cashGiven,
    change: tx.change,
    status: tx.status,
    returns: tx.returns || [],
  };
}
function rowToCustomer(row) {
  return {
    id: row.id,
    name: row.name,
    phone: row.phone || "",
    email: row.email || "",
    address: row.address || "",
    points: Number(row.points) || 0,
    notes: row.notes || "",
  };
}
function customerToRow(c) {
  return {
    id: c.id,
    name: c.name,
    phone: c.phone || "",
    email: c.email || "",
    address: c.address || "",
    points: Number(c.points) || 0,
    notes: c.notes || "",
  };
}

async function fetchProducts() {
  const { data, error } = await supabase.from("products").select("*").order("created_at", { ascending: true });
  if (error) { console.error("fetchProducts", error); return []; }
  return data.map(rowToProduct);
}
async function fetchTransactions() {
  const { data, error } = await supabase.from("transactions").select("*").order("date", { ascending: false });
  if (error) { console.error("fetchTransactions", error); return []; }
  return data.map(rowToTx);
}
async function fetchSettings() {
  const { data, error } = await supabase.from("settings").select("*").eq("id", 1).maybeSingle();
  if (error || !data) return { storeName: "Toko HP Saya", address: "", phone: "", pointsPerRupiah: 10000, rupiahPerPoint: 100, taxEnabled: false, taxPercent: 11, heroImageUrl: "", heroTextDark: false };
  return {
    storeName: data.store_name || "",
    address: data.address || "",
    phone: data.phone || "",
    pointsPerRupiah: Number(data.points_per_rupiah) || 10000,
    rupiahPerPoint: Number(data.rupiah_per_point) || 100,
    taxEnabled: data.tax_enabled === true,
    taxPercent: Number(data.tax_percent) || 11,
    heroImageUrl: data.hero_image_url || "",
    heroTextDark: data.hero_text_dark === true,
  };
}
async function fetchCustomers() {
  const { data, error } = await supabase.from("customers").select("*").order("name", { ascending: true });
  if (error) { console.error("fetchCustomers", error); return []; }
  return data.map(rowToCustomer);
}
async function upsertCustomerRow(c) {
  const { error } = await supabase.from("customers").upsert(customerToRow(c));
  if (error) console.error("upsertCustomerRow", error);
}
async function upsertCustomersRows(arr) {
  if (!arr || arr.length === 0) return;
  const { error } = await supabase.from("customers").upsert(arr.map(customerToRow));
  if (error) console.error("upsertCustomersRows", error);
}
async function deleteCustomerRow(id) {
  const { error } = await supabase.from("customers").delete().eq("id", id);
  if (error) console.error("deleteCustomerRow", error);
}
function rowToCashEntry(row) {
  return {
    id: row.id,
    date: row.date,
    type: row.type,
    category: row.category || "Lain-lain",
    description: row.description || "",
    amount: Number(row.amount) || 0,
  };
}
function cashEntryToRow(c) {
  return {
    id: c.id,
    date: c.date,
    type: c.type,
    category: c.category || "Lain-lain",
    description: c.description || "",
    amount: Number(c.amount) || 0,
  };
}
async function fetchCashEntries() {
  const { data, error } = await supabase.from("cash_entries").select("*").order("date", { ascending: false });
  if (error) { console.error("fetchCashEntries", error); return []; }
  return data.map(rowToCashEntry);
}
async function upsertCashEntryRow(c) {
  const { error } = await supabase.from("cash_entries").upsert(cashEntryToRow(c));
  if (error) console.error("upsertCashEntryRow", error);
}
async function deleteCashEntryRow(id) {
  const { error } = await supabase.from("cash_entries").delete().eq("id", id);
  if (error) console.error("deleteCashEntryRow", error);
}
async function upsertCashEntriesRows(arr) {
  if (!arr || arr.length === 0) return;
  const { error } = await supabase.from("cash_entries").upsert(arr.map(cashEntryToRow));
  if (error) console.error("upsertCashEntriesRows", error);
}
function rowToEmployee(row) {
  return { id: row.id, name: row.name, role: row.role || "Kasir", pin: row.pin, pinSalt: row.pin_salt || null, active: row.active !== false };
}
function employeeToRow(e) {
  return { id: e.id, name: e.name, role: e.role || "Kasir", pin: e.pin, pin_salt: e.pinSalt || null, active: e.active !== false };
}
async function fetchEmployees() {
  const { data, error } = await supabase.from("employees").select("*").order("name", { ascending: true });
  if (error) { console.error("fetchEmployees", error); return []; }
  return data.map(rowToEmployee);
}
// Sama seperti fetchEmployees, tapi memberi tahu kalau gagal (jangan dikira "belum ada karyawan").
async function fetchEmployeesChecked() {
  const { data, error } = await supabase.from("employees").select("*").order("name", { ascending: true });
  if (error) {
    console.error("fetchEmployeesChecked", error);
    return { ok: false, rows: [], detail: [error.code, error.message].filter(Boolean).join(": ") };
  }
  return { ok: true, rows: data.map(rowToEmployee) };
}
async function upsertEmployeeRow(e) {
  const { error } = await supabase.from("employees").upsert(employeeToRow(e));
  if (error) console.error("upsertEmployeeRow", error);
  return !error;
}
async function deleteEmployeeRow(id) {
  const { error } = await supabase.from("employees").delete().eq("id", id);
  if (error) console.error("deleteEmployeeRow", error);
}
function rowToAttendance(row) {
  return { id: row.id, employeeId: row.employee_id, employeeName: row.employee_name, clockIn: row.clock_in, clockOut: row.clock_out, date: row.date };
}
function attendanceToRow(a) {
  return { id: a.id, employee_id: a.employeeId, employee_name: a.employeeName, clock_in: a.clockIn, clock_out: a.clockOut || null, date: a.date };
}
async function fetchAttendance() {
  const { data, error } = await supabase.from("attendance").select("*").order("clock_in", { ascending: false }).limit(300);
  if (error) { console.error("fetchAttendance", error); return []; }
  return data.map(rowToAttendance);
}
async function insertAttendanceRow(a) {
  const { error } = await supabase.from("attendance").insert(attendanceToRow(a));
  if (error) console.error("insertAttendanceRow", error);
}
async function updateAttendanceRow(a) {
  const { error } = await supabase.from("attendance").update(attendanceToRow(a)).eq("id", a.id);
  if (error) console.error("updateAttendanceRow", error);
}
async function upsertProductsRows(productsArr) {
  if (!productsArr || productsArr.length === 0) return;
  const { error } = await supabase.from("products").upsert(productsArr.map(productToRow));
  if (error) console.error("upsertProductsRows", error);
}
async function deleteProductRow(id) {
  const { error } = await supabase.from("products").delete().eq("id", id);
  if (error) console.error("deleteProductRow", error);
}
async function uploadProductImage(file, productId) {
  const ext = (file.name.split(".").pop() || "jpg").toLowerCase();
  const path = `${productId}-${Date.now()}.${ext}`;
  const { error } = await supabase.storage.from("product-images").upload(path, file, { upsert: true, cacheControl: "3600" });
  if (error) { console.error("uploadProductImage", error); return null; }
  const { data } = supabase.storage.from("product-images").getPublicUrl(path);
  return data?.publicUrl || null;
}
async function insertTransactionRow(tx) {
  const { error } = await supabase.from("transactions").insert(txToRow(tx));
  if (error) console.error("insertTransactionRow", error);
}
async function updateTransactionRow(tx) {
  const { error } = await supabase.from("transactions").update(txToRow(tx)).eq("id", tx.id);
  if (error) console.error("updateTransactionRow", error);
}
async function upsertTransactionsRows(txArr) {
  if (!txArr || txArr.length === 0) return;
  const { error } = await supabase.from("transactions").upsert(txArr.map(txToRow));
  if (error) console.error("upsertTransactionsRows", error);
}
// Hasil: "ok" | "no-hero-columns" (SQL migrasi belum dijalankan, data toko tetap tersimpan) | "error"
async function upsertSettingsRow(s) {
  const base = {
    id: 1, store_name: s.storeName, address: s.address, phone: s.phone,
    points_per_rupiah: s.pointsPerRupiah, rupiah_per_point: s.rupiahPerPoint,
    tax_enabled: s.taxEnabled || false, tax_percent: s.taxPercent || 11,
  };
  const withHero = { ...base };
  if (s.heroImageUrl !== undefined) withHero.hero_image_url = s.heroImageUrl || null;
  if (s.heroTextDark !== undefined) withHero.hero_text_dark = !!s.heroTextDark;
  const hasHero = Object.keys(withHero).length > Object.keys(base).length;
  let { error } = await supabase.from("settings").upsert(withHero);
  if (error && hasHero) {
    console.warn("upsertSettingsRow: kolom slide utama belum ada, simpan tanpa kolom itu", error);
    ({ error } = await supabase.from("settings").upsert(base));
    if (!error) return "no-hero-columns";
  }
  if (error) { console.error("upsertSettingsRow", error); return "error"; }
  return "ok";
}

/* ---- Katalog online: banner promosi, ikon merek, gambar slide utama ---- */
async function fetchHeroBanners() {
  const { data, error } = await supabase.from("hero_banners").select("*").order("sort_order", { ascending: true }).order("created_at", { ascending: true });
  if (error) { console.error("fetchHeroBanners", error); return { rows: [], missing: true }; }
  return { rows: data || [], missing: false };
}
async function fetchBrandIcons() {
  const { data, error } = await supabase.from("brand_icons").select("*");
  if (error) { console.error("fetchBrandIcons", error); return { rows: [], missing: true }; }
  return { rows: data || [], missing: false };
}
// Perkecil gambar di browser sebelum diupload supaya katalog cepat dibuka (jpeg untuk banner, png untuk ikon agar transparan)
function resizeImage(file, maxW, maxH, type, quality) {
  return new Promise((resolve, reject) => {
    const url = URL.createObjectURL(file);
    const img = new window.Image();
    img.onload = () => {
      URL.revokeObjectURL(url);
      const scale = Math.min(1, maxW / img.naturalWidth, maxH / img.naturalHeight);
      const w = Math.max(1, Math.round(img.naturalWidth * scale));
      const h = Math.max(1, Math.round(img.naturalHeight * scale));
      const canvas = document.createElement("canvas");
      canvas.width = w; canvas.height = h;
      const ctx = canvas.getContext("2d");
      if (type === "image/jpeg") { ctx.fillStyle = "#ffffff"; ctx.fillRect(0, 0, w, h); }
      ctx.drawImage(img, 0, 0, w, h);
      canvas.toBlob((blob) => (blob ? resolve(blob) : reject(new Error("Gagal memproses gambar"))), type, quality);
    };
    img.onerror = () => { URL.revokeObjectURL(url); reject(new Error("File bukan gambar yang valid")); };
    img.src = url;
  });
}
async function uploadPublicImage(blob, folder, name) {
  const ext = blob.type === "image/png" ? "png" : "jpg";
  const safe = String(name).toLowerCase().replace(/[^a-z0-9]+/g, "-").replace(/^-+|-+$/g, "") || "img";
  const path = `${folder}/${safe}-${Date.now()}.${ext}`;
  const { error } = await supabase.storage.from("product-images").upload(path, blob, { upsert: true, cacheControl: "3600", contentType: blob.type });
  if (error) { console.error("uploadPublicImage", error); return null; }
  const { data } = supabase.storage.from("product-images").getPublicUrl(path);
  return data?.publicUrl || null;
}
// Hapus file lama dari storage. Hanya menyentuh folder katalog, foto produk tidak pernah ikut terhapus.
async function removeStoredImage(url) {
  const m = String(url || "").match(/\/product-images\/((?:banners|brand-icons|hero)\/[^?#]+)/);
  if (!m) return;
  const { error } = await supabase.storage.from("product-images").remove([decodeURIComponent(m[1])]);
  if (error) console.warn("removeStoredImage", error);
}

/* ---- Pesanan online + pengajuan tukar tambah (dari katalog) ---- */
async function fetchOnlineOrders() {
  const { data, error } = await supabase.from("online_orders").select("*").order("created_at", { ascending: false }).limit(300);
  if (error) { console.error("fetchOnlineOrders", error); return { rows: [], missing: true }; }
  return { rows: data || [], missing: false };
}
async function fetchTradeIns() {
  const { data, error } = await supabase.from("trade_in_requests").select("*").order("created_at", { ascending: false }).limit(300);
  if (error) { console.error("fetchTradeIns", error); return { rows: [], missing: true }; }
  return { rows: data || [], missing: false };
}
async function updateOnlineOrderRow(id, patch) {
  const { error } = await supabase.from("online_orders").update({ ...patch, updated_at: new Date().toISOString() }).eq("id", id);
  if (error) console.error("updateOnlineOrderRow", error);
  return !error;
}
async function updateTradeInRow(id, patch) {
  const { error } = await supabase.from("trade_in_requests").update({ ...patch, updated_at: new Date().toISOString() }).eq("id", id);
  if (error) console.error("updateTradeInRow", error);
  return !error;
}
/* ---- Invoice digital: token rahasia per transaksi ---- */
function genInvoiceToken() {
  const bytes = new Uint8Array(16);
  crypto.getRandomValues(bytes);
  return btoa(String.fromCharCode(...bytes)).replace(/\+/g, "-").replace(/\//g, "_").replace(/=+$/, "");
}
// Hasil: { ok: true, token } | { ok: false, missing: true } (kolom belum dibuat) | { ok: false }
async function ensureInvoiceToken(tx) {
  if (tx.publicToken) return { ok: true, token: tx.publicToken };
  const cur = await supabase.from("transactions").select("public_token").eq("id", tx.id).maybeSingle();
  if (cur.error) { console.error("ensureInvoiceToken read", cur.error); return { ok: false, missing: true }; }
  if (cur.data && cur.data.public_token) return { ok: true, token: cur.data.public_token };
  const token = genInvoiceToken();
  const upd = await supabase.from("transactions").update({ public_token: token }).eq("id", tx.id).is("public_token", null);
  if (upd.error) { console.error("ensureInvoiceToken write", upd.error); return { ok: false }; }
  const chk = await supabase.from("transactions").select("public_token").eq("id", tx.id).maybeSingle();
  if (chk.error || !chk.data || !chk.data.public_token) return { ok: false };
  return { ok: true, token: chk.data.public_token };
}

function playBeep() {
  try {
    const Ctx = window.AudioContext || window.webkitAudioContext;
    if (!Ctx) return;
    const ctx = new Ctx();
    const o = ctx.createOscillator(), g = ctx.createGain();
    o.type = "sine"; o.frequency.value = 880; g.gain.value = 0.08;
    o.connect(g); g.connect(ctx.destination);
    o.start(); o.stop(ctx.currentTime + 0.25);
    setTimeout(() => ctx.close(), 400);
  } catch (e) { /* browser memblokir suara sebelum ada interaksi */ }
}

function availableStock(p) {
  if (p.type === "phone") return (p.imeiUnits || []).filter((u) => u.status === "available").length;
  return p.stockQty || 0;
}
function isLowStock(p) {
  return p.type === "phone" ? availableStock(p) <= PHONE_LOW : availableStock(p) <= ACCESSORY_LOW;
}
function priceDisplay(p) {
  if (p.type === "accessory") return rp(p.sellPrice || 0);
  const prices = (p.imeiUnits || []).filter((u) => u.status === "available").map((u) => u.sellPrice || 0).filter((v) => v > 0);
  if (prices.length === 0) return rp(p.sellPrice || 0);
  const min = Math.min(...prices), max = Math.max(...prices);
  return min === max ? rp(min) : `${rp(min)} - ${rp(max)}`;
}

function netItemQty(it) { return it.qty - (it.returnedQty || 0); }
function txNetTotal(tx) {
  const itemsNet = tx.items.reduce((s, it) => s + it.price * netItemQty(it), 0);
  return Math.max(0, itemsNet - (tx.discount || 0) - (tx.pointsDiscount || 0));
}
function txNetProfit(tx) {
  return tx.items.reduce((s, it) => s + (it.price - it.cost) * netItemQty(it), 0);
}
function txReturnStatus(tx) {
  const totalQty = tx.items.reduce((s, it) => s + it.qty, 0);
  const returnedQty = tx.items.reduce((s, it) => s + (it.returnedQty || 0), 0);
  if (returnedQty === 0) return "none";
  if (returnedQty >= totalQty) return "full";
  return "partial";
}

// Ringkasan Laba Rugi per bulan, format persis kayak sheet "Kas Keuangan" di spreadsheet:
// Total Penjualan & HPP diambil dari transaksi asli, Biaya Operasional dari Kas Keluar (di luar kategori Pembelian Barang).
function computeMonthlyPL(transactions, cashEntries, year) {
  const validTx = transactions.filter((t) => t.status !== "dibatalkan");
  return BULAN_LABELS.map((label, idx) => {
    const monthTx = validTx.filter((t) => {
      const d = new Date(t.date);
      return d.getFullYear() === year && d.getMonth() === idx;
    });
    const totalPenjualan = monthTx.reduce((s, t) => s + txNetTotal(t), 0);
    const hpp = monthTx.reduce((s, t) => s + t.items.reduce((si, it) => si + (it.cost || 0) * netItemQty(it), 0), 0);
    const labaKotor = totalPenjualan - hpp;
    const biayaOperasional = cashEntries
      .filter((c) => {
        const d = new Date(c.date);
        return c.type === "keluar" && c.category !== "Pembelian Barang" && d.getFullYear() === year && d.getMonth() === idx;
      })
      .reduce((s, c) => s + c.amount, 0);
    const labaBersih = labaKotor - biayaOperasional;
    return { label, totalPenjualan, hpp, labaKotor, biayaOperasional, labaBersih };
  });
}

/* ---------------- Excel import/export ---------------- */
const EXCEL_COLS = [{ wch: 10 }, { wch: 24 }, { wch: 12 }, { wch: 14 }, { wch: 12 }, { wch: 12 }, { wch: 14 }, { wch: 18 }, { wch: 12 }, { wch: 12 }, { wch: 10 }, { wch: 14 }, { wch: 20 }, { wch: 20 }];

function buildTemplateWorkbook() {
  const rows = [
    { Tipe: "phone", Nama: "13 128GB", Merek: "iPhone", Kategori: "Smartphone", "Harga Modal": 8000000, "Harga Jual": 9500000, "Stok Aksesoris": "", "IMEI/SN": "351234567890123", Warna: "Hitam", Kondisi: "Baru", Status: "Tersedia", "Tanggal Masuk": todayStr(), Kelengkapan: "Fullset", "Sumber Barang": "Supplier" },
    { Tipe: "phone", Nama: "13 128GB", Merek: "iPhone", Kategori: "Smartphone", "Harga Modal": 8000000, "Harga Jual": 9500000, "Stok Aksesoris": "", "IMEI/SN": "351234567890124", Warna: "Putih", Kondisi: "Second", Status: "Tersedia", "Tanggal Masuk": todayStr(), Kelengkapan: "Unit Only", "Sumber Barang": "Trade-in Customer" },
    { Tipe: "accessory", Nama: "Charger Type-C 20W", Merek: "Anker", Kategori: "Charger", "Harga Modal": 45000, "Harga Jual": 75000, "Stok Aksesoris": 20, "IMEI/SN": "", Warna: "", Kondisi: "", Status: "", "Tanggal Masuk": "", Kelengkapan: "", "Sumber Barang": "" },
  ];
  const ws = XLSX.utils.json_to_sheet(rows);
  ws["!cols"] = EXCEL_COLS;
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, "Produk");
  const infoWs = XLSX.utils.aoa_to_sheet([
    ["Petunjuk pengisian"],
    ["Tipe: isi 'phone' untuk HP (dilacak per IMEI/SN) atau 'accessory' untuk aksesoris (stok jumlah biasa)."],
    ["Untuk tipe phone: SATU BARIS = SATU unit/IMEI. Kalau 1 produk punya 5 unit, berarti 5 baris dengan Nama yang sama persis."],
    ["Kolom IMEI/SN, Warna, Kondisi, Status, Tanggal Masuk, Kelengkapan, Sumber Barang hanya diisi untuk tipe phone."],
    ["Merek (untuk tipe phone): Samsung / iPhone / Xiaomi / Oppo / Vivo / Realme / Infinix / Redmi / Huawei / Poco / Google / Iqoo / Camon / Lainnya."],
    ["Kondisi: Baru / Second / Rekondisi. Boleh dikosongkan (dianggap Baru)."],
    ["Kelengkapan: Fullset / Unit + Charger / Unit Only."],
    ["Sumber Barang: Supplier / Trade-in Customer / Lainnya."],
    ["Tanggal Masuk: format tanggal (YYYY-MM-DD), boleh dikosongkan."],
    ["Status boleh dikosongkan (dianggap Tersedia) -- ini cuma informasi, tidak wajib diisi saat import stok baru."],
    ["Stok Aksesoris hanya diisi untuk tipe accessory."],
    ["Saat di-import: baris dengan Nama yang sudah ada akan ditambah stok/unitnya (bukan menimpa). IMEI/SN yang sudah terdaftar otomatis dilewati, jadi aman untuk import ulang."],
  ]);
  infoWs["!cols"] = [{ wch: 100 }];
  XLSX.utils.book_append_sheet(wb, infoWs, "Petunjuk");
  return wb;
}
function buildExportWorkbook(products) {
  const rows = [];
  products.forEach((p) => {
    const base = {
      Tipe: p.type, Nama: p.name, Merek: p.brand || "", Kategori: p.category || "",
    };
    if (p.type === "phone") {
      const units = p.imeiUnits || [];
      if (units.length === 0) {
        rows.push({ ...base, "Harga Modal": p.costPrice || 0, "Harga Jual": p.sellPrice || 0, "Stok Aksesoris": "", "IMEI/SN": "", Warna: "", Kondisi: "", Status: "", "Tanggal Masuk": "", Kelengkapan: "", "Sumber Barang": "" });
      } else {
        units.forEach((u) => {
          rows.push({
            ...base,
            "Harga Modal": u.costPrice || 0, "Harga Jual": u.sellPrice || 0,
            "Stok Aksesoris": "",
            "IMEI/SN": u.imei, Warna: u.color || "", Kondisi: u.condition || "Baru",
            Status: u.status === "available" ? "Tersedia" : "Terjual",
            "Tanggal Masuk": u.dateIn || "", Kelengkapan: u.completeness || "", "Sumber Barang": u.source || "",
          });
        });
      }
    } else {
      rows.push({ ...base, "Harga Modal": p.costPrice || 0, "Harga Jual": p.sellPrice || 0, "Stok Aksesoris": p.stockQty || 0, "IMEI/SN": "", Warna: "", Kondisi: "", Status: "", "Tanggal Masuk": "", Kelengkapan: "", "Sumber Barang": "" });
    }
  });
  const ws = XLSX.utils.json_to_sheet(rows);
  ws["!cols"] = EXCEL_COLS;
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, "Produk");
  return wb;
}
function downloadWorkbook(wb, filename) {
  XLSX.writeFile(wb, filename);
}
function readWorkbookFile(file) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        const wb = XLSX.read(e.target.result, { type: "array" });
        const sheetName = wb.SheetNames.includes("Produk") ? "Produk" : wb.SheetNames[0];
        const rows = XLSX.utils.sheet_to_json(wb.Sheets[sheetName], { defval: "" });
        resolve(rows);
      } catch (err) {
        reject(err);
      }
    };
    reader.onerror = () => reject(new Error("Gagal membaca file"));
    reader.readAsArrayBuffer(file);
  });
}
// Menggabungkan baris hasil import ke daftar produk yang ada: produk lama ditambah stok/unitnya, produk baru dibuat.
// Satu produk HP boleh muncul di banyak baris (satu baris = satu unit/IMEI).
function mergeImportedRows(rows, existingProducts) {
  const next = existingProducts.map((p) => ({ ...p, imeiUnits: p.imeiUnits ? [...p.imeiUnits] : undefined }));
  const changedIds = new Set();
  const createdIds = new Set();
  const updatedIds = new Set();
  let skippedUnits = 0, addedUnits = 0, addedStock = 0;

  rows.forEach((row) => {
    const name = String(row["Nama"] || "").trim();
    if (!name) return;
    const rawType = String(row["Tipe"] || "").trim().toLowerCase();
    const type = rawType === "accessory" ? "accessory" : "phone";
    let product = next.find((p) => p.name.trim().toLowerCase() === name.toLowerCase());

    if (!product) {
      product = {
        id: genId(),
        type,
        name,
        brand: String(row["Merek"] || "").trim(),
        category: String(row["Kategori"] || "").trim(),
        costPrice: type === "accessory" ? Number(row["Harga Modal"]) || 0 : 0,
        sellPrice: type === "accessory" ? Number(row["Harga Jual"]) || 0 : 0,
        ...(type === "phone" ? { imeiUnits: [] } : { stockQty: 0 }),
      };
      next.push(product);
      createdIds.add(product.id);
    } else {
      if (row["Merek"]) product.brand = String(row["Merek"]).trim();
      if (row["Kategori"]) product.category = String(row["Kategori"]).trim();
      if (type === "accessory") {
        if (row["Harga Modal"] !== "" && row["Harga Modal"] != null) product.costPrice = Number(row["Harga Modal"]) || product.costPrice;
        if (row["Harga Jual"] !== "" && row["Harga Jual"] != null) product.sellPrice = Number(row["Harga Jual"]) || product.sellPrice;
      }
      if (!createdIds.has(product.id)) updatedIds.add(product.id);
    }
    changedIds.add(product.id);

    if (product.type === "phone") {
      const imei = String(row["IMEI/SN"] || row["IMEI"] || "").trim();
      if (imei) {
        const existingSet = new Set((product.imeiUnits || []).map((u) => u.imei));
        if (existingSet.has(imei)) {
          skippedUnits++;
        } else {
          const color = String(row["Warna"] || "").trim();
          const condition = String(row["Kondisi"] || "").trim() || "Baru";
          const completeness = String(row["Kelengkapan"] || "").trim();
          const source = String(row["Sumber Barang"] || "").trim();
          const dateIn = String(row["Tanggal Masuk"] || "").trim();
          const unitCost = Number(row["Harga Modal"]) || 0;
          const unitSell = Number(row["Harga Jual"]) || 0;
          product.imeiUnits = [...(product.imeiUnits || []), { imei, color, condition, completeness, source, dateIn, costPrice: unitCost, sellPrice: unitSell, status: "available", transactionId: null }];
          addedUnits++;
        }
      }
    } else {
      const qty = Number(row["Stok Aksesoris"]) || 0;
      if (qty > 0) { product.stockQty = (product.stockQty || 0) + qty; addedStock += qty; }
    }
  });

  return { next, changedIds, summary: { created: createdIds.size, updated: updatedIds.size, addedUnits, skippedUnits, addedStock } };
}

export default function App() {
  const REQUIRED_PIN = (import.meta.env.VITE_APP_PIN || "").trim();
  const [unlocked, setUnlocked] = useState(
    () => !REQUIRED_PIN || localStorage.getItem("pos_unlocked") === "true"
  );

  if (!REQUIRED_PIN || unlocked) return <POSApp onLock={REQUIRED_PIN ? () => { localStorage.removeItem("pos_unlocked"); setUnlocked(false); } : null} />;

  return (
    <PinScreen
      pin={REQUIRED_PIN}
      onUnlock={() => {
        localStorage.setItem("pos_unlocked", "true");
        setUnlocked(true);
      }}
    />
  );
}

function PinScreen({ pin, onUnlock }) {
  const [input, setInput] = useState("");
  const [error, setError] = useState("");

  function submit(e) {
    e.preventDefault();
    if (input === pin) onUnlock();
    else setError("PIN salah, coba lagi.");
  }

  return (
    <div style={{ background: "#F1EDFC", color: "#1E1B2E", fontFamily: FONT_UI }} className="min-h-screen flex items-center justify-center p-4">
      <style>{`@import url('https://fonts.googleapis.com/css2?family=Plus+Jakarta+Sans:wght@600;700&family=Inter:wght@400;500;600&display=swap');`}</style>
      <form onSubmit={submit} style={{ background: "#FFFFFF", borderColor: "#E8E2F9", boxShadow: "0 8px 30px rgba(124,77,255,0.12)" }} className="rounded-xl border p-6 w-full max-w-xs">
        <img src={LOGO_DATA_URI} alt="Logo" className="w-10 h-10 object-contain mx-auto mb-3" />
        <div style={{ fontFamily: FONT_DISPLAY }} className="text-sm font-semibold mb-3 text-center">Masuk POS Toko</div>
        <input
          type="password" value={input} onChange={(e) => setInput(e.target.value)} placeholder="Masukkan PIN" autoFocus
          style={{ background: "#F6F3FD", color: "#1E1B2E", borderColor: "#E8E2F9" }}
          className="w-full rounded-lg border px-3 py-2 text-sm outline-none mb-2"
        />
        {error && <div style={{ color: "#FF5C7A" }} className="text-xs mb-2">{error}</div>}
        <button type="submit" style={{ background: "#7C4DFF" }} className="w-full py-2.5 rounded-lg text-sm font-semibold text-white">Masuk</button>
      </form>
    </div>
  );
}

const LOGIN_LOCK_KEY = "pos_login_lock";
const MAX_PIN_LEN = 12;
function readLoginLock() {
  try {
    const o = JSON.parse(localStorage.getItem(LOGIN_LOCK_KEY) || "{}");
    return { fails: Number(o.fails) || 0, until: Number(o.until) || 0 };
  } catch (e) { return { fails: 0, until: 0 }; }
}
function writeLoginLock(l) {
  try {
    if (!l.fails && !l.until) localStorage.removeItem(LOGIN_LOCK_KEY);
    else localStorage.setItem(LOGIN_LOCK_KEY, JSON.stringify(l));
  } catch (e) { /* penyimpanan dimatikan: penguncian cuma berlaku selama halaman terbuka */ }
}

function LoginShell({ storeName, children }) {
  return (
    <div style={{ background: "#F1EDFC", color: "#1E1B2E", fontFamily: FONT_UI }} className="min-h-screen flex flex-col items-center justify-center p-4 gap-4">
      <style>{`@import url('https://fonts.googleapis.com/css2?family=Plus+Jakarta+Sans:wght@600;700;800&family=Inter:wght@400;500;600&display=swap');`}</style>
      <div style={{ background: "#FFFFFF", borderColor: "#E8E2F9", boxShadow: "0 8px 30px rgba(124,77,255,0.12)" }} className="rounded-2xl border p-6 w-full max-w-sm">
        <img src={LOGO_DATA_URI} alt="" className="w-12 h-12 object-contain mx-auto mb-2" />
        <h1 style={{ fontFamily: FONT_DISPLAY }} className="text-lg font-bold text-center">{(storeName || "Toko HP") + " POS"}</h1>
        <div style={{ color: "#6F6A8A" }} className="text-xs mb-5 text-center">Masuk karyawan</div>
        {children}
      </div>
      <a href="/" style={{ color: "#6F6A8A" }} className="text-xs font-medium py-2 px-3">&larr; Kembali ke katalog</a>
    </div>
  );
}

function LoginAvatar({ name, size = 40 }) {
  return (
    <span style={{ width: size, height: size, background: "#EDE7FF", color: "#5B34D6", fontFamily: FONT_DISPLAY }} className="rounded-full flex items-center justify-center text-sm font-bold shrink-0" aria-hidden="true">
      {(name || "?").trim().charAt(0).toUpperCase()}
    </span>
  );
}

function LoginField({ id, label, children }) {
  return (
    <div className="mb-3">
      <label htmlFor={id} style={{ color: "#6F6A8A" }} className="block text-xs font-medium mb-1">{label}</label>
      {children}
    </div>
  );
}

const LOGIN_INPUT_STYLE = { background: "#F6F3FD", color: "#1E1B2E", borderColor: "#D9D0F2" };

function EmployeeLoginScreen({ employees, hadEmployees, storeName, onLogin, onSetup }) {
  const setupMode = employees.length === 0;
  const [selected, setSelected] = useState(null);
  const [pin, setPin] = useState("");
  const [error, setError] = useState("");
  const [busy, setBusy] = useState(false);
  const [lock, setLock] = useState(readLoginLock);
  const [now, setNow] = useState(() => Date.now());
  // setup awal
  const [name, setName] = useState("");
  const [pin2, setPin2] = useState("");

  const secsLeft = Math.max(0, Math.ceil((lock.until - now) / 1000));
  const locked = secsLeft > 0;
  useEffect(() => {
    if (!locked) return undefined;
    const t = setInterval(() => setNow(Date.now()), 500);
    return () => clearInterval(t);
  }, [locked]);

  function press(d) {
    if (locked || busy) return;
    setError("");
    setPin((p) => (p + d).slice(0, MAX_PIN_LEN));
  }

  async function submitLogin(e) {
    if (e) e.preventDefault();
    if (!selected || busy || locked || !pin) return;
    setBusy(true);
    let valid = false;
    let needsUpgrade = false;
    if (selected.pinSalt) {
      valid = (await hashPin(pin, selected.pinSalt)) === selected.pin;
    } else {
      // PIN lama (sebelum sistem hash) masih plain text: cocokkan apa adanya, lalu upgrade otomatis.
      valid = pin === selected.pin;
      needsUpgrade = valid;
    }
    if (!valid) {
      const fails = lock.fails + 1;
      const until = fails % 5 === 0 ? Date.now() + Math.min(30 * 2 ** (fails / 5 - 1), 300) * 1000 : 0;
      const next = { fails, until };
      writeLoginLock(next); setLock(next); setNow(Date.now());
      const left = 5 - (fails % 5);
      setError(until ? "" : left <= 2 ? `PIN salah. Sisa ${left} percobaan sebelum dikunci sementara.` : "PIN salah, coba lagi.");
      setPin(""); setBusy(false);
      return;
    }
    writeLoginLock({ fails: 0, until: 0 });
    setError("");
    await onLogin(selected, needsUpgrade ? pin : null);
    setBusy(false);
  }

  async function submitSetup(e) {
    e.preventDefault();
    if (busy) return;
    const n = name.trim();
    if (!n) return setError("Nama wajib diisi.");
    if (!/^\d{4,12}$/.test(pin)) return setError("PIN harus berupa angka, 4 sampai 12 digit.");
    if (pin !== pin2) return setError("Ulangi PIN tidak sama dengan PIN di atas.");
    setError(""); setBusy(true);
    const res = await onSetup(n, pin);
    if (!res.ok) { setError(res.message); setBusy(false); }
  }

  if (setupMode) {
    return (
      <LoginShell storeName={storeName}>
        <form onSubmit={submitSetup}>
          <h2 style={{ fontFamily: FONT_DISPLAY }} className="text-sm font-semibold mb-1 text-center">Buat akun Admin pertama</h2>
          <p style={{ color: "#6F6A8A" }} className="text-xs mb-4 text-center">
            {hadEmployees ? "Tidak ada karyawan aktif." : "Belum ada karyawan terdaftar."} Akun Admin punya akses penuh. Karyawan lain bisa ditambah nanti di menu Karyawan.
          </p>
          <LoginField id="setupName" label="Nama">
            <input id="setupName" value={name} onChange={(e) => setName(e.target.value)} autoFocus autoComplete="off" placeholder="Nama kamu" style={LOGIN_INPUT_STYLE} className="w-full rounded-xl border px-3 py-3 text-sm outline-none" />
          </LoginField>
          <LoginField id="setupPin" label="PIN (angka, minimal 4 digit)">
            <input id="setupPin" type="password" inputMode="numeric" autoComplete="new-password" value={pin} onChange={(e) => setPin(e.target.value.slice(0, MAX_PIN_LEN))} style={LOGIN_INPUT_STYLE} className="w-full rounded-xl border px-3 py-3 text-sm outline-none" />
          </LoginField>
          <LoginField id="setupPin2" label="Ulangi PIN">
            <input id="setupPin2" type="password" inputMode="numeric" autoComplete="new-password" value={pin2} onChange={(e) => setPin2(e.target.value.slice(0, MAX_PIN_LEN))} style={LOGIN_INPUT_STYLE} className="w-full rounded-xl border px-3 py-3 text-sm outline-none" />
          </LoginField>
          <div role="alert" style={{ color: "#C2264B" }} className="text-xs mb-2 min-h-[1rem]">{error}</div>
          <button type="submit" disabled={busy} style={{ background: "#7C4DFF", opacity: busy ? 0.6 : 1 }} className="w-full py-3 rounded-xl text-sm font-semibold text-white">
            {busy ? "Menyimpan..." : "Buat akun Admin dan masuk"}
          </button>
        </form>
      </LoginShell>
    );
  }

  if (!selected) {
    return (
      <LoginShell storeName={storeName}>
        <h2 style={{ fontFamily: FONT_DISPLAY }} className="text-sm font-semibold mb-1 text-center">Siapa yang kerja sekarang?</h2>
        <p style={{ color: "#6F6A8A" }} className="text-xs mb-4 text-center">Pilih namamu, lalu masukkan PIN pribadi untuk mulai absen.</p>
        <div className="space-y-2 max-h-80 overflow-y-auto">
          {employees.map((emp) => (
            <button
              key={emp.id}
              type="button"
              onClick={() => { setSelected(emp); setPin(""); setError(""); }}
              style={{ background: "#F6F3FD", borderColor: "#E8E2F9" }}
              className="w-full text-left rounded-xl border px-3 py-2.5 flex items-center gap-3 min-h-[56px]"
            >
              <LoginAvatar name={emp.name} />
              <span className="flex-1 min-w-0 text-sm font-semibold truncate">{emp.name}</span>
              <span style={{ color: "#5B34D6", background: "#EDE7FF" }} className="text-[11px] font-semibold rounded-full px-2 py-0.5">{emp.role}</span>
            </button>
          ))}
        </div>
      </LoginShell>
    );
  }

  return (
    <LoginShell storeName={storeName}>
      <form onSubmit={submitLogin}>
        <div style={{ background: "#F6F3FD", borderColor: "#E8E2F9" }} className="rounded-xl border px-3 py-2 flex items-center gap-3 mb-4">
          <LoginAvatar name={selected.name} size={36} />
          <span className="flex-1 min-w-0">
            <span className="block text-sm font-semibold truncate">{selected.name}</span>
            <span style={{ color: "#6F6A8A" }} className="block text-[11px]">{selected.role}</span>
          </span>
          <button type="button" onClick={() => { setSelected(null); setPin(""); setError(""); }} style={{ color: "#5B34D6" }} className="text-xs font-semibold px-2 py-2">Ganti</button>
        </div>
        <label htmlFor="loginPin" className="sr-only">PIN pribadi</label>
        <input
          id="loginPin" type="password" inputMode="none" autoComplete="off" autoFocus
          value={pin} onChange={(e) => { setError(""); setPin(e.target.value.slice(0, MAX_PIN_LEN)); }}
          disabled={locked || busy} placeholder="Masukkan PIN"
          style={{ ...LOGIN_INPUT_STYLE, letterSpacing: pin ? "0.4em" : "normal" }}
          className="w-full rounded-xl border px-3 py-3 text-xl text-center outline-none mb-2"
        />
        <div role="alert" aria-live="polite" style={{ color: "#C2264B" }} className="text-xs mb-2 min-h-[1rem] text-center">
          {locked ? `Terlalu banyak percobaan. Coba lagi dalam ${secsLeft} detik.` : error}
        </div>
        <div className="grid grid-cols-3 gap-2 mb-3">
          {["1", "2", "3", "4", "5", "6", "7", "8", "9"].map((d) => (
            <button key={d} type="button" onClick={() => press(d)} disabled={locked || busy} style={{ background: "#F6F3FD", borderColor: "#E8E2F9" }} className="h-14 rounded-xl border text-xl font-semibold disabled:opacity-40">{d}</button>
          ))}
          <button type="button" aria-label="Hapus semua" onClick={() => setPin("")} disabled={locked || busy} style={{ background: "#F6F3FD", borderColor: "#E8E2F9", color: "#6F6A8A" }} className="h-14 rounded-xl border text-sm font-semibold disabled:opacity-40">Hapus</button>
          <button type="button" onClick={() => press("0")} disabled={locked || busy} style={{ background: "#F6F3FD", borderColor: "#E8E2F9" }} className="h-14 rounded-xl border text-xl font-semibold disabled:opacity-40">0</button>
          <button type="button" aria-label="Hapus satu angka" onClick={() => setPin((p) => p.slice(0, -1))} disabled={locked || busy} style={{ background: "#F6F3FD", borderColor: "#E8E2F9", color: "#6F6A8A" }} className="h-14 rounded-xl border flex items-center justify-center disabled:opacity-40"><Delete size={20} /></button>
        </div>
        <button type="submit" disabled={busy || locked || !pin} style={{ background: "#7C4DFF", opacity: busy || locked || !pin ? 0.5 : 1 }} className="w-full py-3 rounded-xl text-sm font-semibold text-white">
          {busy ? "Memproses..." : "Masuk dan absen"}
        </button>
        <p style={{ color: "#6F6A8A" }} className="text-[11px] mt-3 text-center">Lupa PIN? Minta Admin mengganti PIN di menu Karyawan.</p>
      </form>
    </LoginShell>
  );
}

function POSApp({ onLock }) {
  const [loading, setLoading] = useState(true);
  const [products, setProducts] = useState([]);
  const [transactions, setTransactions] = useState([]);
  const [customers, setCustomers] = useState([]);
  const [cashEntries, setCashEntries] = useState([]);
  const [employees, setEmployees] = useState([]);
  const [employeesOk, setEmployeesOk] = useState(true);
  const [employeesErr, setEmployeesErr] = useState("");
  const [attendance, setAttendance] = useState([]);
  const [currentEmployee, setCurrentEmployee] = useState(null);
  const [settings, setSettings] = useState({ storeName: "Toko HP Saya", address: "", phone: "", pointsPerRupiah: 10000, rupiahPerPoint: 100, taxEnabled: false, taxPercent: 11, heroImageUrl: "", heroTextDark: false });
  const [tab, setTab] = useState("sales");
  const [salesTab, setSalesTab] = useState("kasir");
  const [productTab, setProductTab] = useState("produk");
  const [laporanTab, setLaporanTab] = useState("dashboard");
  const [karyawanTab, setKaryawanTab] = useState("karyawan");
  const [cart, setCart] = useState([]);
  const [heldBills, setHeldBills] = useState([]);
  const [invoiceTx, setInvoiceTx] = useState(null);
  const [productModal, setProductModal] = useState(null); // null | 'new' | product object
  const [onlineOrders, setOnlineOrders] = useState([]);
  const [tradeIns, setTradeIns] = useState([]);
  const [ordersMissing, setOrdersMissing] = useState(false);
  const [tradeMissing, setTradeMissing] = useState(false);
  const newOrdersRef = useRef(null);
  const newTradeRef = useRef(null);

  useEffect(() => {
    (async () => {
      const [p, t, s, c, ce, empRes, att] = await Promise.all([
        fetchProducts(), fetchTransactions(), fetchSettings(), fetchCustomers(), fetchCashEntries(), fetchEmployeesChecked(), fetchAttendance(),
      ]);
      const emp = empRes.rows;
      setEmployeesOk(empRes.ok);
      setEmployeesErr(empRes.detail || "");
      setProducts(p);
      setTransactions(t);
      setSettings(s);
      setCustomers(c);
      setCashEntries(ce);
      setEmployees(emp);
      setAttendance(att);
      const savedId = localStorage.getItem("pos_employee_id");
      if (savedId) {
        const found = emp.find((e) => e.id === savedId && e.active);
        if (found) setCurrentEmployee(found);
      }
      setLoading(false);
    })();
  }, []);

  // Realtime: kalau device lain (kasir lain) mengubah data, tarik ulang data terbaru.
  useEffect(() => {
    const productsChannel = supabase
      .channel("realtime-products")
      .on("postgres_changes", { event: "*", schema: "public", table: "products" }, async () => {
        setProducts(await fetchProducts());
      })
      .subscribe();

    const txChannel = supabase
      .channel("realtime-transactions")
      .on("postgres_changes", { event: "*", schema: "public", table: "transactions" }, async () => {
        setTransactions(await fetchTransactions());
      })
      .subscribe();

    const customersChannel = supabase
      .channel("realtime-customers")
      .on("postgres_changes", { event: "*", schema: "public", table: "customers" }, async () => {
        setCustomers(await fetchCustomers());
      })
      .subscribe();

    const cashChannel = supabase
      .channel("realtime-cash-entries")
      .on("postgres_changes", { event: "*", schema: "public", table: "cash_entries" }, async () => {
        setCashEntries(await fetchCashEntries());
      })
      .subscribe();

    const employeesChannel = supabase
      .channel("realtime-employees")
      .on("postgres_changes", { event: "*", schema: "public", table: "employees" }, async () => {
        setEmployees(await fetchEmployees());
      })
      .subscribe();

    const attendanceChannel = supabase
      .channel("realtime-attendance")
      .on("postgres_changes", { event: "*", schema: "public", table: "attendance" }, async () => {
        setAttendance(await fetchAttendance());
      })
      .subscribe();

    return () => {
      supabase.removeChannel(productsChannel);
      supabase.removeChannel(txChannel);
      supabase.removeChannel(customersChannel);
      supabase.removeChannel(cashChannel);
      supabase.removeChannel(employeesChannel);
      supabase.removeChannel(attendanceChannel);
    };
  }, []);

  // Pesanan online & tukar tambah: tarik data, bunyi "ting" kalau ada yang baru masuk
  async function refreshOnline() {
    const r = await fetchOnlineOrders();
    setOnlineOrders(r.rows); setOrdersMissing(r.missing);
    const n = r.rows.filter((o) => o.status === "baru").length;
    if (newOrdersRef.current !== null && n > newOrdersRef.current) playBeep();
    newOrdersRef.current = n;
  }
  async function refreshTrade() {
    const r = await fetchTradeIns();
    setTradeIns(r.rows); setTradeMissing(r.missing);
    const n = r.rows.filter((t) => t.status === "baru").length;
    if (newTradeRef.current !== null && n > newTradeRef.current) playBeep();
    newTradeRef.current = n;
  }
  useEffect(() => {
    refreshOnline();
    refreshTrade();
    const ordersChannel = supabase
      .channel("realtime-online-orders")
      .on("postgres_changes", { event: "*", schema: "public", table: "online_orders" }, () => { refreshOnline(); })
      .subscribe();
    const tradeChannel = supabase
      .channel("realtime-trade-in")
      .on("postgres_changes", { event: "*", schema: "public", table: "trade_in_requests" }, () => { refreshTrade(); })
      .subscribe();
    const timer = setInterval(() => { if (!document.hidden) { refreshOnline(); refreshTrade(); } }, 30000);
    return () => { clearInterval(timer); supabase.removeChannel(ordersChannel); supabase.removeChannel(tradeChannel); };
  }, []);

  async function updateOrder(id, patch) {
    setOnlineOrders((rs) => rs.map((r) => (r.id === id ? { ...r, ...patch } : r)));
    if (!(await updateOnlineOrderRow(id, patch))) refreshOnline();
  }
  async function updateTrade(id, patch) {
    setTradeIns((rs) => rs.map((r) => (r.id === id ? { ...r, ...patch } : r)));
    if (!(await updateTradeInRow(id, patch))) refreshTrade();
  }

  const persistSettings = (next) => { setSettings(next); return upsertSettingsRow(next); };

  async function startShift(emp) {
    const record = { id: genId(), employeeId: emp.id, employeeName: emp.name, clockIn: new Date().toISOString(), clockOut: null, date: todayStr() };
    setAttendance((a) => [record, ...a]);
    setCurrentEmployee(emp);
    localStorage.setItem("pos_employee_id", emp.id);
    await insertAttendanceRow(record);
  }

  // Setup awal: buat Admin pertama kalau belum ada karyawan aktif sama sekali.
  async function setupFirstAdmin(name, pin) {
    const chk = await fetchEmployeesChecked();
    if (!chk.ok) return { ok: false, message: "Tidak bisa terhubung ke database. Cek koneksi internet lalu coba lagi." };
    if (chk.rows.some((e) => e.active)) {
      setEmployees(chk.rows);
      return { ok: false, message: "Sudah ada karyawan aktif. Silakan masuk dengan namamu." };
    }
    const salt = generateSalt();
    const emp = { id: genId(), name, role: "Admin", pin: await hashPin(pin, salt), pinSalt: salt, active: true };
    if (!(await upsertEmployeeRow(emp))) return { ok: false, message: "Akun gagal disimpan. Cek koneksi internet lalu coba lagi." };
    setEmployees([...chk.rows, emp]);
    await startShift(emp);
    return { ok: true };
  }

  async function handleClockOut() {
    if (!currentEmployee) return;
    if (!confirm(`Absen keluar untuk ${currentEmployee.name}?`)) return;
    const openRecord = attendance.find((a) => a.employeeId === currentEmployee.id && !a.clockOut);
    if (openRecord) {
      const updated = { ...openRecord, clockOut: new Date().toISOString() };
      setAttendance(attendance.map((a) => (a.id === openRecord.id ? updated : a)));
      await updateAttendanceRow(updated);
    }
    setCurrentEmployee(null);
    localStorage.removeItem("pos_employee_id");
  }

  const lowStockProducts = useMemo(() => products.filter(isLowStock), [products]);

  // Jaring pengaman: selama belum ada satupun karyawan aktif berperan Admin, semua orang tetep dapet akses penuh.
  const hasAnyAdmin = employees.some((e) => e.role === "Admin" && e.active);
  const isAdmin = !currentEmployee || currentEmployee.role === "Admin" || !hasAnyAdmin;

  // Kasir cuma boleh di halaman Sales > Kasir -- paksa balik ke situ kalau somehow nyasar ke tab lain.
  useEffect(() => {
    if (currentEmployee && !isAdmin) {
      setTab("sales");
      setSalesTab("kasir");
    }
  }, [currentEmployee, isAdmin]);

  const badgeCounts = {
    produk: lowStockProducts.length,
    stok: lowStockProducts.length,
    online: onlineOrders.filter((o) => o.status === "baru").length,
    tukar: tradeIns.filter((t) => t.status === "baru").length,
  };
  const navItems = [
    { id: "sales", label: "Sales", icon: ShoppingCart },
    { id: "online", label: "Online", icon: Globe },
    { id: "tukar", label: "Tukar Tambah", icon: ArrowLeftRight },
    { id: "stok", label: "Notifikasi Stok", icon: Bell },
    { id: "produk", label: "Product", icon: Package },
    { id: "karyawan", label: "Karyawan", icon: Users },
    { id: "laporan", label: "Laporan", icon: BarChart3 },
  ];

  if (loading) {
    return (
      <div style={{ ...THEME, background: "var(--bg)", color: "var(--text)", fontFamily: FONT_UI }} className="min-h-screen flex items-center justify-center">
        <div className="flex flex-col items-center gap-3">
          <img src={LOGO_DATA_URI} alt="Logo" className="w-10 h-10 object-contain animate-pulse" />
          <span style={{ color: "var(--muted)" }} className="text-sm">Memuat data toko...</span>
        </div>
      </div>
    );
  }

  const activeEmployees = employees.filter((e) => e.active);
  if (!employeesOk) {
    return (
      <LoginShell storeName={settings.storeName}>
        <div role="alert" style={{ color: "#1E1B2E" }} className="text-sm text-center mb-3">
          {/42P01|PGRST205|does not exist|schema cache/i.test(employeesErr)
            ? "Tabel karyawan belum ada di database. Jalankan file migrasi-karyawan-pastikan.sql di Supabase (SQL Editor), lalu tekan Coba lagi."
            : "Data karyawan belum bisa dimuat. Periksa koneksi internet, lalu coba lagi."}
        </div>
        {employeesErr && <div style={{ color: "#6F6A8A", background: "#F6F3FD" }} className="text-[11px] rounded-lg p-2 mb-4 break-words">Detail: {employeesErr}</div>}
        <button onClick={() => window.location.reload()} style={{ background: "#7C4DFF" }} className="w-full py-3 rounded-xl text-sm font-semibold text-white">Coba lagi</button>
      </LoginShell>
    );
  }
  if (!currentEmployee) {
    return (
      <EmployeeLoginScreen
        employees={activeEmployees}
        hadEmployees={employees.length > 0}
        storeName={settings.storeName}
        onSetup={setupFirstAdmin}
        onLogin={async (emp, plainPinToUpgrade) => {
          let empToUse = emp;
          if (plainPinToUpgrade) {
            const salt = generateSalt();
            const hash = await hashPin(plainPinToUpgrade, salt);
            empToUse = { ...emp, pin: hash, pinSalt: salt };
            setEmployees(employees.map((e) => (e.id === emp.id ? empToUse : e)));
            await upsertEmployeeRow(empToUse);
          }
          await startShift(empToUse);
        }}
      />
    );
  }

  return (
    <div style={{ ...THEME, background: "var(--bg)", color: "var(--text)", fontFamily: FONT_UI }} className="min-h-screen w-full">
      <style>{`
        @import url('https://fonts.googleapis.com/css2?family=Plus+Jakarta+Sans:wght@500;600;700;800&family=Inter:wght@400;500;600&family=JetBrains+Mono:wght@400;500;600&display=swap');
        * { box-sizing: border-box; }
        ::-webkit-scrollbar { width: 8px; height: 8px; }
        ::-webkit-scrollbar-thumb { background: var(--border); border-radius: 4px; }
        .rounded-xl, .rounded-lg { border-radius: 16px; }
        .rounded-full { border-radius: 9999px; }
        .rounded-xl, .rounded-lg, .rounded-full {
          box-shadow: 0 2px 10px rgba(124,77,255,0.06), 0 1px 2px rgba(124,77,255,0.04);
        }
        button { transition: transform 0.12s ease, opacity 0.12s ease; }
        button:active { transform: scale(0.97); }
        @media print {
          body * { visibility: hidden; }
          #print-invoice, #print-invoice * { visibility: visible; }
          #print-invoice { position: absolute; top: 0; left: 0; width: 100%; }
          .rounded-xl, .rounded-lg, .rounded-full { box-shadow: none; }
        }
      `}</style>

      <div className="flex flex-col md:flex-row min-h-screen">
        {/* Sidebar */}
        <div style={{ background: "var(--surface)", borderColor: "var(--border)" }} className="md:w-56 w-full border-b md:border-b-0 md:border-r flex md:flex-col md:sticky md:top-0 md:h-screen md:overflow-y-auto shrink-0">
          <div className="p-4 flex items-center gap-2 md:border-b" style={{ borderColor: "var(--border)" }}>
            <div style={{ background: "var(--accentSoft)" }} className="w-8 h-8 rounded-lg flex items-center justify-center shrink-0 overflow-hidden">
              <img src={LOGO_DATA_URI} alt="Logo" className="w-5 h-5 object-contain" />
            </div>
            <div className="hidden md:block overflow-hidden flex-1">
              <div style={{ fontFamily: FONT_DISPLAY }} className="text-sm font-semibold truncate">{settings.storeName || "Toko HP"}</div>
              <div style={{ color: "var(--muted)" }} className="text-xs">POS System · Online</div>
            </div>
            {onLock && (
              <button onClick={onLock} title="Kunci aplikasi" style={{ color: "var(--muted)" }} className="shrink-0">
                <LogOut size={15} />
              </button>
            )}
          </div>
          {currentEmployee && (
            <div style={{ borderColor: "var(--border)" }} className="flex items-center justify-between px-4 py-2 border-b text-xs">
              <span style={{ color: "var(--muted)" }}>Kasir: <span style={{ color: "var(--text)", fontWeight: 600 }}>{currentEmployee.name}</span></span>
              <button onClick={handleClockOut} style={{ color: "var(--danger)" }} className="font-medium">Ganti</button>
            </div>
          )}
          <nav className="flex md:flex-col flex-1 overflow-x-auto md:overflow-visible p-2 gap-1">
            {isAdmin ? (
              <>
                {navItems.map((item) => {
                  const Icon = item.icon;
                  const active = tab === item.id;
                  return (
                    <button
                      key={item.id}
                      onClick={() => setTab(item.id)}
                      style={{
                        background: active ? "var(--accentSoft)" : "transparent",
                        color: active ? "var(--accent)" : "var(--muted)",
                      }}
                      className="flex items-center gap-2 px-3 py-2 rounded-lg text-sm font-medium whitespace-nowrap shrink-0 transition-colors"
                    >
                      <Icon size={16} />
                      <span>{item.label}</span>
                      {badgeCounts[item.id] > 0 && (
                        <span style={{ background: "var(--danger)" }} className="text-xs text-white rounded-full min-w-[1rem] h-4 px-1 flex items-center justify-center ml-auto">
                          {badgeCounts[item.id]}
                        </span>
                      )}
                    </button>
                  );
                })}
                <div style={{ borderColor: "var(--border)" }} className="hidden md:block border-t my-2" />
                <button
                  onClick={() => setTab("pengaturan")}
                  style={{
                    background: tab === "pengaturan" ? "var(--accentSoft)" : "transparent",
                    color: tab === "pengaturan" ? "var(--accent)" : "var(--muted)",
                  }}
                  className="flex items-center gap-2 px-3 py-2 rounded-lg text-sm font-medium whitespace-nowrap shrink-0 transition-colors"
                >
                  <SettingsIcon size={16} />
                  <span>Pengaturan</span>
                </button>
              </>
            ) : (
              <div style={{ background: "var(--accentSoft)", color: "var(--accent)" }} className="flex items-center gap-2 px-3 py-2 rounded-lg text-sm font-medium">
                <ShoppingCart size={16} />
                <span>Kasir</span>
              </div>
            )}
          </nav>
        </div>

        {/* Main */}
        <div className="flex-1 p-4 md:p-6 overflow-x-hidden">
          {tab === "sales" && (
            <div className="space-y-4">
              {isAdmin && (
                <div style={{ background: "var(--surface)", borderColor: "var(--border)" }} className="inline-flex rounded-lg border p-1 gap-1">
                  {[
                    { id: "kasir", label: "Kasir" },
                    { id: "riwayat", label: "Riwayat" },
                    { id: "pelanggan", label: "Pelanggan" },
                  ].map((s) => (
                    <button
                      key={s.id}
                      onClick={() => setSalesTab(s.id)}
                      style={{ background: salesTab === s.id ? "var(--accent)" : "transparent", color: salesTab === s.id ? "#fff" : "var(--muted)" }}
                      className="px-4 py-1.5 rounded-md text-xs font-medium"
                    >
                      {s.label}
                    </button>
                  ))}
                </div>
              )}

              {(salesTab === "kasir" || !isAdmin) && (
                <Kasir
                  products={products}
                  cart={cart}
                  setCart={setCart}
                  settings={settings}
                  transactions={transactions}
                  customers={customers}
                  currentEmployee={currentEmployee}
                  heldBills={heldBills}
                  setHeldBills={setHeldBills}
                  onCheckout={async (tx, updatedProducts, changedIds, customerUpdate) => {
                    setTransactions([tx, ...transactions]);
                    setProducts(updatedProducts);
                    if (customerUpdate) {
                      const exists = customers.some((c) => c.id === customerUpdate.id);
                      setCustomers(exists ? customers.map((c) => (c.id === customerUpdate.id ? customerUpdate : c)) : [...customers, customerUpdate]);
                    }
                    setCart([]);
                    setInvoiceTx(tx);
                    await insertTransactionRow(tx);
                    await upsertProductsRows(updatedProducts.filter((p) => changedIds.has(p.id)));
                    if (customerUpdate) await upsertCustomerRow(customerUpdate);
                  }}
                />
              )}
              {isAdmin && salesTab === "riwayat" && (
                <Riwayat
                  transactions={transactions}
                  onOpenInvoice={setInvoiceTx}
                  onVoid={async (txId) => {
                    const tx = transactions.find((t) => t.id === txId);
                    if (!tx) return;
                    // restore only the portion of stock not already returned
                    const changedIds = new Set();
                    let nextProducts = [...products];
                    tx.items.forEach((item) => {
                      const remainingQty = item.qty - (item.returnedQty || 0);
                      if (remainingQty <= 0) return;
                      changedIds.add(item.productId);
                      nextProducts = nextProducts.map((p) => {
                        if (p.id !== item.productId) return p;
                        if (item.type === "phone") {
                          return { ...p, imeiUnits: p.imeiUnits.map((u) => (u.imei === item.imei ? { ...u, status: "available", transactionId: null } : u)) };
                        }
                        return { ...p, stockQty: (p.stockQty || 0) + remainingQty };
                      });
                    });
                    const nextTx = { ...tx, status: "dibatalkan" };
                    setProducts(nextProducts);
                    setTransactions(transactions.map((t) => (t.id === txId ? nextTx : t)));
                    await upsertProductsRows(nextProducts.filter((p) => changedIds.has(p.id)));
                    await updateTransactionRow(nextTx);
                  }}
                  onReturn={async (txId, payload) => {
                    const tx = transactions.find((t) => t.id === txId);
                    if (!tx) return;
                    const changedIds = new Set();
                    let nextProducts = [...products];
                    const updatedItems = tx.items.map((it, idx) => {
                      const match = payload.items.find((p) => p.idx === idx);
                      if (!match) return it;
                      changedIds.add(it.productId);
                      nextProducts = nextProducts.map((p) => {
                        if (p.id !== it.productId) return p;
                        if (it.type === "phone") {
                          return { ...p, imeiUnits: p.imeiUnits.map((u) => (u.imei === it.imei ? { ...u, status: "available", transactionId: null } : u)) };
                        }
                        return { ...p, stockQty: (p.stockQty || 0) + match.qty };
                      });
                      return { ...it, returnedQty: (it.returnedQty || 0) + match.qty };
                    });
                    const returnLog = { date: new Date().toISOString(), items: payload.items, reason: payload.reason };
                    const nextTx = { ...tx, items: updatedItems, returns: [...(tx.returns || []), returnLog] };
                    setProducts(nextProducts);
                    setTransactions(transactions.map((t) => (t.id === txId ? nextTx : t)));
                    await upsertProductsRows(nextProducts.filter((p) => changedIds.has(p.id)));
                    await updateTransactionRow(nextTx);
                  }}
                />
              )}
              {isAdmin && salesTab === "pelanggan" && (
                <PelangganView
                  customers={customers}
                  transactions={transactions}
                  onSave={async (c) => {
                    const exists = customers.some((x) => x.id === c.id);
                    const next = exists ? customers.map((x) => (x.id === c.id ? c : x)) : [...customers, c];
                    setCustomers(next);
                    await upsertCustomerRow(c);
                  }}
                  onDelete={async (id) => {
                    setCustomers(customers.filter((c) => c.id !== id));
                    await deleteCustomerRow(id);
                  }}
                />
              )}
            </div>
          )}

          {tab === "online" && isAdmin && <OnlineOrdersView orders={onlineOrders} missing={ordersMissing} onUpdate={updateOrder} storeName={settings.storeName} />}
          {tab === "tukar" && isAdmin && <TradeInView requests={tradeIns} missing={tradeMissing} onUpdate={updateTrade} storeName={settings.storeName} />}
          {tab === "stok" && isAdmin && <StokNotifView products={products} storeName={settings.storeName} />}

          {tab === "produk" && isAdmin && (
            <div className="space-y-4">
              <div style={{ background: "var(--surface)", borderColor: "var(--border)" }} className="inline-flex rounded-lg border p-1 gap-1">
                {[
                  { id: "produk", label: "Produk & Stok" },
                  { id: "opname", label: "Stock Opname" },
                ].map((s) => (
                  <button
                    key={s.id}
                    onClick={() => setProductTab(s.id)}
                    style={{ background: productTab === s.id ? "var(--accent)" : "transparent", color: productTab === s.id ? "#fff" : "var(--muted)" }}
                    className="px-4 py-1.5 rounded-md text-xs font-medium"
                  >
                    {s.label}
                  </button>
                ))}
              </div>

              {productTab === "produk" && (
                <ProdukView
                  products={products}
                  onSave={async (p) => {
                    const exists = products.some((x) => x.id === p.id);
                    const next = exists ? products.map((x) => (x.id === p.id ? p : x)) : [...products, p];
                    setProducts(next);
                    setProductModal(null);
                    await upsertProductsRows([p]);
                  }}
                  onDelete={async (id) => {
                    setProducts(products.filter((p) => p.id !== id));
                    await deleteProductRow(id);
                  }}
                  onImportRows={async (rows) => {
                    const { next, changedIds, summary } = mergeImportedRows(rows, products);
                    setProducts(next);
                    await upsertProductsRows(next.filter((p) => changedIds.has(p.id)));
                    return summary;
                  }}
                  onFixBrands={async (mapping) => {
                    const changedIds = new Set();
                    const next = products.map((p) => {
                      if (p.type === "phone" && mapping[p.brand]) {
                        changedIds.add(p.id);
                        return { ...p, brand: mapping[p.brand] };
                      }
                      return p;
                    });
                    setProducts(next);
                    await upsertProductsRows(next.filter((p) => changedIds.has(p.id)));
                  }}
                  modal={productModal}
                  setModal={setProductModal}
                />
              )}
              {productTab === "opname" && (
                <StockOpnameView
                  products={products}
                  onUpdateUnit={async (productId, imei, patch) => {
                    const nextProducts = products.map((p) => {
                      if (p.id !== productId) return p;
                      return { ...p, imeiUnits: (p.imeiUnits || []).map((u) => (u.imei === imei ? { ...u, ...patch } : u)) };
                    });
                    setProducts(nextProducts);
                    await upsertProductsRows(nextProducts.filter((p) => p.id === productId));
                  }}
                  onResetAll={async () => {
                    const changedIds = new Set();
                    const nextProducts = products.map((p) => {
                      if (p.type !== "phone") return p;
                      const hasAny = (p.imeiUnits || []).some((u) => u.opnameResult || u.opnameNote);
                      if (!hasAny) return p;
                      changedIds.add(p.id);
                      return { ...p, imeiUnits: p.imeiUnits.map((u) => ({ ...u, opnameResult: "", opnameNote: "", opnameDate: "" })) };
                    });
                    setProducts(nextProducts);
                    await upsertProductsRows(nextProducts.filter((p) => changedIds.has(p.id)));
                  }}
                />
              )}
            </div>
          )}

          {tab === "karyawan" && isAdmin && (
            <div className="space-y-4">
              <div style={{ background: "var(--surface)", borderColor: "var(--border)" }} className="inline-flex rounded-lg border p-1 gap-1">
                {[
                  { id: "karyawan", label: "Daftar Karyawan" },
                  { id: "absensi", label: "Absensi" },
                ].map((s) => (
                  <button
                    key={s.id}
                    onClick={() => setKaryawanTab(s.id)}
                    style={{ background: karyawanTab === s.id ? "var(--accent)" : "transparent", color: karyawanTab === s.id ? "#fff" : "var(--muted)" }}
                    className="px-4 py-1.5 rounded-md text-xs font-medium"
                  >
                    {s.label}
                  </button>
                ))}
              </div>

              {karyawanTab === "karyawan" && (
                <KaryawanView
                  employees={employees}
                  onSave={async (e) => {
                    const exists = employees.some((x) => x.id === e.id);
                    const next = exists ? employees.map((x) => (x.id === e.id ? e : x)) : [...employees, e];
                    setEmployees(next);
                    await upsertEmployeeRow(e);
                  }}
                  onDelete={async (id) => {
                    setEmployees(employees.filter((e) => e.id !== id));
                    await deleteEmployeeRow(id);
                  }}
                />
              )}
              {karyawanTab === "absensi" && <AbsensiView attendance={attendance} />}
            </div>
          )}

          {tab === "laporan" && isAdmin && (
            <div className="space-y-4">
              <div style={{ background: "var(--surface)", borderColor: "var(--border)" }} className="inline-flex rounded-lg border p-1 gap-1">
                {[
                  { id: "dashboard", label: "Dashboard" },
                  { id: "kas", label: "Kas Keuangan" },
                  { id: "kasir", label: "Per Kasir" },
                  { id: "penjualan", label: "Penjualan" },
                ].map((s) => (
                  <button
                    key={s.id}
                    onClick={() => setLaporanTab(s.id)}
                    style={{ background: laporanTab === s.id ? "var(--accent)" : "transparent", color: laporanTab === s.id ? "#fff" : "var(--muted)" }}
                    className="px-4 py-1.5 rounded-md text-xs font-medium"
                  >
                    {s.label}
                  </button>
                ))}
              </div>

              {laporanTab === "dashboard" && (
                <Dashboard
                  products={products}
                  transactions={transactions}
                  cashEntries={cashEntries}
                  onGoKasir={() => { setTab("sales"); setSalesTab("kasir"); }}
                  onOpenInvoice={setInvoiceTx}
                />
              )}
              {laporanTab === "kas" && (
                <KasKeuanganView
                  cashEntries={cashEntries}
                  transactions={transactions}
                  onSave={async (c) => {
                    const exists = cashEntries.some((x) => x.id === c.id);
                    const next = exists ? cashEntries.map((x) => (x.id === c.id ? c : x)) : [c, ...cashEntries];
                    setCashEntries(next);
                    await upsertCashEntryRow(c);
                  }}
                  onDelete={async (id) => {
                    setCashEntries(cashEntries.filter((c) => c.id !== id));
                    await deleteCashEntryRow(id);
                  }}
                />
              )}
              {laporanTab === "kasir" && <PerKasirView transactions={transactions} />}
              {laporanTab === "penjualan" && <LaporanPenjualanView transactions={transactions} />}
            </div>
          )}

          {tab === "pengaturan" && isAdmin && (
            <Pengaturan
              settings={settings}
              onSave={persistSettings}
              products={products}
              transactions={transactions}
              customers={customers}
              cashEntries={cashEntries}
              onRestore={async (data) => {
                const nextProducts = Array.isArray(data.products) ? data.products : [];
                const nextTx = Array.isArray(data.transactions) ? data.transactions : [];
                const nextCustomers = Array.isArray(data.customers) ? data.customers : [];
                const nextCashEntries = Array.isArray(data.cashEntries) ? data.cashEntries : [];
                const nextSettings = data.settings || settings;
                setProducts(nextProducts);
                setTransactions(nextTx);
                setCustomers(nextCustomers);
                setCashEntries(nextCashEntries);
                setSettings(nextSettings);
                await upsertProductsRows(nextProducts);
                await upsertTransactionsRows(nextTx);
                await upsertCustomersRows(nextCustomers);
                await upsertCashEntriesRows(nextCashEntries);
                await upsertSettingsRow(nextSettings);
              }}
            />
          )}
        </div>
      </div>

      {invoiceTx && <InvoiceModal tx={invoiceTx} settings={settings} customers={customers} onClose={() => setInvoiceTx(null)} />}
    </div>
  );
}

/* ---------------- Dashboard ---------------- */
function Dashboard({ products, transactions, cashEntries, onGoKasir, onOpenInvoice }) {
  const [range, setRange] = useState("hari");

  const validAll = useMemo(() => transactions.filter((t) => t.status !== "dibatalkan"), [transactions]);

  const allTime = useMemo(() => {
    const totalUnitStok = products.reduce((s, p) => s + availableStock(p), 0);
    const totalNilaiStok = products.reduce((s, p) => {
      if (p.type === "phone") {
        return s + (p.imeiUnits || []).filter((u) => u.status === "available").reduce((si, u) => si + (u.costPrice || 0), 0);
      }
      return s + (p.stockQty || 0) * (p.costPrice || 0);
    }, 0);
    const totalUnitTerjual = validAll.reduce((s, t) => s + t.items.reduce((si, it) => si + netItemQty(it), 0), 0);
    const totalOmzet = validAll.reduce((s, t) => s + txNetTotal(t), 0);
    const totalLabaKotor = validAll.reduce((s, t) => s + txNetProfit(t), 0);
    const totalKasMasuk = cashEntries.filter((c) => c.type === "masuk").reduce((s, c) => s + c.amount, 0);
    const totalKasKeluar = cashEntries.filter((c) => c.type === "keluar").reduce((s, c) => s + c.amount, 0);
    return { totalUnitStok, totalNilaiStok, totalUnitTerjual, totalOmzet, totalLabaKotor, saldoKas: totalKasMasuk - totalKasKeluar };
  }, [products, validAll, cashEntries]);

  const monthlyPL = useMemo(() => computeMonthlyPL(transactions, cashEntries, new Date().getFullYear()), [transactions, cashEntries]);

  const filtered = useMemo(() => {
    const now = new Date();
    return validAll.filter((t) => {
      const d = new Date(t.date);
      if (range === "hari") return d.toDateString() === now.toDateString();
      if (range === "minggu") {
        const diff = (now - d) / (1000 * 60 * 60 * 24);
        return diff <= 7;
      }
      if (range === "bulan") return d.getMonth() === now.getMonth() && d.getFullYear() === now.getFullYear();
      return true;
    });
  }, [validAll, range]);

  const revenue = filtered.reduce((s, t) => s + txNetTotal(t), 0);
  const profit = filtered.reduce((s, t) => s + txNetProfit(t), 0);
  const count = filtered.length;
  const avg = count ? revenue / count : 0;

  const chartData = useMemo(() => {
    const days = [];
    for (let i = 6; i >= 0; i--) {
      const d = new Date();
      d.setDate(d.getDate() - i);
      const key = d.toISOString().slice(0, 10);
      const label = d.toLocaleDateString("id-ID", { weekday: "short" });
      const total = transactions.filter((t) => t.status !== "dibatalkan" && t.date.slice(0, 10) === key).reduce((s, t) => s + txNetTotal(t), 0);
      days.push({ label, total });
    }
    return days;
  }, [transactions]);

  const recent = [...transactions].sort((a, b) => new Date(b.date) - new Date(a.date)).slice(0, 5);
  const lowStock = products.filter(isLowStock);

  const ranges = [
    { id: "hari", label: "Hari ini" },
    { id: "minggu", label: "7 hari" },
    { id: "bulan", label: "Bulan ini" },
    { id: "semua", label: "Semua" },
  ];

  function handleExport() {
    const wb = XLSX.utils.book_new();

    const ringkasanRows = [
      { Ringkasan: "Total Unit Stok Tersedia", Nilai: allTime.totalUnitStok },
      { Ringkasan: "Total Nilai Stok (Modal)", Nilai: allTime.totalNilaiStok },
      { Ringkasan: "Total Unit Terjual (All Time)", Nilai: allTime.totalUnitTerjual },
      { Ringkasan: "Total Omzet (All Time)", Nilai: allTime.totalOmzet },
      { Ringkasan: "Total Laba Kotor (All Time)", Nilai: allTime.totalLabaKotor },
      { Ringkasan: "Saldo Kas (Masuk - Keluar)", Nilai: allTime.saldoKas },
    ];
    const wsRingkasan = XLSX.utils.json_to_sheet(ringkasanRows);
    wsRingkasan["!cols"] = [{ wch: 30 }, { wch: 18 }];
    XLSX.utils.book_append_sheet(wb, wsRingkasan, "Ringkasan Utama");

    const wsTren = XLSX.utils.json_to_sheet(monthlyPL.map((m) => ({
      Bulan: m.label, "Total Penjualan": m.totalPenjualan, "Laba Kotor": m.labaKotor,
      "Biaya Operasional": m.biayaOperasional, "Laba Bersih": m.labaBersih,
    })));
    wsTren["!cols"] = [{ wch: 12 }, { wch: 16 }, { wch: 16 }, { wch: 16 }, { wch: 16 }];
    XLSX.utils.book_append_sheet(wb, wsTren, `Tren Bulanan ${new Date().getFullYear()}`);

    downloadWorkbook(wb, `dashboard-${todayStr()}.xlsx`);
  }

  return (
    <div className="space-y-6">
      <div className="flex items-center justify-between flex-wrap gap-3">
        <div>
          <h1 style={{ fontFamily: FONT_DISPLAY }} className="text-xl font-semibold mb-1">Dashboard</h1>
          <div style={{ color: "var(--muted)" }} className="text-xs">Ringkasan otomatis, update tiap ada transaksi baru.</div>
        </div>
        <button onClick={handleExport} style={{ background: "var(--surface2)", color: "var(--accent)", borderColor: "var(--border)" }} className="flex items-center gap-1.5 px-3 py-2 rounded-lg text-xs font-medium border shrink-0">
          <Download size={14} /> Export Excel
        </button>
      </div>

      <div>
        <div style={{ color: "var(--muted)" }} className="text-xs font-semibold mb-2">RINGKASAN UTAMA</div>
        <div className="grid grid-cols-2 lg:grid-cols-3 gap-3">
          <StatCard label="Total Unit Stok Tersedia" value={allTime.totalUnitStok} color="var(--text)" />
          <StatCard label="Total Nilai Stok (Modal)" value={rp(allTime.totalNilaiStok)} color="var(--text)" />
          <StatCard label="Total Unit Terjual (All Time)" value={allTime.totalUnitTerjual} color="var(--accent)" />
          <StatCard label="Total Omzet (All Time)" value={rp(allTime.totalOmzet)} color="var(--accent)" />
          <StatCard label="Total Laba Kotor (All Time)" value={rp(allTime.totalLabaKotor)} color="var(--success)" />
          <StatCard label="Saldo Kas (Masuk - Keluar)" value={rp(allTime.saldoKas)} color={allTime.saldoKas >= 0 ? "var(--success)" : "var(--danger)"} />
        </div>
      </div>

      <div style={{ background: "var(--surface)", borderColor: "var(--border)" }} className="rounded-xl border p-4">
        <div style={{ fontFamily: FONT_DISPLAY }} className="text-sm font-semibold mb-3">Tren Laba Bersih per Bulan ({new Date().getFullYear()})</div>
        <div style={{ height: 220 }}>
          <ResponsiveContainer width="100%" height="100%">
            <BarChart data={monthlyPL.map((m) => ({ label: m.label.slice(0, 3), labaBersih: m.labaBersih }))}>
              <CartesianGrid stroke="var(--border)" strokeDasharray="3 3" vertical={false} />
              <XAxis dataKey="label" stroke="var(--muted)" fontSize={11} axisLine={false} tickLine={false} />
              <YAxis stroke="var(--muted)" fontSize={11} axisLine={false} tickLine={false} tickFormatter={(v) => (Math.abs(v) >= 1000000 ? `${(v / 1000000).toFixed(0)}jt` : v)} />
              <Tooltip contentStyle={{ background: "var(--surface2)", border: "1px solid var(--border)", borderRadius: 8, fontSize: 12 }} formatter={(v) => [rp(v), "Laba Bersih"]} />
              <Bar dataKey="labaBersih" radius={[4, 4, 0, 0]}>
                {monthlyPL.map((m, i) => <Cell key={i} fill={m.labaBersih >= 0 ? "var(--success)" : "var(--danger)"} />)}
              </Bar>
            </BarChart>
          </ResponsiveContainer>
        </div>
      </div>

      <div className="flex items-center justify-between flex-wrap gap-3">
        <h1 style={{ fontFamily: FONT_DISPLAY }} className="text-xl font-semibold">Laporan Periode</h1>
        <div style={{ background: "var(--surface)", borderColor: "var(--border)" }} className="flex rounded-lg border p-1 gap-1">
          {ranges.map((r) => (
            <button
              key={r.id}
              onClick={() => setRange(r.id)}
              style={{ background: range === r.id ? "var(--accent)" : "transparent", color: range === r.id ? "#fff" : "var(--muted)" }}
              className="px-3 py-1.5 rounded-md text-xs font-medium"
            >
              {r.label}
            </button>
          ))}
        </div>
      </div>

      <div className="grid grid-cols-2 lg:grid-cols-4 gap-3">
        <StatCard label="Pendapatan" value={rp(revenue)} color="var(--accent)" />
        <StatCard label="Laba Kotor" value={rp(profit)} color="var(--success)" />
        <StatCard label="Transaksi" value={count} color="var(--warning)" />
        <StatCard label="Rata-rata / Transaksi" value={rp(avg)} color="var(--muted)" />
      </div>

      <div className="grid lg:grid-cols-3 gap-4">
        <div style={{ background: "var(--surface)", borderColor: "var(--border)" }} className="lg:col-span-2 rounded-xl border p-4">
          <div style={{ fontFamily: FONT_DISPLAY }} className="text-sm font-semibold mb-3">Pendapatan 7 Hari Terakhir</div>
          <div style={{ height: 220 }}>
            <ResponsiveContainer width="100%" height="100%">
              <BarChart data={chartData}>
                <CartesianGrid stroke="var(--border)" strokeDasharray="3 3" vertical={false} />
                <XAxis dataKey="label" stroke="var(--muted)" fontSize={12} axisLine={false} tickLine={false} />
                <YAxis stroke="var(--muted)" fontSize={11} axisLine={false} tickLine={false} tickFormatter={(v) => (v >= 1000000 ? `${v / 1000000}jt` : v)} />
                <Tooltip
                  contentStyle={{ background: "var(--surface2)", border: "1px solid var(--border)", borderRadius: 8, fontSize: 12 }}
                  formatter={(v) => [rp(v), "Pendapatan"]}
                />
                <Bar dataKey="total" fill="var(--accent)" radius={[4, 4, 0, 0]} />
              </BarChart>
            </ResponsiveContainer>
          </div>
        </div>

        <div style={{ background: "var(--surface)", borderColor: "var(--border)" }} className="rounded-xl border p-4">
          <div className="flex items-center gap-2 mb-3">
            <AlertTriangle size={15} style={{ color: "var(--warning)" }} />
            <div style={{ fontFamily: FONT_DISPLAY }} className="text-sm font-semibold">Stok Menipis</div>
          </div>
          {lowStock.length === 0 ? (
            <div style={{ color: "var(--muted)" }} className="text-xs">Semua stok aman.</div>
          ) : (
            <div className="space-y-2 max-h-48 overflow-y-auto">
              {lowStock.map((p) => (
                <div key={p.id} className="flex items-center justify-between text-xs">
                  <span className="truncate">{p.name}</span>
                  <span style={{ color: "var(--warning)", fontFamily: FONT_MONO }}>{availableStock(p)} unit</span>
                </div>
              ))}
            </div>
          )}
        </div>
      </div>

      <div style={{ background: "var(--surface)", borderColor: "var(--border)" }} className="rounded-xl border p-4">
        <div className="flex items-center justify-between mb-3">
          <div style={{ fontFamily: FONT_DISPLAY }} className="text-sm font-semibold">Transaksi Terbaru</div>
          <button onClick={onGoKasir} style={{ color: "var(--accent)" }} className="text-xs font-medium flex items-center gap-1">
            Buka Kasir <ChevronRight size={13} />
          </button>
        </div>
        {recent.length === 0 ? (
          <div style={{ color: "var(--muted)" }} className="text-xs py-6 text-center">Belum ada transaksi.</div>
        ) : (
          <div className="space-y-1">
            {recent.map((t) => (
              <button
                key={t.id}
                onClick={() => onOpenInvoice(t)}
                style={{ borderColor: "var(--border)" }}
                className="w-full flex items-center justify-between py-2 border-b last:border-b-0 text-sm hover:opacity-80"
              >
                <div className="text-left">
                  <div style={{ fontFamily: FONT_MONO }} className="text-xs" >{t.invoiceNo}</div>
                  <div style={{ color: "var(--muted)" }} className="text-xs">{fmtDate(t.date)}</div>
                </div>
                <div className="flex items-center gap-2">
                  {t.status === "dibatalkan" && <span style={{ color: "var(--danger)" }} className="text-xs">Dibatalkan</span>}
                  {t.status !== "dibatalkan" && txReturnStatus(t) !== "none" && (
                    <span style={{ color: "var(--warning)" }} className="text-xs">{txReturnStatus(t) === "full" ? "Retur Penuh" : "Retur Sebagian"}</span>
                  )}
                  <span style={{ fontFamily: FONT_MONO }} className="font-medium">{rp(txNetTotal(t))}</span>
                </div>
              </button>
            ))}
          </div>
        )}
      </div>
    </div>
  );
}

function StatCard({ label, value, color }) {
  return (
    <div style={{ background: "var(--surface)", borderColor: "var(--border)" }} className="rounded-xl border p-4">
      <div style={{ color: "var(--muted)" }} className="text-xs mb-1">{label}</div>
      <div style={{ fontFamily: FONT_MONO, color }} className="text-lg font-semibold">{value}</div>
    </div>
  );
}

/* ---------------- Kas Keuangan ---------------- */
function KasKeuanganView({ cashEntries, transactions, onSave, onDelete }) {
  const [year, setYear] = useState(new Date().getFullYear());

  const masukEntries = useMemo(() => cashEntries.filter((c) => c.type === "masuk").sort((a, b) => new Date(b.date) - new Date(a.date)), [cashEntries]);
  const keluarEntries = useMemo(() => cashEntries.filter((c) => c.type === "keluar").sort((a, b) => new Date(b.date) - new Date(a.date)), [cashEntries]);
  const totalMasuk = masukEntries.reduce((s, c) => s + c.amount, 0);
  const totalKeluar = keluarEntries.reduce((s, c) => s + c.amount, 0);
  const saldo = totalMasuk - totalKeluar;

  const monthlyPL = useMemo(() => computeMonthlyPL(transactions, cashEntries, year), [transactions, cashEntries, year]);
  const totalPL = monthlyPL.reduce(
    (s, m) => ({
      totalPenjualan: s.totalPenjualan + m.totalPenjualan,
      hpp: s.hpp + m.hpp,
      labaKotor: s.labaKotor + m.labaKotor,
      biayaOperasional: s.biayaOperasional + m.biayaOperasional,
      labaBersih: s.labaBersih + m.labaBersih,
    }),
    { totalPenjualan: 0, hpp: 0, labaKotor: 0, biayaOperasional: 0, labaBersih: 0 }
  );

  const availableYears = useMemo(() => {
    const years = new Set([new Date().getFullYear()]);
    transactions.forEach((t) => years.add(new Date(t.date).getFullYear()));
    cashEntries.forEach((c) => years.add(new Date(c.date).getFullYear()));
    return [...years].sort((a, b) => b - a);
  }, [transactions, cashEntries]);

  function handleExport() {
    const wb = XLSX.utils.book_new();

    const masukRows = masukEntries.map((c) => ({ Tanggal: c.date, Keterangan: c.description, Kategori: c.category, Jumlah: c.amount }));
    const wsMasuk = XLSX.utils.json_to_sheet(masukRows);
    wsMasuk["!cols"] = [{ wch: 14 }, { wch: 30 }, { wch: 18 }, { wch: 16 }];
    XLSX.utils.book_append_sheet(wb, wsMasuk, "Kas Masuk");

    const keluarRows = keluarEntries.map((c) => ({ Tanggal: c.date, Keterangan: c.description, Kategori: c.category, Jumlah: c.amount }));
    const wsKeluar = XLSX.utils.json_to_sheet(keluarRows);
    wsKeluar["!cols"] = [{ wch: 14 }, { wch: 30 }, { wch: 18 }, { wch: 16 }];
    XLSX.utils.book_append_sheet(wb, wsKeluar, "Kas Keluar");

    const plRows = monthlyPL.map((m) => ({
      Bulan: m.label, "Total Penjualan": m.totalPenjualan, "HPP (Modal Terjual)": m.hpp,
      "Laba Kotor": m.labaKotor, "Biaya Operasional": m.biayaOperasional, "Laba Bersih": m.labaBersih,
    }));
    plRows.push({
      Bulan: "TOTAL", "Total Penjualan": totalPL.totalPenjualan, "HPP (Modal Terjual)": totalPL.hpp,
      "Laba Kotor": totalPL.labaKotor, "Biaya Operasional": totalPL.biayaOperasional, "Laba Bersih": totalPL.labaBersih,
    });
    const wsPL = XLSX.utils.json_to_sheet(plRows);
    wsPL["!cols"] = [{ wch: 12 }, { wch: 16 }, { wch: 18 }, { wch: 16 }, { wch: 16 }, { wch: 16 }];
    XLSX.utils.book_append_sheet(wb, wsPL, `Laba Rugi ${year}`);

    downloadWorkbook(wb, `kas-keuangan-${year}-${todayStr()}.xlsx`);
  }

  return (
    <div className="space-y-4">
      <div className="flex items-center justify-between flex-wrap gap-3">
        <div>
          <h1 style={{ fontFamily: FONT_DISPLAY }} className="text-xl font-semibold">Kas Keuangan</h1>
          <div style={{ color: "var(--muted)" }} className="text-xs">Catat kas masuk/keluar manual — ringkasan laba rugi bulanan otomatis dari data transaksi.</div>
        </div>
        <button onClick={handleExport} style={{ background: "var(--surface2)", color: "var(--accent)", borderColor: "var(--border)" }} className="flex items-center gap-1.5 px-3 py-2 rounded-lg text-xs font-medium border shrink-0">
          <Download size={14} /> Export Excel
        </button>
      </div>

      <div className="grid grid-cols-3 gap-3">
        <StatCard label="Total Kas Masuk" value={rp(totalMasuk)} color="var(--success)" />
        <StatCard label="Total Kas Keluar" value={rp(totalKeluar)} color="var(--danger)" />
        <StatCard label="Saldo Kas" value={rp(saldo)} color={saldo >= 0 ? "var(--accent)" : "var(--danger)"} />
      </div>

      <div className="grid lg:grid-cols-2 gap-4">
        <CashLedgerCard title="Kas Masuk" type="masuk" categories={KAS_MASUK_CATEGORIES} entries={masukEntries} onSave={onSave} onDelete={onDelete} />
        <CashLedgerCard title="Kas Keluar" type="keluar" categories={KAS_KELUAR_CATEGORIES} entries={keluarEntries} onSave={onSave} onDelete={onDelete} />
      </div>

      <div style={{ background: "var(--surface)", borderColor: "var(--border)" }} className="rounded-xl border p-4">
        <div className="flex items-center justify-between mb-3 flex-wrap gap-2">
          <div style={{ fontFamily: FONT_DISPLAY }} className="text-sm font-semibold">Ringkasan Laba Rugi Bulanan</div>
          <select
            value={year} onChange={(e) => setYear(Number(e.target.value))}
            style={{ background: "var(--surface2)", color: "var(--text)", borderColor: "var(--border)" }}
            className="rounded-lg border px-2 py-1 text-xs outline-none"
          >
            {availableYears.map((y) => <option key={y} value={y}>{y}</option>)}
          </select>
        </div>
        <div className="overflow-x-auto">
          <table className="w-full text-xs" style={{ minWidth: 640 }}>
            <thead>
              <tr style={{ color: "var(--muted)", borderColor: "var(--border)" }} className="border-b text-left">
                <th className="py-2 pr-2 font-medium">Bulan</th>
                <th className="py-2 px-2 font-medium text-right">Total Penjualan</th>
                <th className="py-2 px-2 font-medium text-right">HPP (Modal Terjual)</th>
                <th className="py-2 px-2 font-medium text-right">Laba Kotor</th>
                <th className="py-2 px-2 font-medium text-right">Biaya Operasional</th>
                <th className="py-2 pl-2 font-medium text-right">Laba Bersih</th>
              </tr>
            </thead>
            <tbody>
              {monthlyPL.map((m) => (
                <tr key={m.label} style={{ borderColor: "var(--border)" }} className="border-b last:border-b-0">
                  <td className="py-1.5 pr-2">{m.label}</td>
                  <td className="py-1.5 px-2 text-right" style={{ fontFamily: FONT_MONO }}>{m.totalPenjualan ? rp(m.totalPenjualan) : "-"}</td>
                  <td className="py-1.5 px-2 text-right" style={{ fontFamily: FONT_MONO }}>{m.hpp ? rp(m.hpp) : "-"}</td>
                  <td className="py-1.5 px-2 text-right" style={{ fontFamily: FONT_MONO, color: m.labaKotor < 0 ? "var(--danger)" : "var(--text)" }}>{m.totalPenjualan ? rp(m.labaKotor) : "-"}</td>
                  <td className="py-1.5 px-2 text-right" style={{ fontFamily: FONT_MONO }}>{m.biayaOperasional ? rp(m.biayaOperasional) : "-"}</td>
                  <td className="py-1.5 pl-2 text-right font-semibold" style={{ fontFamily: FONT_MONO, color: m.labaBersih < 0 ? "var(--danger)" : "var(--success)" }}>
                    {m.totalPenjualan || m.biayaOperasional ? rp(m.labaBersih) : "-"}
                  </td>
                </tr>
              ))}
            </tbody>
            <tfoot>
              <tr style={{ borderColor: "var(--border)" }} className="border-t-2 font-semibold">
                <td className="py-2 pr-2">TOTAL</td>
                <td className="py-2 px-2 text-right" style={{ fontFamily: FONT_MONO }}>{rp(totalPL.totalPenjualan)}</td>
                <td className="py-2 px-2 text-right" style={{ fontFamily: FONT_MONO }}>{rp(totalPL.hpp)}</td>
                <td className="py-2 px-2 text-right" style={{ fontFamily: FONT_MONO, color: totalPL.labaKotor < 0 ? "var(--danger)" : "var(--text)" }}>{rp(totalPL.labaKotor)}</td>
                <td className="py-2 px-2 text-right" style={{ fontFamily: FONT_MONO }}>{rp(totalPL.biayaOperasional)}</td>
                <td className="py-2 pl-2 text-right" style={{ fontFamily: FONT_MONO, color: totalPL.labaBersih < 0 ? "var(--danger)" : "var(--success)" }}>{rp(totalPL.labaBersih)}</td>
              </tr>
            </tfoot>
          </table>
        </div>
        <div style={{ color: "var(--muted)" }} className="text-[10px] mt-2">
          *Biaya Operasional termasuk Sewa Tempat, Gaji, Operasional, Lain-lain dari Kas Keluar (di luar Pembelian Barang).
        </div>
      </div>
    </div>
  );
}

function CashLedgerCard({ title, type, categories, entries, onSave, onDelete }) {
  const [date, setDate] = useState(todayStr());
  const [description, setDescription] = useState("");
  const [category, setCategory] = useState(categories[0]);
  const [amount, setAmount] = useState("");

  function submit() {
    if (!amount || Number(amount) <= 0) return;
    onSave({ id: genId(), date, type, category, description: description.trim(), amount: Number(amount) });
    setDescription("");
    setAmount("");
  }

  return (
    <div style={{ background: "var(--surface)", borderColor: "var(--border)" }} className="rounded-xl border p-4">
      <div style={{ fontFamily: FONT_DISPLAY }} className="text-sm font-semibold mb-3">{title}</div>

      <div className="space-y-2 mb-3">
        <div className="grid grid-cols-2 gap-2">
          <input
            type="date" value={date} onChange={(e) => setDate(e.target.value)}
            style={{ background: "var(--surface2)", color: "var(--text)", borderColor: "var(--border)" }}
            className="rounded-lg border px-2 py-1.5 text-xs outline-none"
          />
          <select
            value={category} onChange={(e) => setCategory(e.target.value)}
            style={{ background: "var(--surface2)", color: "var(--text)", borderColor: "var(--border)" }}
            className="rounded-lg border px-2 py-1.5 text-xs outline-none"
          >
            {categories.map((c) => <option key={c} value={c}>{c}</option>)}
          </select>
        </div>
        <input
          value={description} onChange={(e) => setDescription(e.target.value)} placeholder="Keterangan"
          style={{ background: "var(--surface2)", color: "var(--text)", borderColor: "var(--border)" }}
          className="w-full rounded-lg border px-2 py-1.5 text-xs outline-none"
        />
        <div className="flex items-center gap-2">
          <input
            type="number" value={amount} onChange={(e) => setAmount(e.target.value)} placeholder="Jumlah (Rp)"
            style={{ background: "var(--surface2)", color: "var(--text)", borderColor: "var(--border)", fontFamily: FONT_MONO }}
            className="flex-1 rounded-lg border px-2 py-1.5 text-xs outline-none"
          />
          <button onClick={submit} style={{ background: type === "masuk" ? "var(--success)" : "var(--danger)" }} className="px-3 py-1.5 rounded-lg text-xs font-semibold text-white shrink-0">
            Tambah
          </button>
        </div>
      </div>

      <div className="space-y-1 max-h-56 overflow-y-auto">
        {entries.length === 0 && <div style={{ color: "var(--muted)" }} className="text-xs text-center py-4">Belum ada catatan.</div>}
        {entries.map((c) => (
          <div key={c.id} style={{ borderColor: "var(--border)" }} className="flex items-center justify-between gap-2 border-b last:border-b-0 py-1.5 text-xs">
            <div className="min-w-0">
              <div className="truncate">{c.description || c.category}</div>
              <div style={{ color: "var(--muted)" }} className="text-[10px]">{new Date(c.date).toLocaleDateString("id-ID", { day: "2-digit", month: "short", year: "numeric" })} · {c.category}</div>
            </div>
            <div className="flex items-center gap-2 shrink-0">
              <span style={{ fontFamily: FONT_MONO, color: type === "masuk" ? "var(--success)" : "var(--danger)" }} className="font-medium">{rp(c.amount)}</span>
              <button onClick={() => confirm("Hapus catatan ini?") && onDelete(c.id)} style={{ color: "var(--muted)" }}><Trash2 size={12} /></button>
            </div>
          </div>
        ))}
      </div>
    </div>
  );
}

/* ---------------- Karyawan ---------------- */
function KaryawanView({ employees, onSave, onDelete }) {
  const [modal, setModal] = useState(null); // null | 'new' | employee

  return (
    <div className="space-y-4">
      <div className="flex items-center justify-between flex-wrap gap-3">
        <h1 style={{ fontFamily: FONT_DISPLAY }} className="text-xl font-semibold">Daftar Karyawan</h1>
        <button
          onClick={() => setModal("new")}
          style={{ background: "var(--accent)" }}
          className="flex items-center gap-1.5 px-3 py-2 rounded-lg text-sm font-medium text-white"
        >
          <Plus size={15} /> Tambah Karyawan
        </button>
      </div>

      {employees.length === 0 ? (
        <div style={{ background: "var(--surface)", borderColor: "var(--border)", color: "var(--muted)" }} className="rounded-xl border p-10 text-center text-sm">
          Belum ada karyawan terdaftar. Selama belum ada, aplikasi bisa langsung dipakai tanpa perlu pilih nama/absen.
        </div>
      ) : (
        <div className="grid sm:grid-cols-2 lg:grid-cols-3 gap-3">
          {employees.map((e) => (
            <div key={e.id} style={{ background: "var(--surface)", borderColor: "var(--border)" }} className="rounded-xl border p-4">
              <div className="flex items-start justify-between gap-2 mb-2">
                <div className="min-w-0">
                  <div className="text-sm font-medium truncate">{e.name}</div>
                </div>
                <div className="flex items-center gap-2 shrink-0">
                  <button onClick={() => setModal(e)} style={{ color: "var(--accent)" }} className="text-xs font-medium">Kelola</button>
                  <button onClick={() => confirm(`Hapus karyawan "${e.name}"?`) && onDelete(e.id)} style={{ color: "var(--danger)" }}><Trash2 size={14} /></button>
                </div>
              </div>
              <div className="flex items-center gap-1.5 flex-wrap">
                <span
                  style={{ background: e.role === "Admin" ? "var(--accentSoft)" : "var(--surface2)", color: e.role === "Admin" ? "var(--accent)" : "var(--muted)" }}
                  className="text-xs px-2 py-0.5 rounded-full font-medium"
                >
                  {e.role === "Admin" ? "Admin / Master" : "Kasir"}
                </span>
                <span
                  style={{ background: e.active ? "var(--successSoft)" : "var(--dangerSoft)", color: e.active ? "var(--success)" : "var(--danger)" }}
                  className="text-xs px-2 py-0.5 rounded-full font-medium"
                >
                  {e.active ? "Aktif" : "Nonaktif"}
                </span>
              </div>
            </div>
          ))}
        </div>
      )}

      {modal && (
        <EmployeeModal
          employee={modal === "new" ? null : modal}
          employeesCount={employees.length}
          onClose={() => setModal(null)}
          onSave={(e) => { onSave(e); setModal(null); }}
        />
      )}
    </div>
  );
}

function EmployeeModal({ employee, employeesCount, onClose, onSave }) {
  const [name, setName] = useState(employee?.name || "");
  const [role, setRole] = useState(employee?.role || (employeesCount === 0 ? "Admin" : "Kasir"));
  const [pin, setPin] = useState("");
  const [active, setActive] = useState(employee?.active ?? true);
  const [error, setError] = useState("");
  const [saving, setSaving] = useState(false);

  async function save() {
    if (!name.trim()) return setError("Nama wajib diisi.");
    if (!employee && !pin.trim()) return setError("PIN wajib diisi buat karyawan baru.");
    if (pin.trim() && !/^\d+$/.test(pin.trim())) return setError("PIN cuma boleh angka.");
    if (pin.trim() && pin.trim().length < 4) return setError("PIN minimal 4 digit.");
    setError("");
    setSaving(true);
    let pinHash = employee?.pin || null;
    let pinSalt = employee?.pinSalt || null;
    if (pin.trim()) {
      pinSalt = generateSalt();
      pinHash = await hashPin(pin.trim(), pinSalt);
    }
    onSave({ id: employee?.id || genId(), name: name.trim(), role, pin: pinHash, pinSalt, active });
    setSaving(false);
  }

  return (
    <div className="fixed inset-0 z-50 flex items-center justify-center p-4" style={{ background: "rgba(0,0,0,0.6)" }}>
      <div style={{ background: "var(--surface)", borderColor: "var(--border)" }} className="rounded-xl border p-5 w-full max-w-sm">
        <div className="flex items-center justify-between mb-4">
          <div style={{ fontFamily: FONT_DISPLAY }} className="text-sm font-semibold">{employee ? "Kelola Karyawan" : "Tambah Karyawan"}</div>
          <button onClick={onClose}><X size={16} style={{ color: "var(--muted)" }} /></button>
        </div>
        <div className="space-y-3">
          <Field label="Nama"><Input value={name} onChange={setName} placeholder="Nama karyawan" /></Field>
          <Field label="Peran">
            <select
              value={role} onChange={(e) => setRole(e.target.value)}
              style={{ background: "var(--surface2)", color: "var(--text)", borderColor: "var(--border)" }}
              className="w-full rounded-lg border px-3 py-2 text-sm outline-none"
            >
              <option value="Admin">Admin / Master (akses semua)</option>
              <option value="Kasir">Kasir (cuma jualan & absen)</option>
            </select>
          </Field>
          <Field label={employee ? "PIN Baru (kosongkan kalau gak diganti)" : "PIN Pribadi (min. 4 digit)"}>
            <Input value={pin} onChange={setPin} placeholder={employee ? "••••" : "1234"} type="password" />
          </Field>
          <label className="flex items-center gap-2 text-xs" style={{ color: "var(--text)" }}>
            <input type="checkbox" checked={active} onChange={(e) => setActive(e.target.checked)} />
            Aktif (bisa login & absen)
          </label>
          {error && <div style={{ color: "var(--danger)" }} className="text-xs">{error}</div>}
          <button onClick={save} disabled={saving} style={{ background: "var(--accent)", opacity: saving ? 0.6 : 1 }} className="w-full py-2.5 rounded-lg text-sm font-semibold text-white">
            {saving ? "Menyimpan..." : "Simpan"}
          </button>
        </div>
      </div>
    </div>
  );
}

function AbsensiView({ attendance }) {
  const [query, setQuery] = useState("");

  function duration(a) {
    const start = new Date(a.clockIn);
    const end = a.clockOut ? new Date(a.clockOut) : new Date();
    const mins = Math.max(0, Math.round((end - start) / 60000));
    const h = Math.floor(mins / 60), m = mins % 60;
    return `${h}j ${m}m`;
  }

  const filtered = attendance.filter((a) => {
    const q = query.trim().toLowerCase();
    return !q || a.employeeName.toLowerCase().includes(q);
  });

  return (
    <div className="space-y-4">
      <h1 style={{ fontFamily: FONT_DISPLAY }} className="text-xl font-semibold">Riwayat Absensi</h1>
      <div style={{ background: "var(--surface)", borderColor: "var(--border)" }} className="rounded-xl border p-2 flex items-center gap-2 max-w-sm">
        <Search size={15} style={{ color: "var(--muted)" }} />
        <input value={query} onChange={(e) => setQuery(e.target.value)} placeholder="Cari nama karyawan..." style={{ color: "var(--text)" }} className="bg-transparent outline-none text-sm flex-1" />
      </div>

      <div style={{ background: "var(--surface)", borderColor: "var(--border)" }} className="rounded-xl border divide-y">
        {filtered.length === 0 && <div style={{ color: "var(--muted)" }} className="text-sm text-center py-10">Belum ada riwayat absensi.</div>}
        {filtered.map((a) => (
          <div key={a.id} style={{ borderColor: "var(--border)" }} className="flex items-center justify-between p-3 gap-2 flex-wrap">
            <div>
              <div className="text-sm font-medium">{a.employeeName}</div>
              <div style={{ color: "var(--muted)" }} className="text-xs">
                {new Date(a.clockIn).toLocaleDateString("id-ID", { day: "2-digit", month: "short", year: "numeric" })} ·{" "}
                Masuk {new Date(a.clockIn).toLocaleTimeString("id-ID", { hour: "2-digit", minute: "2-digit" })}
                {a.clockOut ? ` · Keluar ${new Date(a.clockOut).toLocaleTimeString("id-ID", { hour: "2-digit", minute: "2-digit" })}` : ""}
              </div>
            </div>
            <div className="text-right">
              {!a.clockOut && (
                <span style={{ background: "var(--successSoft)", color: "var(--success)" }} className="text-xs px-2 py-0.5 rounded-full font-medium">
                  Masih bekerja
                </span>
              )}
              <div style={{ fontFamily: FONT_MONO, color: "var(--muted)" }} className="text-xs mt-0.5">{duration(a)}</div>
            </div>
          </div>
        ))}
      </div>
    </div>
  );
}

function PerKasirView({ transactions }) {
  const [range, setRange] = useState("bulan");

  const filtered = useMemo(() => {
    const valid = transactions.filter((t) => t.status !== "dibatalkan");
    const now = new Date();
    return valid.filter((t) => {
      const d = new Date(t.date);
      if (range === "hari") return d.toDateString() === now.toDateString();
      if (range === "minggu") return (now - d) / (1000 * 60 * 60 * 24) <= 7;
      if (range === "bulan") return d.getMonth() === now.getMonth() && d.getFullYear() === now.getFullYear();
      return true;
    });
  }, [transactions, range]);

  const perEmployee = useMemo(() => {
    const map = new Map();
    filtered.forEach((t) => {
      const key = t.employeeId || "none";
      const name = t.employeeName || "Tanpa Kasir";
      if (!map.has(key)) map.set(key, { id: key, name, count: 0, omzet: 0, labaKotor: 0, unitTerjual: 0 });
      const e = map.get(key);
      e.count += 1;
      e.omzet += txNetTotal(t);
      e.labaKotor += txNetProfit(t);
      e.unitTerjual += t.items.reduce((s, it) => s + netItemQty(it), 0);
    });
    return [...map.values()].sort((a, b) => b.omzet - a.omzet);
  }, [filtered]);

  const ranges = [
    { id: "hari", label: "Hari ini" },
    { id: "minggu", label: "7 hari" },
    { id: "bulan", label: "Bulan ini" },
    { id: "semua", label: "Semua" },
  ];

  function handleExport() {
    const rows = perEmployee.map((e) => ({
      Kasir: e.name, Transaksi: e.count, "Unit Terjual": e.unitTerjual, Omzet: e.omzet, "Laba Kotor": e.labaKotor,
    }));
    const ws = XLSX.utils.json_to_sheet(rows);
    ws["!cols"] = [{ wch: 20 }, { wch: 12 }, { wch: 14 }, { wch: 16 }, { wch: 16 }];
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Per Kasir");
    downloadWorkbook(wb, `laporan-per-kasir-${todayStr()}.xlsx`);
  }

  return (
    <div className="space-y-4">
      <div className="flex items-center justify-between flex-wrap gap-3">
        <h1 style={{ fontFamily: FONT_DISPLAY }} className="text-xl font-semibold">Laporan per Kasir</h1>
        <div className="flex items-center gap-2 flex-wrap">
          <div style={{ background: "var(--surface)", borderColor: "var(--border)" }} className="flex rounded-lg border p-1 gap-1">
            {ranges.map((r) => (
              <button
                key={r.id}
                onClick={() => setRange(r.id)}
                style={{ background: range === r.id ? "var(--accent)" : "transparent", color: range === r.id ? "#fff" : "var(--muted)" }}
                className="px-3 py-1.5 rounded-md text-xs font-medium"
              >
                {r.label}
              </button>
            ))}
          </div>
          <button onClick={handleExport} style={{ background: "var(--surface2)", color: "var(--accent)", borderColor: "var(--border)" }} className="flex items-center gap-1.5 px-3 py-2 rounded-lg text-xs font-medium border">
            <Download size={14} /> Export Excel
          </button>
        </div>
      </div>

      {perEmployee.length === 0 ? (
        <div style={{ background: "var(--surface)", borderColor: "var(--border)", color: "var(--muted)" }} className="rounded-xl border p-10 text-center text-sm">
          Belum ada transaksi di periode ini.
        </div>
      ) : (
        <>
          <div style={{ background: "var(--surface)", borderColor: "var(--border)" }} className="rounded-xl border p-4">
            <div style={{ fontFamily: FONT_DISPLAY }} className="text-sm font-semibold mb-3">Omzet per Kasir</div>
            <div style={{ height: Math.max(160, perEmployee.length * 44) }}>
              <ResponsiveContainer width="100%" height="100%">
                <BarChart data={perEmployee} layout="vertical" margin={{ left: 8 }}>
                  <CartesianGrid stroke="var(--border)" strokeDasharray="3 3" horizontal={false} />
                  <XAxis type="number" stroke="var(--muted)" fontSize={11} axisLine={false} tickLine={false} tickFormatter={(v) => (v >= 1000000 ? `${(v / 1000000).toFixed(0)}jt` : v)} />
                  <YAxis type="category" dataKey="name" stroke="var(--muted)" fontSize={11} axisLine={false} tickLine={false} width={90} />
                  <Tooltip contentStyle={{ background: "var(--surface2)", border: "1px solid var(--border)", borderRadius: 8, fontSize: 12 }} formatter={(v) => [rp(v), "Omzet"]} />
                  <Bar dataKey="omzet" fill="var(--accent)" radius={[0, 4, 4, 0]} />
                </BarChart>
              </ResponsiveContainer>
            </div>
          </div>

          <div className="space-y-2">
            {perEmployee.map((e, idx) => (
              <div key={e.id} style={{ background: "var(--surface)", borderColor: "var(--border)" }} className="rounded-xl border p-4 flex items-center gap-3">
                <div
                  style={{ background: idx === 0 ? "var(--warningSoft)" : "var(--surface2)", color: idx === 0 ? "var(--warning)" : "var(--muted)" }}
                  className="w-8 h-8 rounded-full flex items-center justify-center text-sm font-bold shrink-0"
                >
                  {idx + 1}
                </div>
                <div className="flex-1 min-w-0">
                  <div className="text-sm font-medium truncate">{e.name}</div>
                  <div style={{ color: "var(--muted)" }} className="text-xs">{e.count} transaksi · {e.unitTerjual} unit terjual</div>
                </div>
                <div className="text-right shrink-0">
                  <div style={{ fontFamily: FONT_MONO, color: "var(--accent)" }} className="text-sm font-semibold">{rp(e.omzet)}</div>
                  <div style={{ fontFamily: FONT_MONO, color: "var(--success)" }} className="text-xs">Laba: {rp(e.labaKotor)}</div>
                </div>
              </div>
            ))}
          </div>
        </>
      )}
    </div>
  );
}

function LaporanPenjualanView({ transactions }) {
  const [range, setRange] = useState("bulan");

  const filtered = useMemo(() => {
    const valid = transactions.filter((t) => t.status !== "dibatalkan");
    const now = new Date();
    return valid.filter((t) => {
      const d = new Date(t.date);
      if (range === "hari") return d.toDateString() === now.toDateString();
      if (range === "minggu") return (now - d) / (1000 * 60 * 60 * 24) <= 7;
      if (range === "bulan") return d.getMonth() === now.getMonth() && d.getFullYear() === now.getFullYear();
      return true;
    });
  }, [transactions, range]);

  const allProductSales = useMemo(() => {
    const map = new Map();
    filtered.forEach((t) => {
      t.items.forEach((it) => {
        const qty = netItemQty(it);
        if (qty <= 0) return;
        if (!map.has(it.name)) map.set(it.name, { name: it.name, qty: 0, revenue: 0 });
        const e = map.get(it.name);
        e.qty += qty;
        e.revenue += it.price * qty;
      });
    });
    return [...map.values()].sort((a, b) => b.qty - a.qty);
  }, [filtered]);
  const productSales = useMemo(() => allProductSales.slice(0, 10), [allProductSales]);

  const paymentBreakdown = useMemo(() => {
    const map = new Map();
    filtered.forEach((t) => {
      const key = t.paymentMethod || "Lainnya";
      map.set(key, (map.get(key) || 0) + txNetTotal(t));
    });
    const totalAll = [...map.values()].reduce((s, v) => s + v, 0);
    return [...map.entries()].map(([method, amount]) => ({ method, amount, pct: totalAll ? Math.round((amount / totalAll) * 100) : 0 })).sort((a, b) => b.amount - a.amount);
  }, [filtered]);

  const dailySales = useMemo(() => {
    const map = new Map();
    filtered.forEach((t) => {
      const key = t.date.slice(0, 10);
      if (!map.has(key)) map.set(key, { date: key, count: 0, revenue: 0 });
      const e = map.get(key);
      e.count += 1;
      e.revenue += txNetTotal(t);
    });
    return [...map.values()].sort((a, b) => new Date(b.date) - new Date(a.date));
  }, [filtered]);

  const ranges = [
    { id: "hari", label: "Hari ini" },
    { id: "minggu", label: "7 hari" },
    { id: "bulan", label: "Bulan ini" },
    { id: "semua", label: "Semua" },
  ];

  function handleExport() {
    const wb = XLSX.utils.book_new();

    const wsProduk = XLSX.utils.json_to_sheet(allProductSales.map((p) => ({ Produk: p.name, "Qty Terjual": p.qty, Pendapatan: p.revenue })));
    wsProduk["!cols"] = [{ wch: 28 }, { wch: 14 }, { wch: 16 }];
    XLSX.utils.book_append_sheet(wb, wsProduk, "Produk Terlaris");

    const wsMetode = XLSX.utils.json_to_sheet(paymentBreakdown.map((p) => ({ "Metode Bayar": p.method, Jumlah: p.amount, Persentase: `${p.pct}%` })));
    wsMetode["!cols"] = [{ wch: 18 }, { wch: 16 }, { wch: 12 }];
    XLSX.utils.book_append_sheet(wb, wsMetode, "Metode Pembayaran");

    const wsHarian = XLSX.utils.json_to_sheet(dailySales.map((d) => ({ Tanggal: d.date, Transaksi: d.count, Pendapatan: d.revenue })));
    wsHarian["!cols"] = [{ wch: 14 }, { wch: 12 }, { wch: 16 }];
    XLSX.utils.book_append_sheet(wb, wsHarian, "Penjualan Harian");

    downloadWorkbook(wb, `laporan-penjualan-${todayStr()}.xlsx`);
  }

  return (
    <div className="space-y-4">
      <div className="flex items-center justify-between flex-wrap gap-3">
        <h1 style={{ fontFamily: FONT_DISPLAY }} className="text-xl font-semibold">Laporan Penjualan</h1>
        <div className="flex items-center gap-2 flex-wrap">
          <div style={{ background: "var(--surface)", borderColor: "var(--border)" }} className="flex rounded-lg border p-1 gap-1">
            {ranges.map((r) => (
              <button
                key={r.id}
                onClick={() => setRange(r.id)}
                style={{ background: range === r.id ? "var(--accent)" : "transparent", color: range === r.id ? "#fff" : "var(--muted)" }}
                className="px-3 py-1.5 rounded-md text-xs font-medium"
              >
                {r.label}
              </button>
            ))}
          </div>
          <button onClick={handleExport} style={{ background: "var(--surface2)", color: "var(--accent)", borderColor: "var(--border)" }} className="flex items-center gap-1.5 px-3 py-2 rounded-lg text-xs font-medium border">
            <Download size={14} /> Export Excel
          </button>
        </div>
      </div>

      <div className="grid lg:grid-cols-2 gap-4">
        <div style={{ background: "var(--surface)", borderColor: "var(--border)" }} className="rounded-xl border p-4">
          <div style={{ fontFamily: FONT_DISPLAY }} className="text-sm font-semibold mb-3">Produk Terlaris</div>
          {productSales.length === 0 ? (
            <div style={{ color: "var(--muted)" }} className="text-xs text-center py-6">Belum ada penjualan di periode ini.</div>
          ) : (
            <div className="space-y-2">
              {productSales.map((p, idx) => (
                <div key={p.name} className="flex items-center justify-between gap-2 text-xs">
                  <div className="flex items-center gap-2 min-w-0">
                    <span style={{ color: "var(--muted)" }} className="shrink-0">{idx + 1}.</span>
                    <span className="truncate">{p.name}</span>
                  </div>
                  <div className="text-right shrink-0">
                    <div style={{ fontFamily: FONT_MONO, color: "var(--accent)" }} className="font-medium">{rp(p.revenue)}</div>
                    <div style={{ color: "var(--muted)" }} className="text-[10px]">{p.qty} terjual</div>
                  </div>
                </div>
              ))}
            </div>
          )}
        </div>

        <div style={{ background: "var(--surface)", borderColor: "var(--border)" }} className="rounded-xl border p-4">
          <div style={{ fontFamily: FONT_DISPLAY }} className="text-sm font-semibold mb-3">Metode Pembayaran</div>
          {paymentBreakdown.length === 0 ? (
            <div style={{ color: "var(--muted)" }} className="text-xs text-center py-6">Belum ada penjualan di periode ini.</div>
          ) : (
            <div className="space-y-2.5">
              {paymentBreakdown.map((p) => (
                <div key={p.method}>
                  <div className="flex items-center justify-between text-xs mb-1">
                    <span>{p.method}</span>
                    <span style={{ fontFamily: FONT_MONO, color: "var(--muted)" }}>{rp(p.amount)} · {p.pct}%</span>
                  </div>
                  <div style={{ background: "var(--surface2)" }} className="h-1.5 rounded-full overflow-hidden">
                    <div style={{ background: "var(--accent)", width: `${p.pct}%` }} className="h-full rounded-full" />
                  </div>
                </div>
              ))}
            </div>
          )}
        </div>
      </div>

      <div style={{ background: "var(--surface)", borderColor: "var(--border)" }} className="rounded-xl border p-4">
        <div style={{ fontFamily: FONT_DISPLAY }} className="text-sm font-semibold mb-3">Penjualan Harian</div>
        {dailySales.length === 0 ? (
          <div style={{ color: "var(--muted)" }} className="text-xs text-center py-6">Belum ada penjualan di periode ini.</div>
        ) : (
          <div className="max-h-80 overflow-y-auto space-y-1">
            {dailySales.map((d) => (
              <div key={d.date} style={{ borderColor: "var(--border)" }} className="flex items-center justify-between text-xs border-b last:border-b-0 py-1.5">
                <span>{new Date(d.date).toLocaleDateString("id-ID", { weekday: "short", day: "2-digit", month: "short", year: "numeric" })}</span>
                <span style={{ color: "var(--muted)" }}>{d.count} transaksi</span>
                <span style={{ fontFamily: FONT_MONO, color: "var(--accent)" }} className="font-medium">{rp(d.revenue)}</span>
              </div>
            ))}
          </div>
        )}
      </div>
    </div>
  );
}

/* ---------------- Kasir ---------------- */
function Kasir({ products, cart, setCart, settings, transactions, customers, currentEmployee, heldBills, setHeldBills, onCheckout }) {
  const [query, setQuery] = useState("");
  const [imeiPicker, setImeiPicker] = useState(null); // product
  const [selectedCustomer, setSelectedCustomer] = useState(null);
  const [customerQuery, setCustomerQuery] = useState("");
  const [showCustomerPicker, setShowCustomerPicker] = useState(false);
  const [pointsToRedeem, setPointsToRedeem] = useState(0);
  const [newCustomerPhone, setNewCustomerPhone] = useState("");
  const [referral, setReferral] = useState("");
  const [discount, setDiscount] = useState(0);
  const [payMethod, setPayMethod] = useState("Tunai");
  const [cashGiven, setCashGiven] = useState("");
  const [error, setError] = useState("");
  const [submitting, setSubmitting] = useState(false);
  const [showHeldPanel, setShowHeldPanel] = useState(false);

  const rupiahPerPoint = settings.rupiahPerPoint || 100;
  const pointsPerRupiah = settings.pointsPerRupiah || 10000;

  function holdCurrentBill() {
    if (cart.length === 0) return;
    const label = selectedCustomer ? selectedCustomer.name : (customerQuery.trim() || `Bill ${heldBills.length + 1}`);
    const held = { id: genId(), label, cart: [...cart], customer: selectedCustomer, customerQueryText: customerQuery, createdAt: new Date().toISOString() };
    setHeldBills((h) => [...h, held]);
    setCart([]);
    setSelectedCustomer(null);
    setCustomerQuery("");
    setNewCustomerPhone("");
    setPointsToRedeem(0);
    setDiscount(0);
    setCashGiven("");
    setReferral("");
  }

  function resumeHeldBill(id) {
    const held = heldBills.find((h) => h.id === id);
    if (!held) return;
    if (cart.length > 0) {
      const currentLabel = selectedCustomer ? selectedCustomer.name : (customerQuery.trim() || `Bill ${heldBills.length + 1}`);
      const currentHeld = { id: genId(), label: currentLabel, cart: [...cart], customer: selectedCustomer, customerQueryText: customerQuery, createdAt: new Date().toISOString() };
      setHeldBills((h) => [...h.filter((x) => x.id !== id), currentHeld]);
    } else {
      setHeldBills((h) => h.filter((x) => x.id !== id));
    }
    setCart(held.cart);
    setSelectedCustomer(held.customer);
    setCustomerQuery(held.customerQueryText || "");
    setDiscount(0);
    setPointsToRedeem(0);
    setShowHeldPanel(false);
  }

  function deleteHeldBill(id) {
    setHeldBills((h) => h.filter((x) => x.id !== id));
  }

  const [activeFolder, setActiveFolder] = useState(null); // null | 'phone' | 'accessory'
  const [activeBrand, setActiveBrand] = useState(null);
  const [categoryFilter, setCategoryFilter] = useState("Semua");

  const folderCounts = useMemo(() => {
    let phone = 0, accessory = 0;
    products.forEach((p) => {
      if (availableStock(p) <= 0) return;
      if (p.type === "phone") phone++; else accessory++;
    });
    return { phone, accessory };
  }, [products]);

  const brandFolders = useMemo(() => {
    if (!activeFolder) return [];
    const map = new Map();
    products.forEach((p) => {
      if (p.type !== activeFolder || availableStock(p) <= 0) return;
      const b = p.brand || "Lainnya";
      map.set(b, (map.get(b) || 0) + 1);
    });
    return [...map.entries()].map(([brand, count]) => ({ brand, count })).sort((a, b) => a.brand.localeCompare(b.brand));
  }, [products, activeFolder]);

  const categoryOptions = useMemo(() => {
    const cats = new Set();
    products.forEach((p) => { if (p.type === activeFolder && (p.brand || "Lainnya") === activeBrand && p.category) cats.add(p.category); });
    return ["Semua", ...Array.from(cats).sort()];
  }, [products, activeFolder, activeBrand]);

  const filteredProducts = useMemo(() => {
    const q = query.trim().toLowerCase();
    return products
      .filter((p) => p.type === activeFolder)
      .filter((p) => (p.brand || "Lainnya") === activeBrand)
      .filter((p) => availableStock(p) > 0)
      .filter((p) => categoryFilter === "Semua" || p.category === categoryFilter)
      .filter((p) => !q || p.name.toLowerCase().includes(q) || (p.brand || "").toLowerCase().includes(q) || (p.category || "").toLowerCase().includes(q));
  }, [products, query, categoryFilter, activeFolder, activeBrand]);

  const matchingCustomers = useMemo(() => {
    const q = customerQuery.trim().toLowerCase();
    if (!q) return [];
    return customers.filter((c) => c.name.toLowerCase().includes(q) || (c.phone || "").includes(q)).slice(0, 5);
  }, [customers, customerQuery]);

  const subtotal = cart.reduce((s, l) => s + l.price * l.qty, 0);
  const afterDiscount = Math.max(0, subtotal - (Number(discount) || 0));
  const maxRedeemablePoints = selectedCustomer ? Math.min(selectedCustomer.points, Math.floor(afterDiscount / rupiahPerPoint)) : 0;
  const actualPointsRedeemed = Math.min(Number(pointsToRedeem) || 0, maxRedeemablePoints);
  const pointsDiscount = actualPointsRedeemed * rupiahPerPoint;
  const total = Math.max(0, afterDiscount - pointsDiscount);
  const taxAmount = settings.taxEnabled ? Math.round(total * ((settings.taxPercent || 0) / 100)) : 0;
  const grandTotal = total + taxAmount;
  const pointsEarned = Math.floor(total / pointsPerRupiah);
  const change = payMethod === "Tunai" ? Math.max(0, (Number(cashGiven) || 0) - grandTotal) : 0;

  function addAccessory(p) {
    setCart((c) => {
      const existing = c.find((l) => l.productId === p.id);
      if (existing) {
        if (existing.qty >= availableStock(p)) return c;
        return c.map((l) => (l.productId === p.id ? { ...l, qty: l.qty + 1 } : l));
      }
      return [...c, { lineId: genId(), productId: p.id, name: p.name, type: "accessory", qty: 1, price: p.sellPrice, cost: p.costPrice, stockMax: availableStock(p) }];
    });
  }
  function addPhoneUnit(p, imei, color, condition, completeness, sellPrice, costPrice) {
    if (cart.some((l) => l.type === "phone" && l.imei === imei)) {
      setImeiPicker(null);
      return;
    }
    setCart((c) => [...c, { lineId: genId(), productId: p.id, name: p.name, type: "phone", imei, color: color || "", condition: condition || "", completeness: completeness || "", qty: 1, price: sellPrice || 0, cost: costPrice || 0 }]);
    setImeiPicker(null);
  }
  function removeLine(lineId) { setCart((c) => c.filter((l) => l.lineId !== lineId)); }
  function updateLinePrice(lineId, newPrice) {
    setCart((c) => c.map((l) => (l.lineId === lineId ? { ...l, price: Math.max(0, newPrice) } : l)));
  }
  function changeQty(lineId, delta) {
    setCart((c) =>
      c.map((l) => {
        if (l.lineId !== lineId || l.type !== "accessory") return l;
        const nextQty = Math.min(Math.max(1, l.qty + delta), l.stockMax);
        return { ...l, qty: nextQty };
      })
    );
  }

  async function checkout() {
    setError("");
    if (cart.length === 0) return setError("Keranjang masih kosong.");
    if (payMethod === "Tunai" && (Number(cashGiven) || 0) < grandTotal) return setError("Uang tunai kurang dari total belanja.");

    setSubmitting(true);
    try {
      // Cek ulang stok langsung ke server, biar gak bentrok kalau kasir lain baru saja jual barang yang sama
      const productIds = [...new Set(cart.map((l) => l.productId))];
      const { data: freshRows, error: fetchErr } = await supabase.from("products").select("*").in("id", productIds);
      if (fetchErr) { setError("Gagal memeriksa stok terbaru. Coba lagi."); setSubmitting(false); return; }
      const freshProducts = freshRows.map(rowToProduct);

      for (const l of cart) {
        const fp = freshProducts.find((p) => p.id === l.productId);
        if (!fp) { setError(`Produk "${l.name}" tidak ditemukan lagi.`); setSubmitting(false); return; }
        if (l.type === "phone") {
          const unit = (fp.imeiUnits || []).find((u) => u.imei === l.imei);
          if (!unit || unit.status !== "available") {
            setError(`Unit IMEI ${l.imei} baru saja terjual di kasir lain. Hapus dari keranjang dan pilih unit lain.`);
            setSubmitting(false);
            return;
          }
        } else {
          const sameProductQty = cart.filter((c) => c.productId === l.productId).reduce((s, c) => s + c.qty, 0);
          if (sameProductQty > (fp.stockQty || 0)) {
            setError(`Stok "${l.name}" tinggal ${fp.stockQty}, tapi di keranjang ada ${sameProductQty}. Sesuaikan dulu.`);
            setSubmitting(false);
            return;
          }
        }
      }

      // Tentukan siapa pembelinya: pelanggan yang dipilih dari daftar, pelanggan lama yang cocok nama/HP-nya,
      // atau bikin data pelanggan baru otomatis dari nama yang diketik -- biar gak perlu input manual di CRM.
      let customerId = null;
      let finalCustomerName = "Umum";
      let customerUpdate = null;

      if (selectedCustomer) {
        finalCustomerName = selectedCustomer.name;
        customerId = selectedCustomer.id;
        customerUpdate = { ...selectedCustomer, points: Math.max(0, selectedCustomer.points - actualPointsRedeemed + pointsEarned) };
      } else if (customerQuery.trim()) {
        const typedName = customerQuery.trim();
        const typedPhone = newCustomerPhone.trim();
        const existing = customers.find(
          (c) => (typedPhone && c.phone && c.phone.trim() === typedPhone) || c.name.trim().toLowerCase() === typedName.toLowerCase()
        );
        if (existing) {
          finalCustomerName = existing.name;
          customerId = existing.id;
          customerUpdate = { ...existing, points: existing.points + pointsEarned };
        } else {
          const newCustomer = { id: genId(), name: typedName, phone: typedPhone, email: "", address: "", notes: "", points: pointsEarned };
          finalCustomerName = typedName;
          customerId = newCustomer.id;
          customerUpdate = newCustomer;
        }
      }

      const invSeq = transactions.filter((t) => t.date.slice(0, 10) === todayStr()).length + 1;
      const invoiceNo = `INV-${todayStr().replace(/-/g, "")}-${String(invSeq).padStart(3, "0")}`;
      const tx = {
        id: genId(),
        invoiceNo,
        date: new Date().toISOString(),
        customerId,
        customerName: finalCustomerName,
        referral: referral.trim() || null,
        employeeId: currentEmployee?.id || null,
        employeeName: currentEmployee?.name || null,
        items: cart.map((l) => ({ productId: l.productId, name: l.name, type: l.type, imei: l.imei || null, color: l.color || null, condition: l.condition || null, completeness: l.completeness || null, qty: l.qty, price: l.price, cost: l.cost, returnedQty: 0 })),
        subtotal,
        discount: Number(discount) || 0,
        pointsRedeemed: actualPointsRedeemed,
        pointsDiscount,
        pointsEarned,
        total,
        tax: taxAmount,
        taxPercent: settings.taxEnabled ? (settings.taxPercent || 0) : 0,
        grandTotal,
        paymentMethod: payMethod,
        cashGiven: payMethod === "Tunai" ? Number(cashGiven) || 0 : grandTotal,
        change: payMethod === "Tunai" ? change : 0,
        status: "selesai",
      };

      // Basis-nya produk versi terbaru dari server (bukan yang mungkin sudah basi di state lokal)
      let nextProducts = products.map((p) => freshProducts.find((f) => f.id === p.id) || p);
      cart.forEach((l) => {
        nextProducts = nextProducts.map((p) => {
          if (p.id !== l.productId) return p;
          if (l.type === "phone") {
            return { ...p, imeiUnits: p.imeiUnits.map((u) => (u.imei === l.imei ? { ...u, status: "sold", transactionId: tx.id } : u)) };
          }
          return { ...p, stockQty: (p.stockQty || 0) - l.qty };
        });
      });

      const changedIds = new Set(cart.map((l) => l.productId));
      await onCheckout(tx, nextProducts, changedIds, customerUpdate);
      setSelectedCustomer(null); setCustomerQuery(""); setNewCustomerPhone(""); setPointsToRedeem(0); setReferral("");
      setDiscount(0); setCashGiven(""); setPayMethod("Tunai");
    } finally {
      setSubmitting(false);
    }
  }

  return (
    <div className="grid lg:grid-cols-3 gap-4 h-full">
      <div className="lg:col-span-2 space-y-3">
        <h1 style={{ fontFamily: FONT_DISPLAY }} className="text-xl font-semibold">Kasir</h1>

        {activeFolder === null ? (
          <div className="grid sm:grid-cols-2 gap-3 max-w-lg">
            <button
              onClick={() => { setActiveFolder("phone"); setActiveBrand(null); setQuery(""); setCategoryFilter("Semua"); }}
              style={{ background: "var(--surface)", borderColor: "var(--border)" }}
              className="rounded-xl border p-5 text-left hover:opacity-90 transition-opacity"
            >
              <div style={{ background: "var(--accentSoft)" }} className="w-11 h-11 rounded-xl flex items-center justify-center mb-3">
                <Smartphone size={20} style={{ color: "var(--accent)" }} />
              </div>
              <div style={{ fontFamily: FONT_DISPLAY }} className="text-sm font-semibold mb-0.5">Handphone</div>
              <div style={{ color: "var(--muted)" }} className="text-xs">{folderCounts.phone} produk tersedia</div>
            </button>
            <button
              onClick={() => { setActiveFolder("accessory"); setActiveBrand(null); setQuery(""); setCategoryFilter("Semua"); }}
              style={{ background: "var(--surface)", borderColor: "var(--border)" }}
              className="rounded-xl border p-5 text-left hover:opacity-90 transition-opacity"
            >
              <div style={{ background: "var(--accentSoft)" }} className="w-11 h-11 rounded-xl flex items-center justify-center mb-3">
                <Package size={20} style={{ color: "var(--accent)" }} />
              </div>
              <div style={{ fontFamily: FONT_DISPLAY }} className="text-sm font-semibold mb-0.5">Aksesoris</div>
              <div style={{ color: "var(--muted)" }} className="text-xs">{folderCounts.accessory} produk tersedia</div>
            </button>
          </div>
        ) : activeBrand === null ? (
          <>
            <button onClick={() => setActiveFolder(null)} style={{ color: "var(--accent)" }} className="flex items-center gap-1 text-xs font-medium">
              <ChevronLeft size={14} /> Kembali ke folder
            </button>
            <div style={{ fontFamily: FONT_DISPLAY }} className="text-lg font-semibold flex items-center gap-2">
              {activeFolder === "phone" ? <Smartphone size={16} style={{ color: "var(--accent)" }} /> : <Package size={16} style={{ color: "var(--accent)" }} />}
              {activeFolder === "phone" ? "Handphone" : "Aksesoris"} · Pilih Merek
            </div>
            {brandFolders.length === 0 ? (
              <div style={{ background: "var(--surface)", borderColor: "var(--border)", color: "var(--muted)" }} className="rounded-xl border text-sm text-center py-10">
                Belum ada produk di folder ini.
              </div>
            ) : (
              <div className="grid sm:grid-cols-2 gap-2">
                {brandFolders.map((b) => (
                  <button
                    key={b.brand}
                    onClick={() => { setActiveBrand(b.brand); setQuery(""); setCategoryFilter("Semua"); }}
                    style={{ background: "var(--surface)", borderColor: "var(--border)" }}
                    className="rounded-xl border p-4 text-left hover:opacity-90 transition-opacity flex items-center justify-between"
                  >
                    <span className="text-sm font-medium">{b.brand}</span>
                    <span style={{ color: "var(--muted)" }} className="text-xs">{b.count} produk</span>
                  </button>
                ))}
              </div>
            )}
          </>
        ) : (
          <>
            <button onClick={() => setActiveBrand(null)} style={{ color: "var(--accent)" }} className="flex items-center gap-1 text-xs font-medium">
              <ChevronLeft size={14} /> Kembali ke {activeFolder === "phone" ? "Handphone" : "Aksesoris"}
            </button>

            <div style={{ background: "var(--surface)", borderColor: "var(--border)" }} className="rounded-xl border p-2 flex items-center gap-2">
              <Search size={16} style={{ color: "var(--muted)" }} />
              <input
                value={query}
                onChange={(e) => setQuery(e.target.value)}
                placeholder={`Cari di ${activeBrand}...`}
                style={{ color: "var(--text)" }}
                className="bg-transparent outline-none text-sm flex-1"
              />
            </div>

            {categoryOptions.length > 2 && (
              <div className="flex items-center gap-1.5 overflow-x-auto pb-1">
                {categoryOptions.map((c) => (
                  <button
                    key={c}
                    onClick={() => setCategoryFilter(c)}
                    style={{ background: categoryFilter === c ? "var(--accent)" : "var(--surface)", color: categoryFilter === c ? "#fff" : "var(--muted)", borderColor: "var(--border)" }}
                    className="px-3 py-1.5 rounded-lg text-xs font-medium border whitespace-nowrap shrink-0"
                  >
                    {c}
                  </button>
                ))}
              </div>
            )}

            <div className="grid sm:grid-cols-2 gap-2 max-h-[65vh] overflow-y-auto pr-1">
              {filteredProducts.length === 0 && (
                <div style={{ color: "var(--muted)" }} className="text-sm col-span-2 text-center py-8">Produk tidak ditemukan atau stok habis.</div>
              )}
              {filteredProducts.map((p) => (
                <KasirProductTile key={p.id} p={p} onClick={() => (p.type === "phone" ? setImeiPicker(p) : addAccessory(p))} />
              ))}
            </div>
          </>
        )}
      </div>

      {/* Cart */}
      <div style={{ background: "var(--surface)", borderColor: "var(--border)" }} className="rounded-xl border p-4 flex flex-col h-fit lg:sticky lg:top-4">
        <div className="flex items-center justify-between mb-3">
          <div style={{ fontFamily: FONT_DISPLAY }} className="text-sm font-semibold flex items-center gap-2">
            <ShoppingCart size={15} /> Keranjang ({cart.length})
          </div>
          <div className="flex items-center gap-2">
            {heldBills.length > 0 && (
              <button onClick={() => setShowHeldPanel(true)} style={{ background: "var(--warningSoft)", color: "var(--warning)" }} className="text-[10px] font-medium px-2 py-1 rounded-lg flex items-center gap-1">
                <Clock size={11} /> {heldBills.length} Ditahan
              </button>
            )}
            {cart.length > 0 && (
              <button onClick={holdCurrentBill} style={{ color: "var(--muted)" }} className="text-[10px] font-medium underline">Tahan</button>
            )}
          </div>
        </div>

        <div className="space-y-2 max-h-64 overflow-y-auto mb-3">
          {cart.length === 0 && <div style={{ color: "var(--muted)" }} className="text-xs text-center py-6">Belum ada item.</div>}
          {cart.map((l) => (
            <div key={l.lineId} style={{ borderColor: "var(--border)" }} className="flex items-center justify-between gap-2 pb-2 border-b last:border-b-0">
              <div className="min-w-0">
                <div className="text-xs font-medium truncate">{l.name}</div>
                {l.imei && <div style={{ color: "var(--muted)", fontFamily: FONT_MONO }} className="text-[10px]">IMEI: {l.imei}{l.color && ` · ${l.color}`}{l.condition && ` · ${l.condition}`}{l.completeness && ` · ${l.completeness}`}</div>}
                <div className="flex items-center gap-1 mt-0.5">
                  <span style={{ color: "var(--muted)" }} className="text-[10px]">Rp</span>
                  <input
                    type="number" value={l.price} onChange={(e) => updateLinePrice(l.lineId, Number(e.target.value) || 0)}
                    style={{ background: "var(--surface2)", color: "var(--accent)", borderColor: "var(--border)", fontFamily: FONT_MONO }}
                    className="w-24 rounded border px-1.5 py-0.5 text-xs outline-none"
                  />
                </div>
              </div>
              <div className="flex items-center gap-1 shrink-0">
                {l.type === "accessory" && (
                  <>
                    <button onClick={() => changeQty(l.lineId, -1)} style={{ background: "var(--surface2)" }} className="w-5 h-5 rounded flex items-center justify-center"><Minus size={10} /></button>
                    <span style={{ fontFamily: FONT_MONO }} className="text-xs w-4 text-center">{l.qty}</span>
                    <button onClick={() => changeQty(l.lineId, 1)} style={{ background: "var(--surface2)" }} className="w-5 h-5 rounded flex items-center justify-center"><Plus size={10} /></button>
                  </>
                )}
                <button onClick={() => removeLine(l.lineId)} style={{ color: "var(--danger)" }} className="ml-1"><Trash2 size={13} /></button>
              </div>
            </div>
          ))}
        </div>

        <div className="relative mb-2">
          {selectedCustomer ? (
            <div style={{ background: "var(--successSoft)", borderColor: "var(--border)" }} className="rounded-lg border p-2 flex items-center justify-between">
              <div>
                <div className="text-xs font-medium">{selectedCustomer.name}</div>
                <div style={{ color: "var(--success)" }} className="text-[10px]">Poin: {selectedCustomer.points}</div>
              </div>
              <button onClick={() => { setSelectedCustomer(null); setPointsToRedeem(0); setNewCustomerPhone(""); }} style={{ color: "var(--danger)" }} className="text-xs font-medium">Ganti</button>
            </div>
          ) : (
            <>
              <input
                value={customerQuery}
                onChange={(e) => { setCustomerQuery(e.target.value); setShowCustomerPicker(true); }}
                onFocus={() => setShowCustomerPicker(true)}
                placeholder="Cari / nama pelanggan (opsional)"
                style={{ background: "var(--surface2)", color: "var(--text)", borderColor: "var(--border)" }}
                className="w-full rounded-lg border px-3 py-2 text-xs outline-none"
              />
              {showCustomerPicker && matchingCustomers.length > 0 && (
                <div style={{ background: "var(--surface2)", borderColor: "var(--border)" }} className="absolute z-10 w-full mt-1 rounded-lg border max-h-32 overflow-y-auto">
                  {matchingCustomers.map((c) => (
                    <button
                      key={c.id}
                      onClick={() => { setSelectedCustomer(c); setCustomerQuery(""); setNewCustomerPhone(""); setShowCustomerPicker(false); }}
                      className="w-full text-left px-3 py-2 text-xs hover:opacity-80"
                    >
                      {c.name} <span style={{ color: "var(--muted)" }}>· {c.phone || "-"} · {c.points} poin</span>
                    </button>
                  ))}
                </div>
              )}
              {customerQuery.trim() && (
                <div className="mt-1.5">
                  <input
                    value={newCustomerPhone}
                    onChange={(e) => setNewCustomerPhone(e.target.value)}
                    placeholder="No. HP (opsional, biar tersimpan di data pelanggan)"
                    style={{ background: "var(--surface2)", color: "var(--text)", borderColor: "var(--border)" }}
                    className="w-full rounded-lg border px-3 py-2 text-xs outline-none"
                  />
                  <div style={{ color: "var(--muted)" }} className="text-[10px] mt-1">
                    Nama baru otomatis kesimpen ke data pelanggan pas transaksi ini dibayar.
                  </div>
                </div>
              )}
            </>
          )}
        </div>

        <input
          value={referral}
          onChange={(e) => setReferral(e.target.value)}
          placeholder="Referral (opsional, siapa yang referensiin)"
          style={{ background: "var(--surface2)", color: "var(--text)", borderColor: "var(--border)" }}
          className="w-full rounded-lg border px-3 py-2 text-xs outline-none mb-2"
        />

        {selectedCustomer && selectedCustomer.points > 0 && (
          <div className="flex items-center gap-2 mb-2">
            <span style={{ color: "var(--muted)" }} className="text-xs">Pakai poin</span>
            <input
              type="number" min="0" max={maxRedeemablePoints} value={pointsToRedeem}
              onChange={(e) => setPointsToRedeem(Math.min(Math.max(0, Number(e.target.value) || 0), maxRedeemablePoints))}
              style={{ background: "var(--surface2)", color: "var(--text)", borderColor: "var(--border)", fontFamily: FONT_MONO }}
              className="w-16 rounded border px-2 py-1 text-xs outline-none"
            />
            <span style={{ color: "var(--muted)" }} className="text-[10px]">dari {selectedCustomer.points} poin</span>
          </div>
        )}

        <div className="flex items-center justify-between text-xs mb-1" style={{ color: "var(--muted)" }}>
          <span>Subtotal</span><span style={{ fontFamily: FONT_MONO }}>{rp(subtotal)}</span>
        </div>
        <div className="flex items-center justify-between text-xs mb-2 gap-2">
          <span style={{ color: "var(--muted)" }}>Diskon</span>
          <input
            type="number" min="0" value={discount} onChange={(e) => setDiscount(e.target.value)}
            style={{ background: "var(--surface2)", color: "var(--text)", borderColor: "var(--border)", fontFamily: FONT_MONO }}
            className="w-24 rounded border px-2 py-1 text-right text-xs outline-none"
          />
        </div>
        {pointsDiscount > 0 && (
          <div className="flex items-center justify-between text-xs mb-2" style={{ color: "var(--success)" }}>
            <span>Diskon poin ({actualPointsRedeemed} poin)</span><span style={{ fontFamily: FONT_MONO }}>-{rp(pointsDiscount)}</span>
          </div>
        )}
        {taxAmount > 0 && (
          <div className="flex items-center justify-between text-xs mb-2" style={{ color: "var(--muted)" }}>
            <span>PPN ({settings.taxPercent}%)</span><span style={{ fontFamily: FONT_MONO }}>{rp(taxAmount)}</span>
          </div>
        )}
        <div className="flex items-center justify-between text-sm font-semibold mb-1">
          <span>Total</span><span style={{ fontFamily: FONT_MONO, color: "var(--accent)" }}>{rp(grandTotal)}</span>
        </div>
        {pointsEarned > 0 && (
          <div className="flex items-center justify-between text-xs mb-3" style={{ color: "var(--muted)" }}>
            <span>Poin didapat</span><span style={{ fontFamily: FONT_MONO }}>+{pointsEarned}</span>
          </div>
        )}
        {pointsEarned === 0 && <div className="mb-3" />}

        <div className="grid grid-cols-2 gap-1 mb-2">
          {PAYMENT_OPTIONS.map((m) => (
            <button
              key={m}
              onClick={() => setPayMethod(m)}
              style={{ background: payMethod === m ? "var(--accent)" : "var(--surface2)", color: payMethod === m ? "#fff" : "var(--muted)" }}
              className="text-[10px] py-1.5 rounded-md font-medium px-1"
            >
              {m}
            </button>
          ))}
        </div>

        {payMethod === "Tunai" && (
          <div className="mb-2">
            <input
              type="number" min="0" value={cashGiven} onChange={(e) => setCashGiven(e.target.value)}
              placeholder="Jumlah uang diterima"
              style={{ background: "var(--surface2)", color: "var(--text)", borderColor: "var(--border)", fontFamily: FONT_MONO }}
              className="w-full rounded-lg border px-3 py-2 text-xs outline-none"
            />
            {Number(cashGiven) > 0 && (
              <div className="flex items-center justify-between text-xs mt-1" style={{ color: "var(--success)" }}>
                <span>Kembalian</span><span style={{ fontFamily: FONT_MONO }}>{rp(change)}</span>
              </div>
            )}
          </div>
        )}

        {error && <div style={{ color: "var(--danger)" }} className="text-xs mb-2">{error}</div>}

        <button
          onClick={checkout}
          disabled={submitting}
          style={{ background: "var(--accent)", opacity: submitting ? 0.6 : 1 }}
          className="w-full py-2.5 rounded-lg text-sm font-semibold text-white flex items-center justify-center gap-2"
        >
          <Check size={15} /> {submitting ? "Memproses..." : "Bayar & Cetak Invoice"}
        </button>
      </div>

      {imeiPicker && (
        <ImeiPickerModal
          product={imeiPicker}
          cartImeis={new Set(cart.filter((l) => l.type === "phone").map((l) => l.imei))}
          onClose={() => setImeiPicker(null)}
          onPick={(imei, color, condition, completeness, sellPrice, costPrice) => addPhoneUnit(imeiPicker, imei, color, condition, completeness, sellPrice, costPrice)}
        />
      )}

      {showHeldPanel && (
        <div className="fixed inset-0 z-50 flex items-center justify-center p-4" style={{ background: "rgba(0,0,0,0.6)" }}>
          <div style={{ background: "var(--surface)", borderColor: "var(--border)" }} className="rounded-xl border p-4 w-full max-w-sm max-h-[80vh] overflow-y-auto">
            <div className="flex items-center justify-between mb-3">
              <div style={{ fontFamily: FONT_DISPLAY }} className="text-sm font-semibold flex items-center gap-1.5"><Clock size={15} /> Tagihan Ditahan</div>
              <button onClick={() => setShowHeldPanel(false)}><X size={16} style={{ color: "var(--muted)" }} /></button>
            </div>
            {heldBills.length === 0 ? (
              <div style={{ color: "var(--muted)" }} className="text-xs text-center py-6">Gak ada tagihan yang ditahan.</div>
            ) : (
              <div className="space-y-2">
                {heldBills.map((h) => {
                  const total = h.cart.reduce((s, l) => s + l.price * l.qty, 0);
                  return (
                    <div key={h.id} style={{ background: "var(--surface2)", borderColor: "var(--border)" }} className="rounded-lg border p-3">
                      <div className="flex items-center justify-between mb-1 gap-2">
                        <span className="text-sm font-medium truncate">{h.label}</span>
                        <span style={{ fontFamily: FONT_MONO, color: "var(--accent)" }} className="text-sm font-semibold shrink-0">{rp(total)}</span>
                      </div>
                      <div style={{ color: "var(--muted)" }} className="text-xs mb-2">
                        {h.cart.length} item · ditahan {new Date(h.createdAt).toLocaleTimeString("id-ID", { hour: "2-digit", minute: "2-digit" })}
                      </div>
                      <div className="flex items-center gap-2">
                        <button onClick={() => resumeHeldBill(h.id)} style={{ background: "var(--accent)" }} className="flex-1 py-1.5 rounded-lg text-xs font-medium text-white">Lanjutkan</button>
                        <button onClick={() => confirm("Hapus tagihan ini?") && deleteHeldBill(h.id)} style={{ color: "var(--danger)" }}><Trash2 size={14} /></button>
                      </div>
                    </div>
                  );
                })}
              </div>
            )}
          </div>
        </div>
      )}
    </div>
  );
}

function KasirProductTile({ p, onClick }) {
  return (
    <button
      onClick={onClick}
      style={{ background: "var(--surface)", borderColor: "var(--border)" }}
      className="text-left rounded-xl border overflow-hidden hover:opacity-90 transition-opacity"
    >
      <div style={{ background: "linear-gradient(135deg, #FFFFFF, var(--surface2))" }} className="w-full h-28 flex items-center justify-center overflow-hidden p-2.5">
        {p.imageUrl ? (
          <img src={p.imageUrl} alt={p.name} className="max-w-full max-h-full object-contain" style={{ filter: "drop-shadow(0 6px 10px rgba(124,77,255,0.16))" }} />
        ) : (
          <Smartphone size={24} style={{ color: "var(--border)" }} />
        )}
      </div>
      <div className="p-3">
        <div className="flex items-start justify-between gap-2">
          <div className="min-w-0">
            <div className="text-sm font-medium truncate">{p.name}</div>
            <div style={{ color: "var(--muted)" }} className="text-xs truncate">{p.brand} · {p.category}</div>
          </div>
          {p.type === "phone" && <Smartphone size={14} style={{ color: "var(--accent)" }} className="shrink-0" />}
        </div>
        <div className="flex items-center justify-between mt-2">
          <span style={{ fontFamily: FONT_MONO, color: "var(--accent)" }} className="text-sm font-semibold">{priceDisplay(p)}</span>
          <span style={{ color: isLowStock(p) ? "var(--warning)" : "var(--muted)", fontFamily: FONT_MONO }} className="text-xs">
            Stok {availableStock(p)}
          </span>
        </div>
      </div>
    </button>
  );
}

function ImeiPickerModal({ product, cartImeis, onClose, onPick }) {
  const units = (product.imeiUnits || []).filter((u) => u.status === "available" && !(cartImeis && cartImeis.has(u.imei)));
  return (
    <div className="fixed inset-0 z-50 flex items-center justify-center p-4" style={{ background: "rgba(0,0,0,0.6)" }}>
      <div style={{ background: "var(--surface)", borderColor: "var(--border)" }} className="rounded-xl border p-4 w-full max-w-sm max-h-[80vh] overflow-y-auto">
        <div className="flex items-center justify-between mb-3">
          <div style={{ fontFamily: FONT_DISPLAY }} className="text-sm font-semibold">Pilih Unit — {product.name}</div>
          <button onClick={onClose}><X size={16} style={{ color: "var(--muted)" }} /></button>
        </div>
        <div className="space-y-2">
          {units.length === 0 && <div style={{ color: "var(--muted)" }} className="text-xs">Tidak ada unit tersedia.</div>}
          {units.map((u) => (
            <button
              key={u.imei}
              onClick={() => onPick(u.imei, u.color, u.condition, u.completeness, u.sellPrice, u.costPrice)}
              style={{ background: "var(--surface2)", borderColor: "var(--border)" }}
              className="w-full flex items-center justify-between rounded-lg border px-3 py-2 text-left gap-2"
            >
              <span style={{ fontFamily: FONT_MONO }} className="text-xs min-w-0 truncate">
                {u.imei}
                {u.color && <span style={{ color: "var(--muted)" }}> · {u.color}</span>}
                {u.condition && <span style={{ color: "var(--muted)" }}> · {u.condition}</span>}
                {u.completeness && <span style={{ color: "var(--muted)" }}> · {u.completeness}</span>}
              </span>
              <div className="flex items-center gap-1.5 shrink-0">
                <span style={{ fontFamily: FONT_MONO, color: "var(--accent)" }} className="text-xs font-semibold">{rp(u.sellPrice || 0)}</span>
                <ChevronRight size={13} style={{ color: "var(--muted)" }} />
              </div>
            </button>
          ))}
        </div>
      </div>
    </div>
  );
}

/* ---------------- Produk & Stok ---------------- */
function ProdukView({ products, onSave, onDelete, onImportRows, onFixBrands, modal, setModal }) {
  const [activeFolder, setActiveFolder] = useState(null); // null | 'phone' | 'accessory'
  const [activeBrand, setActiveBrand] = useState(null);
  const [query, setQuery] = useState("");
  const [importing, setImporting] = useState(false);
  const [importMsg, setImportMsg] = useState("");
  const filtered = products
    .filter((p) => p.type === activeFolder)
    .filter((p) => (p.brand || "Lainnya") === activeBrand)
    .filter((p) => {
      const q = query.trim().toLowerCase();
      return !q || p.name.toLowerCase().includes(q) || (p.brand || "").toLowerCase().includes(q);
    });
  const folderCounts = useMemo(() => {
    let phone = 0, accessory = 0;
    products.forEach((p) => { if (p.type === "phone") phone++; else accessory++; });
    return { phone, accessory };
  }, [products]);
  const brandFolders = useMemo(() => {
    if (!activeFolder) return [];
    const map = new Map();
    products.forEach((p) => {
      if (p.type !== activeFolder) return;
      const b = p.brand || "Lainnya";
      map.set(b, (map.get(b) || 0) + 1);
    });
    return [...map.entries()].map(([brand, count]) => ({ brand, count })).sort((a, b) => a.brand.localeCompare(b.brand));
  }, [products, activeFolder]);
  const nonStandardBrands = useMemo(() => {
    const map = new Map();
    products.forEach((p) => {
      if (p.type !== "phone" || !p.brand || BRAND_OPTIONS.includes(p.brand)) return;
      map.set(p.brand, (map.get(p.brand) || 0) + 1);
    });
    return [...map.entries()].map(([brand, count]) => ({ brand, count }));
  }, [products]);

  function handleExport() {
    downloadWorkbook(buildExportWorkbook(products), `stok-produk-${todayStr()}.xlsx`);
  }
  function handleTemplate() {
    downloadWorkbook(buildTemplateWorkbook(), "template-import-produk.xlsx");
  }
  async function handleImportFile(e) {
    const file = e.target.files[0];
    if (!file) return;
    e.target.value = "";
    setImportMsg("");
    setImporting(true);
    try {
      const rows = await readWorkbookFile(file);
      const summary = await onImportRows(rows);
      setImportMsg(
        `Berhasil: ${summary.created} produk baru, ${summary.updated} produk ter-update, ${summary.addedUnits} unit IMEI ditambah (${summary.skippedUnits} dilewati karena udah ada), ${summary.addedStock} stok aksesoris ditambah.`
      );
    } catch (err) {
      setImportMsg("Gagal membaca file. Pastikan formatnya sesuai template.");
    } finally {
      setImporting(false);
    }
  }

  return (
    <div className="space-y-4">
      <div className="flex items-center justify-between flex-wrap gap-3">
        <h1 style={{ fontFamily: FONT_DISPLAY }} className="text-xl font-semibold">Produk & Stok</h1>
        <div className="flex items-center gap-2 flex-wrap">
          <button onClick={handleTemplate} style={{ background: "var(--surface2)", color: "var(--muted)", borderColor: "var(--border)" }} className="flex items-center gap-1.5 px-3 py-2 rounded-lg text-xs font-medium border">
            <FileSpreadsheet size={14} /> Template
          </button>
          <button onClick={handleExport} style={{ background: "var(--surface2)", color: "var(--accent)", borderColor: "var(--border)" }} className="flex items-center gap-1.5 px-3 py-2 rounded-lg text-xs font-medium border">
            <Download size={14} /> Export Excel
          </button>
          <label style={{ background: "var(--surface2)", color: "var(--text)", borderColor: "var(--border)", opacity: importing ? 0.6 : 1 }} className="flex items-center gap-1.5 px-3 py-2 rounded-lg text-xs font-medium border cursor-pointer">
            <Upload size={14} /> {importing ? "Memproses..." : "Import Excel"}
            <input type="file" accept=".xlsx,.xls" onChange={handleImportFile} disabled={importing} className="hidden" />
          </label>
          <button
            onClick={() => setModal("new")}
            style={{ background: "var(--accent)" }}
            className="flex items-center gap-1.5 px-3 py-2 rounded-lg text-sm font-medium text-white"
          >
            <Plus size={15} /> Tambah Produk
          </button>
        </div>
      </div>

      {importMsg && (
        <div style={{ background: "var(--surface)", borderColor: "var(--border)", color: importMsg.startsWith("Gagal") ? "var(--danger)" : "var(--success)" }} className="rounded-lg border px-3 py-2 text-xs">
          {importMsg}
        </div>
      )}

      {nonStandardBrands.length > 0 && <BrandFixPanel nonStandardBrands={nonStandardBrands} onApply={onFixBrands} />}

      <div style={{ background: "var(--surface)", borderColor: "var(--border)" }} className="rounded-xl border p-2 flex items-center gap-2 max-w-sm">
        <Search size={15} style={{ color: "var(--muted)" }} />
        <input value={query} onChange={(e) => setQuery(e.target.value)} placeholder="Cari produk..." style={{ color: "var(--text)" }} className="bg-transparent outline-none text-sm flex-1" />
      </div>

      {activeFolder === null ? (
        <div className="grid sm:grid-cols-2 gap-3 max-w-lg">
          <button
            onClick={() => { setActiveFolder("phone"); setActiveBrand(null); setQuery(""); }}
            style={{ background: "var(--surface)", borderColor: "var(--border)" }}
            className="rounded-xl border p-5 text-left hover:opacity-90 transition-opacity"
          >
            <div style={{ background: "var(--accentSoft)" }} className="w-11 h-11 rounded-xl flex items-center justify-center mb-3">
              <Smartphone size={20} style={{ color: "var(--accent)" }} />
            </div>
            <div style={{ fontFamily: FONT_DISPLAY }} className="text-sm font-semibold mb-0.5">Handphone</div>
            <div style={{ color: "var(--muted)" }} className="text-xs">{folderCounts.phone} produk</div>
          </button>
          <button
            onClick={() => { setActiveFolder("accessory"); setActiveBrand(null); setQuery(""); }}
            style={{ background: "var(--surface)", borderColor: "var(--border)" }}
            className="rounded-xl border p-5 text-left hover:opacity-90 transition-opacity"
          >
            <div style={{ background: "var(--accentSoft)" }} className="w-11 h-11 rounded-xl flex items-center justify-center mb-3">
              <Package size={20} style={{ color: "var(--accent)" }} />
            </div>
            <div style={{ fontFamily: FONT_DISPLAY }} className="text-sm font-semibold mb-0.5">Aksesoris</div>
            <div style={{ color: "var(--muted)" }} className="text-xs">{folderCounts.accessory} produk</div>
          </button>
        </div>
      ) : activeBrand === null ? (
        <>
          <button onClick={() => setActiveFolder(null)} style={{ color: "var(--accent)" }} className="flex items-center gap-1 text-xs font-medium">
            <ChevronLeft size={14} /> Kembali ke folder
          </button>
          <div style={{ fontFamily: FONT_DISPLAY }} className="text-lg font-semibold flex items-center gap-2">
            {activeFolder === "phone" ? <Smartphone size={16} style={{ color: "var(--accent)" }} /> : <Package size={16} style={{ color: "var(--accent)" }} />}
            {activeFolder === "phone" ? "Handphone" : "Aksesoris"} · Pilih Merek
          </div>
          {brandFolders.length === 0 ? (
            <div style={{ background: "var(--surface)", borderColor: "var(--border)", color: "var(--muted)" }} className="rounded-xl border text-sm text-center py-10">
              Belum ada produk di folder ini.
            </div>
          ) : (
            <div className="grid sm:grid-cols-2 lg:grid-cols-3 gap-2">
              {brandFolders.map((b) => (
                <button
                  key={b.brand}
                  onClick={() => { setActiveBrand(b.brand); setQuery(""); }}
                  style={{ background: "var(--surface)", borderColor: "var(--border)" }}
                  className="rounded-xl border p-4 text-left hover:opacity-90 transition-opacity flex items-center justify-between"
                >
                  <span className="text-sm font-medium">{b.brand}</span>
                  <span style={{ color: "var(--muted)" }} className="text-xs">{b.count} produk</span>
                </button>
              ))}
            </div>
          )}
        </>
      ) : (
        <>
          <button onClick={() => setActiveBrand(null)} style={{ color: "var(--accent)" }} className="flex items-center gap-1 text-xs font-medium">
            <ChevronLeft size={14} /> Kembali ke {activeFolder === "phone" ? "Handphone" : "Aksesoris"}
          </button>
          <div style={{ fontFamily: FONT_DISPLAY }} className="text-lg font-semibold">{activeBrand}</div>

          {filtered.length === 0 && (
            <div style={{ background: "var(--surface)", borderColor: "var(--border)", color: "var(--muted)" }} className="rounded-xl border text-sm text-center py-10">
              Belum ada produk di folder ini.
            </div>
          )}
          <div className="grid sm:grid-cols-2 lg:grid-cols-3 gap-3">
            {filtered.map((p) => <ProductCard key={p.id} p={p} setModal={setModal} onDelete={onDelete} />)}
          </div>
        </>
      )}

      {modal && <ProductModal product={modal === "new" ? null : modal} defaultType={activeFolder || "phone"} defaultBrand={activeBrand} onClose={() => setModal(null)} onSave={onSave} />}
    </div>
  );
}

function BrandFixPanel({ nonStandardBrands, onApply }) {
  const [mapping, setMapping] = useState(() => {
    const initial = {};
    nonStandardBrands.forEach(({ brand }) => {
      if (brand.toLowerCase() === "apple") initial[brand] = "iPhone";
      else {
        const match = BRAND_OPTIONS.find((b) => b.toLowerCase() === brand.toLowerCase());
        if (match) initial[brand] = match;
      }
    });
    return initial;
  });
  const [applying, setApplying] = useState(false);
  const [done, setDone] = useState(false);

  async function apply() {
    setApplying(true);
    await onApply(mapping);
    setApplying(false);
    setDone(true);
  }

  const readyCount = nonStandardBrands.filter((b) => mapping[b.brand]).length;

  if (done) {
    return (
      <div style={{ background: "var(--successSoft)", borderColor: "var(--success)", color: "var(--success)" }} className="rounded-xl border p-4 text-sm font-medium">
        Merek berhasil digabungkan. Folder produk bakal kesatuin sekarang.
      </div>
    );
  }

  return (
    <div style={{ background: "var(--warningSoft)", borderColor: "var(--warning)" }} className="rounded-xl border p-4 space-y-3">
      <div style={{ color: "var(--warning)" }} className="text-sm font-semibold flex items-center gap-1.5">
        <AlertTriangle size={15} /> Ada Merek Gak Standar Ketemu
      </div>
      <div style={{ color: "var(--muted)" }} className="text-xs">
        Produk ini kesimpen pake nama merek lama (sebelum daftar merek distandarin), jadi kepecah folder-nya. Pilih mau digabung ke merek yang mana:
      </div>
      <div className="space-y-2">
        {nonStandardBrands.map(({ brand, count }) => (
          <div key={brand} className="flex items-center gap-2">
            <span style={{ color: "var(--text)" }} className="text-xs flex-1">"{brand}" ({count} produk)</span>
            <select
              value={mapping[brand] || ""}
              onChange={(e) => setMapping((m) => ({ ...m, [brand]: e.target.value }))}
              style={{ background: "var(--surface)", color: "var(--text)", borderColor: "var(--border)" }}
              className="rounded-lg border px-2 py-1.5 text-xs outline-none"
            >
              <option value="">- Pilih Merek -</option>
              {BRAND_OPTIONS.map((b) => <option key={b} value={b}>{b}</option>)}
            </select>
          </div>
        ))}
      </div>
      <button
        onClick={apply}
        disabled={readyCount === 0 || applying}
        style={{ background: "var(--warning)", opacity: readyCount === 0 || applying ? 0.6 : 1 }}
        className="px-4 py-2 rounded-lg text-xs font-semibold text-black"
      >
        {applying ? "Menerapkan..." : `Gabungkan ${readyCount} Merek`}
      </button>
    </div>
  );
}

function ProductCard({ p, setModal, onDelete }) {
  return (
    <div style={{ background: "var(--surface)", borderColor: "var(--border)" }} className="rounded-xl border overflow-hidden">
      <div style={{ background: "linear-gradient(135deg, #FFFFFF, var(--surface2))" }} className="w-full h-40 flex items-center justify-center overflow-hidden p-3">
        {p.imageUrl ? (
          <img src={p.imageUrl} alt={p.name} className="max-w-full max-h-full object-contain" style={{ filter: "drop-shadow(0 8px 14px rgba(124,77,255,0.16))" }} />
        ) : (
          <Smartphone size={32} style={{ color: "var(--border)" }} />
        )}
      </div>
      <div className="p-4">
        <div className="flex items-start justify-between gap-2 mb-2">
          <div className="min-w-0">
            <div className="text-sm font-medium truncate flex items-center gap-1.5">
              {p.type === "phone" && <Smartphone size={12} style={{ color: "var(--accent)" }} />}
              {p.name}
            </div>
            <div style={{ color: "var(--muted)" }} className="text-xs">{p.brand} · {p.category}</div>
          </div>
          <div className="flex items-center gap-2 shrink-0">
            <button onClick={() => setModal(p)} style={{ color: "var(--accent)" }} className="text-xs font-medium">Kelola</button>
            <button onClick={() => confirm(`Hapus produk "${p.name}"?`) && onDelete(p.id)} style={{ color: "var(--danger)" }}><Trash2 size={14} /></button>
          </div>
        </div>
        <div className="flex items-center justify-between text-sm">
          <span style={{ fontFamily: FONT_MONO, color: "var(--accent)" }} className="font-semibold">{priceDisplay(p)}</span>
          <span style={{ background: isLowStock(p) ? "var(--warningSoft)" : "var(--successSoft)", color: isLowStock(p) ? "var(--warning)" : "var(--success)" }} className="text-xs px-2 py-0.5 rounded-full font-medium">
            {availableStock(p)} unit
          </span>
        </div>
        {p.type === "phone" && (
          <div style={{ borderColor: "var(--border)" }} className="mt-2 pt-2 border-t">
            <div style={{ color: "var(--muted)" }} className="text-[10px] mb-1">IMEI tersedia</div>
            <div className="space-y-0.5 max-h-28 overflow-y-auto">
              {(p.imeiUnits || []).filter((u) => u.status === "available").length === 0 && (
                <div style={{ color: "var(--muted)" }} className="text-[11px]">Tidak ada unit tersedia</div>
              )}
              {(p.imeiUnits || []).filter((u) => u.status === "available").map((u) => (
                <div key={u.imei} className="flex items-center justify-between text-[11px] gap-2">
                  <span style={{ fontFamily: FONT_MONO }} className="truncate">{u.imei}</span>
                  <span style={{ color: "var(--muted)" }} className="shrink-0 text-right">
                    {[u.color, u.condition].filter(Boolean).join(" · ")}
                    {u.sellPrice > 0 && <span style={{ color: "var(--accent)", fontFamily: FONT_MONO }}> · {rp(u.sellPrice)}</span>}
                  </span>
                </div>
              ))}
            </div>
          </div>
        )}
      </div>
    </div>
  );
}

/* ---------------- Stock Opname ---------------- */
const OPNAME_RESULT_OPTIONS = ["Sesuai", "Selisih Kurang", "Selisih Lebih"];

function StockOpnameView({ products, onUpdateUnit, onResetAll }) {
  const [query, setQuery] = useState("");

  const rows = useMemo(() => {
    const list = [];
    products.forEach((p) => {
      if (p.type !== "phone") return;
      (p.imeiUnits || [])
        .filter((u) => u.status === "available")
        .forEach((u) => list.push({ productId: p.id, productName: p.name, brand: p.brand, ...u }));
    });
    return list.sort((a, b) => a.productName.localeCompare(b.productName));
  }, [products]);

  const filtered = rows.filter((r) => {
    const q = query.trim().toLowerCase();
    return !q || r.imei.toLowerCase().includes(q) || r.productName.toLowerCase().includes(q);
  });

  const summary = useMemo(() => {
    let sesuai = 0, kurang = 0, lebih = 0;
    rows.forEach((r) => {
      if (r.opnameResult === "Sesuai") sesuai++;
      else if (r.opnameResult === "Selisih Kurang") kurang++;
      else if (r.opnameResult === "Selisih Lebih") lebih++;
    });
    return { sesuai, kurang, lebih, belum: rows.length - sesuai - kurang - lebih, total: rows.length };
  }, [rows]);

  return (
    <div className="space-y-4">
      <div className="flex items-center justify-between flex-wrap gap-3">
        <div>
          <h1 style={{ fontFamily: FONT_DISPLAY }} className="text-xl font-semibold">Stock Opname</h1>
          <div style={{ color: "var(--muted)" }} className="text-xs mt-0.5">Cocokkan stok fisik dengan data sistem — daftar cuma nampilin unit yang masih Tersedia.</div>
        </div>
        <button
          onClick={() => { if (confirm("Reset semua hasil cek fisik? Ini buat mulai sesi opname baru dari nol.")) onResetAll(); }}
          style={{ background: "var(--surface2)", color: "var(--danger)", borderColor: "var(--border)" }}
          className="flex items-center gap-1.5 px-3 py-2 rounded-lg text-xs font-medium border"
        >
          <RotateCcw size={13} /> Mulai Sesi Baru
        </button>
      </div>

      <div className="grid grid-cols-2 sm:grid-cols-4 gap-3">
        <StatCard label="Total Unit" value={summary.total} color="var(--text)" />
        <StatCard label="Sesuai" value={summary.sesuai} color="var(--success)" />
        <StatCard label="Selisih" value={summary.kurang + summary.lebih} color="var(--danger)" />
        <StatCard label="Belum Dicek" value={summary.belum} color="var(--warning)" />
      </div>

      <div style={{ background: "var(--surface)", borderColor: "var(--border)" }} className="rounded-xl border p-2 flex items-center gap-2 max-w-sm">
        <Search size={15} style={{ color: "var(--muted)" }} />
        <input value={query} onChange={(e) => setQuery(e.target.value)} placeholder="Cari IMEI/SN atau nama produk..." style={{ color: "var(--text)" }} className="bg-transparent outline-none text-sm flex-1" />
      </div>

      <div className="space-y-2">
        {filtered.length === 0 && (
          <div style={{ background: "var(--surface)", borderColor: "var(--border)", color: "var(--muted)" }} className="rounded-xl border p-8 text-center text-sm">
            Gak ada unit tersedia buat dicek.
          </div>
        )}
        {filtered.map((r) => (
          <OpnameRow key={r.imei} r={r} onUpdateUnit={onUpdateUnit} />
        ))}
      </div>
    </div>
  );
}

function OpnameRow({ r, onUpdateUnit }) {
  const [note, setNote] = useState(r.opnameNote || "");
  useEffect(() => { setNote(r.opnameNote || ""); }, [r.opnameNote, r.imei]);

  const resultColor = r.opnameResult === "Sesuai" ? "var(--success)" : r.opnameResult ? "var(--danger)" : "var(--muted)";
  const resultBg = r.opnameResult === "Sesuai" ? "var(--successSoft)" : r.opnameResult ? "var(--dangerSoft)" : "var(--surface2)";

  return (
    <div style={{ background: "var(--surface)", borderColor: "var(--border)" }} className="rounded-xl border p-3 flex flex-col sm:flex-row sm:items-center gap-2 sm:gap-3">
      <div className="flex-1 min-w-0">
        <div className="text-sm font-medium truncate">{r.productName}</div>
        <div style={{ color: "var(--muted)", fontFamily: FONT_MONO }} className="text-[11px]">
          {r.imei}{r.condition && ` · ${r.condition}`}{r.color && ` · ${r.color}`}
        </div>
        <div style={{ color: "var(--muted)" }} className="text-[11px]">Harga Beli: <span style={{ fontFamily: FONT_MONO }}>{rp(r.costPrice || 0)}</span></div>
      </div>
      <select
        value={r.opnameResult || ""}
        onChange={(e) => onUpdateUnit(r.productId, r.imei, { opnameResult: e.target.value, opnameDate: todayStr() })}
        style={{ background: resultBg, color: resultColor, borderColor: "var(--border)" }}
        className="rounded-lg border px-2 py-1.5 text-xs font-medium outline-none shrink-0"
      >
        <option value="">- Belum Dicek -</option>
        {OPNAME_RESULT_OPTIONS.map((o) => <option key={o} value={o}>{o}</option>)}
      </select>
      <input
        value={note}
        onChange={(e) => setNote(e.target.value)}
        onBlur={() => { if (note !== (r.opnameNote || "")) onUpdateUnit(r.productId, r.imei, { opnameNote: note }); }}
        placeholder="Keterangan (opsional)"
        style={{ background: "var(--surface2)", color: "var(--text)", borderColor: "var(--border)" }}
        className="rounded-lg border px-2 py-1.5 text-xs outline-none w-full sm:w-40 shrink-0"
      />
    </div>
  );
}

function ProductModal({ product, defaultType, defaultBrand, onClose, onSave }) {
  const isNew = !product;
  const initialType = product?.type || defaultType || "phone";
  const [type, setType] = useState(initialType);
  const [name, setName] = useState(product?.name || "");
  const initialBrand = product?.brand || (isNew ? defaultBrand : null);
  const brandIsKnown = initialBrand && BRAND_OPTIONS.includes(initialBrand);
  const [brand, setBrand] = useState(
    initialType === "accessory" ? initialBrand || "" : brandIsKnown ? initialBrand : initialBrand ? "Lainnya" : "Samsung"
  );
  const [customBrand, setCustomBrand] = useState(initialType === "accessory" ? "" : brandIsKnown ? "" : initialBrand || "");
  const [category, setCategory] = useState(product?.category || (isNew ? "Smartphone" : ""));
  const [costPrice, setCostPrice] = useState(product?.costPrice || "");
  const [sellPrice, setSellPrice] = useState(product?.sellPrice || "");
  const [stockQty, setStockQty] = useState(product?.stockQty ?? "");
  const [imeiUnits, setImeiUnits] = useState(product?.imeiUnits || []);
  const [newImeis, setNewImeis] = useState("");
  const [newColor, setNewColor] = useState("");
  const [newCondition, setNewCondition] = useState("Baru");
  const [newCompleteness, setNewCompleteness] = useState("Fullset");
  const [newSource, setNewSource] = useState("Supplier");
  const [customSource, setCustomSource] = useState("");
  const [newDateIn, setNewDateIn] = useState(todayStr());
  const [newCostPrice, setNewCostPrice] = useState(product?.costPrice || "");
  const [newSellPrice, setNewSellPrice] = useState(product?.sellPrice || "");
  const [error, setError] = useState("");
  const [scannerOpen, setScannerOpen] = useState(false);
  const [imageFile, setImageFile] = useState(null);
  const [imagePreview, setImagePreview] = useState(product?.imageUrl || null);
  const [imageRemoved, setImageRemoved] = useState(false);
  const [saving, setSaving] = useState(false);
  const imageInputRef = useRef(null);

  function handleImageSelect(e) {
    const file = e.target.files[0];
    if (!file) return;
    if (imagePreview && imagePreview.startsWith("blob:")) URL.revokeObjectURL(imagePreview);
    setImageFile(file);
    setImageRemoved(false);
    setImagePreview(URL.createObjectURL(file));
  }
  function removeImage() {
    if (imagePreview && imagePreview.startsWith("blob:")) URL.revokeObjectURL(imagePreview);
    setImageFile(null);
    setImagePreview(null);
    setImageRemoved(true);
  }

  function addImeis() {
    const lines = [...new Set(newImeis.split("\n").map((s) => s.trim()).filter(Boolean))];
    if (lines.length === 0) return;
    const existingSet = new Set(imeiUnits.map((u) => u.imei));
    const duplicates = lines.filter((imei) => existingSet.has(imei));
    if (duplicates.length > 0) return setError(`IMEI/SN sudah ada: ${duplicates.join(", ")}`);
    setError("");
    setImeiUnits((u) => [
      ...u,
      ...lines.map((imei) => ({
        imei,
        color: newColor.trim(),
        condition: newCondition || "Baru",
        completeness: newCompleteness || "",
        source: newSource === "Lainnya" ? customSource.trim() : newSource,
        dateIn: newDateIn || todayStr(),
        costPrice: Number(newCostPrice) || 0,
        sellPrice: Number(newSellPrice) || 0,
        status: "available",
        transactionId: null,
      })),
    ]);
    setNewImeis("");
  }
  function removeImei(imei) {
    setImeiUnits((u) => u.filter((x) => x.imei !== imei));
  }

  async function save() {
    setError("");
    if (!name.trim()) return setError("Nama produk wajib diisi.");
    if (type === "accessory" && (!sellPrice || Number(sellPrice) <= 0)) return setError("Harga jual wajib diisi.");
    setSaving(true);
    const id = product?.id || genId();
    let imageUrl = imageRemoved ? null : (product?.imageUrl || null);
    if (imageFile) {
      const uploadedUrl = await uploadProductImage(imageFile, id);
      if (!uploadedUrl) { setError("Gagal upload foto. Coba lagi."); setSaving(false); return; }
      imageUrl = uploadedUrl;
    }
    const finalBrand = brand === "Lainnya" ? customBrand.trim() : brand;
    const payload = {
      id,
      type, name: name.trim(), brand: finalBrand, category: category.trim(),
      costPrice: type === "phone" ? (Number(newCostPrice) || 0) : (Number(costPrice) || 0),
      sellPrice: type === "phone" ? (Number(newSellPrice) || 0) : (Number(sellPrice) || 0),
      imageUrl,
      ...(type === "phone" ? { imeiUnits } : { stockQty: Number(stockQty) || 0 }),
    };
    await onSave(payload);
    setSaving(false);
  }

  return (
    <div className="fixed inset-0 z-50 flex items-center justify-center p-4" style={{ background: "rgba(0,0,0,0.6)" }}>
      <div style={{ background: "var(--surface)", borderColor: "var(--border)" }} className="rounded-xl border p-5 w-full max-w-md max-h-[85vh] overflow-y-auto">
        <div className="flex items-center justify-between mb-4">
          <div style={{ fontFamily: FONT_DISPLAY }} className="text-sm font-semibold">{isNew ? "Tambah Produk" : "Kelola Produk"}</div>
          <button onClick={onClose}><X size={16} style={{ color: "var(--muted)" }} /></button>
        </div>

        <div className="space-y-3">
          <div className="grid grid-cols-2 gap-2">
            <button onClick={() => setType("phone")} disabled={!isNew} style={{ background: type === "phone" ? "var(--accent)" : "var(--surface2)", color: type === "phone" ? "#fff" : "var(--muted)", opacity: !isNew && type !== "phone" ? 0.5 : 1 }} className="py-2 rounded-lg text-xs font-medium">HP (IMEI)</button>
            <button onClick={() => setType("accessory")} disabled={!isNew} style={{ background: type === "accessory" ? "var(--accent)" : "var(--surface2)", color: type === "accessory" ? "#fff" : "var(--muted)", opacity: !isNew && type !== "accessory" ? 0.5 : 1 }} className="py-2 rounded-lg text-xs font-medium">Aksesoris (Qty)</button>
          </div>

          <div>
            <label style={{ color: "var(--muted)" }} className="text-xs mb-1 block">Foto Produk</label>
            <input ref={imageInputRef} type="file" accept="image/*" onChange={handleImageSelect} className="hidden" />
            {imagePreview ? (
              <div className="relative mb-1 rounded-lg overflow-hidden" style={{ background: "linear-gradient(135deg, #FFFFFF, var(--surface2))" }}>
                <img src={imagePreview} alt="Foto produk" className="w-full h-36 object-contain p-3" style={{ filter: "drop-shadow(0 8px 14px rgba(124,77,255,0.16))" }} />
                <button onClick={removeImage} style={{ background: "rgba(0,0,0,0.55)" }} className="absolute top-2 right-2 p-1.5 rounded-full">
                  <X size={14} color="#fff" />
                </button>
                <button onClick={() => imageInputRef.current?.click()} style={{ background: "rgba(0,0,0,0.55)" }} className="absolute bottom-2 right-2 px-2.5 py-1.5 rounded-lg text-xs text-white font-medium">
                  Ganti Foto
                </button>
              </div>
            ) : (
              <button
                onClick={() => imageInputRef.current?.click()}
                style={{ background: "var(--surface2)", borderColor: "var(--border)" }}
                className="w-full h-24 border-2 border-dashed rounded-lg flex flex-col items-center justify-center gap-1 mb-1"
              >
                <ImageIcon size={20} style={{ color: "var(--muted)" }} />
                <span style={{ color: "var(--muted)" }} className="text-xs">Tap buat tambah foto</span>
              </button>
            )}
          </div>

          <Field label="Nama Produk / Tipe-Model"><Input value={name} onChange={setName} placeholder="cth. 17 PROMAX 256 BH99 ORANGE IBOX" /></Field>
          {type === "phone" ? (
            <>
              <div className="grid grid-cols-2 gap-2">
                <Field label="Merek">
                  <select
                    value={brand}
                    onChange={(e) => setBrand(e.target.value)}
                    style={{ background: "var(--surface2)", color: "var(--text)", borderColor: "var(--border)" }}
                    className="w-full rounded-lg border px-3 py-2 text-sm outline-none"
                  >
                    {BRAND_OPTIONS.map((b) => <option key={b} value={b}>{b}</option>)}
                  </select>
                </Field>
                <Field label="Kategori (opsional)"><Input value={category} onChange={setCategory} placeholder="Smartphone" /></Field>
              </div>
              {brand === "Lainnya" && (
                <Field label="Nama Merek"><Input value={customBrand} onChange={setCustomBrand} placeholder="Tulis nama merek" /></Field>
              )}
            </>
          ) : (
            <div className="grid grid-cols-2 gap-2">
              <Field label="Merek"><Input value={brand} onChange={setBrand} placeholder="Anker" /></Field>
              <Field label="Kategori"><Input value={category} onChange={setCategory} placeholder="Charger" /></Field>
            </div>
          )}
          {type === "accessory" && (
            <>
              <div className="grid grid-cols-2 gap-2">
                <Field label="Harga Modal"><Input value={costPrice} onChange={setCostPrice} type="number" placeholder="0" /></Field>
                <Field label="Harga Jual"><Input value={sellPrice} onChange={setSellPrice} type="number" placeholder="0" /></Field>
              </div>
              <Field label="Stok (Qty)"><Input value={stockQty} onChange={setStockQty} type="number" placeholder="0" /></Field>
            </>
          )}

          {type === "phone" && (
            <div>
              <div style={{ borderColor: "var(--border)" }} className="border rounded-lg p-3 mb-2 space-y-2">
                <div style={{ color: "var(--muted)" }} className="text-xs font-medium">Data stok masuk (berlaku buat semua unit di bawah)</div>
                <div className="grid grid-cols-2 gap-2">
                  <Field label="Tanggal Masuk">
                    <input
                      type="date" value={newDateIn} onChange={(e) => setNewDateIn(e.target.value)}
                      style={{ background: "var(--surface2)", color: "var(--text)", borderColor: "var(--border)" }}
                      className="w-full rounded-lg border px-3 py-2 text-sm outline-none"
                    />
                  </Field>
                  <Field label="Kondisi">
                    <select
                      value={newCondition}
                      onChange={(e) => setNewCondition(e.target.value)}
                      style={{ background: "var(--surface2)", color: "var(--text)", borderColor: "var(--border)" }}
                      className="w-full rounded-lg border px-3 py-2 text-sm outline-none"
                    >
                      {KONDISI_OPTIONS.map((k) => <option key={k} value={k}>{k}</option>)}
                    </select>
                  </Field>
                  <Field label="Warna"><Input value={newColor} onChange={setNewColor} placeholder="Hitam" /></Field>
                  <Field label="Kelengkapan">
                    <select
                      value={newCompleteness}
                      onChange={(e) => setNewCompleteness(e.target.value)}
                      style={{ background: "var(--surface2)", color: "var(--text)", borderColor: "var(--border)" }}
                      className="w-full rounded-lg border px-3 py-2 text-sm outline-none"
                    >
                      {KELENGKAPAN_OPTIONS.map((k) => <option key={k} value={k}>{k}</option>)}
                    </select>
                  </Field>
                  <Field label="Sumber Barang">
                    <select
                      value={newSource}
                      onChange={(e) => setNewSource(e.target.value)}
                      style={{ background: "var(--surface2)", color: "var(--text)", borderColor: "var(--border)" }}
                      className="w-full rounded-lg border px-3 py-2 text-sm outline-none"
                    >
                      {SUMBER_OPTIONS.map((s) => <option key={s} value={s}>{s}</option>)}
                    </select>
                  </Field>
                  <Field label="Harga Beli (unit ini)"><Input value={newCostPrice} onChange={setNewCostPrice} type="number" placeholder="0" /></Field>
                </div>
                <Field label="Harga Jual (unit ini)"><Input value={newSellPrice} onChange={setNewSellPrice} type="number" placeholder="0" /></Field>
                {newSource === "Lainnya" && (
                  <Field label="Sumber Lainnya"><Input value={customSource} onChange={setCustomSource} placeholder="Tulis sumber barang" /></Field>
                )}
              </div>

              <label style={{ color: "var(--muted)" }} className="text-xs mb-1 block">Nomor IMEI/SN (satu per baris)</label>
              <textarea
                value={newImeis} onChange={(e) => setNewImeis(e.target.value)} rows={3}
                placeholder={"3512345678901234\n3512345678905678"}
                style={{ background: "var(--surface2)", color: "var(--text)", borderColor: "var(--border)", fontFamily: FONT_MONO }}
                className="w-full rounded-lg border px-3 py-2 text-xs outline-none"
              />
              <div style={{ color: "var(--muted)" }} className="text-[10px] mt-1">
                Semua data di atas (termasuk harga) berlaku buat semua nomor yang ditambahin sekarang. Kalau ada unit dengan harga/kondisi beda, ganti dulu datanya sebelum tambah lagi.
              </div>
              <div className="flex items-center gap-2 mt-1.5">
                <button onClick={addImeis} style={{ background: "var(--surface2)", color: "var(--accent)" }} className="text-xs font-medium px-3 py-1.5 rounded-lg">Tambahkan Unit</button>
                <button onClick={() => setScannerOpen(true)} style={{ background: "var(--surface2)", color: "var(--warning)" }} className="flex items-center gap-1.5 text-xs font-medium px-3 py-1.5 rounded-lg">
                  <Camera size={13} /> Scan Foto IMEI
                </button>
              </div>

              {imeiUnits.length > 0 && (
                <div className="mt-3 space-y-1 max-h-40 overflow-y-auto">
                  {imeiUnits.map((u) => (
                    <div key={u.imei} style={{ borderColor: "var(--border)" }} className="flex items-center justify-between text-xs border-b py-1 last:border-b-0 gap-2">
                      <span style={{ fontFamily: FONT_MONO }} className="min-w-0 truncate">
                        {u.imei}
                        {u.color && <span style={{ color: "var(--muted)" }}> · {u.color}</span>}
                        {u.condition && <span style={{ color: "var(--muted)" }}> · {u.condition}</span>}
                        {u.completeness && <span style={{ color: "var(--muted)" }}> · {u.completeness}</span>}
                      </span>
                      <div className="flex items-center gap-2 shrink-0">
                        <span style={{ fontFamily: FONT_MONO, color: "var(--accent)" }}>{rp(u.sellPrice || 0)}</span>
                        <span style={{ color: u.status === "available" ? "var(--success)" : "var(--muted)" }}>{u.status === "available" ? "Tersedia" : "Terjual"}</span>
                        {u.status === "available" && <button onClick={() => removeImei(u.imei)} style={{ color: "var(--danger)" }}><Trash2 size={11} /></button>}
                      </div>
                    </div>
                  ))}
                </div>
              )}
            </div>
          )}

          {error && <div style={{ color: "var(--danger)" }} className="text-xs">{error}</div>}

          <button
            onClick={save}
            disabled={saving}
            style={{ background: "var(--accent)", opacity: saving ? 0.6 : 1 }}
            className="w-full py-2.5 rounded-lg text-sm font-semibold text-white mt-2"
          >
            {saving ? "Menyimpan..." : "Simpan Produk"}
          </button>
        </div>
      </div>

      {scannerOpen && (
        <ImeiScannerModal
          onClose={() => setScannerOpen(false)}
          onDetected={(imeis) => {
            const lines = imeis.join("\n");
            setNewImeis((t) => (t.trim() ? t.trim() + "\n" + lines : lines));
          }}
        />
      )}
    </div>
  );
}

function ImeiScannerModal({ onClose, onDetected }) {
  const fileInputRef = useRef(null);
  const [imagePreview, setImagePreview] = useState(null);
  const [scanning, setScanning] = useState(false);
  const [candidates, setCandidates] = useState([]);
  const [selected, setSelected] = useState({});
  const [rawText, setRawText] = useState("");
  const [error, setError] = useState("");

  useEffect(() => {
    return () => { if (imagePreview) URL.revokeObjectURL(imagePreview); };
  }, [imagePreview]);

  function toggleCandidate(c) {
    setSelected((s) => ({ ...s, [c]: !s[c] }));
  }

  function confirmSelected() {
    const chosen = candidates.filter((c) => selected[c]);
    if (chosen.length === 0) return;
    onDetected(chosen);
    onClose();
  }

  async function handleFileSelect(e) {
    const file = e.target.files[0];
    if (!file) return;
    setError("");
    setCandidates([]);
    setSelected({});
    setRawText("");
    if (imagePreview) URL.revokeObjectURL(imagePreview);
    setImagePreview(URL.createObjectURL(file));

    setScanning(true);
    try {
      const worker = await createWorker("eng");
      await worker.setParameters({ tessedit_char_whitelist: "0123456789/:.-# " });
      const { data } = await worker.recognize(file);
      await worker.terminate();

      const text = data.text || "";
      setRawText(text);
      const digitRuns = text.replace(/[^\d]/g, " ").split(" ").filter(Boolean);
      const found = [...new Set(digitRuns.filter((d) => d.length >= 14 && d.length <= 16))];
      if (found.length === 0) {
        setError("Gak ketemu deretan 14-16 digit di foto ini. Coba foto ulang lebih dekat & jelas, atau pilih foto lain.");
      } else {
        const initSelected = {};
        found.forEach((c) => { initSelected[c] = true; });
        setSelected(initSelected);
      }
      setCandidates(found);
    } catch (err) {
      setError("Gagal membaca gambar. Coba foto lain.");
    } finally {
      setScanning(false);
    }
  }

  const selectedCount = Object.values(selected).filter(Boolean).length;

  return (
    <div className="fixed inset-0 z-[60] flex items-center justify-center p-4" style={{ background: "rgba(0,0,0,0.8)" }}>
      <div style={{ background: "var(--surface)", borderColor: "var(--border)" }} className="rounded-xl border p-4 w-full max-w-sm max-h-[85vh] overflow-y-auto">
        <div className="flex items-center justify-between mb-3">
          <div style={{ fontFamily: FONT_DISPLAY }} className="text-sm font-semibold flex items-center gap-1.5"><Camera size={15} /> Scan IMEI dari Foto</div>
          <button onClick={onClose}><X size={16} style={{ color: "var(--muted)" }} /></button>
        </div>

        <input ref={fileInputRef} type="file" accept="image/*" onChange={handleFileSelect} className="hidden" />

        {!imagePreview ? (
          <button
            onClick={() => fileInputRef.current?.click()}
            style={{ background: "var(--surface2)", borderColor: "var(--border)" }}
            className="w-full border-2 border-dashed rounded-lg py-10 flex flex-col items-center gap-2"
          >
            <Camera size={26} style={{ color: "var(--muted)" }} />
            <span style={{ color: "var(--muted)" }} className="text-xs">Tap buat ambil foto atau pilih dari galeri</span>
          </button>
        ) : (
          <div className="rounded-lg overflow-hidden mb-2" style={{ background: "#000" }}>
            <img src={imagePreview} alt="Foto IMEI" style={{ maxHeight: 220, width: "100%", objectFit: "contain" }} />
          </div>
        )}

        <div style={{ color: "var(--muted)" }} className="text-[11px] my-2">
          Tips: satu foto boleh isi banyak IMEI sekaligus (misal daftar dari supplier) — semua yang kedeteksi bisa dicentang & ditambah bareng.
        </div>

        {scanning && (
          <div className="flex items-center justify-center gap-2 py-3">
            <RefreshCw size={15} className="animate-spin" style={{ color: "var(--warning)" }} />
            <span style={{ color: "var(--muted)" }} className="text-xs">Membaca foto...</span>
          </div>
        )}

        {error && <div style={{ color: "var(--danger)" }} className="text-xs mb-2">{error}</div>}

        {candidates.length > 0 && (
          <div className="space-y-1.5 mb-2">
            <div style={{ color: "var(--muted)" }} className="text-xs">{candidates.length} nomor terdeteksi — centang yang bener:</div>
            {candidates.map((c) => (
              <label
                key={c}
                style={{ background: selected[c] ? "var(--successSoft)" : "var(--surface2)" }}
                className="w-full py-2 rounded-lg text-xs font-medium flex items-center gap-2 px-3 cursor-pointer"
              >
                <input type="checkbox" checked={!!selected[c]} onChange={() => toggleCandidate(c)} />
                <span style={{ fontFamily: FONT_MONO, color: selected[c] ? "var(--success)" : "var(--text)" }} className="flex-1">{c}</span>
              </label>
            ))}
            <button
              onClick={confirmSelected}
              disabled={selectedCount === 0}
              style={{ background: "var(--accent)", opacity: selectedCount === 0 ? 0.5 : 1 }}
              className="w-full py-2.5 rounded-lg text-sm font-semibold text-white flex items-center justify-center gap-2 mt-1"
            >
              <Check size={15} /> Tambahkan {selectedCount} IMEI
            </button>
          </div>
        )}

        {rawText && candidates.length === 0 && !scanning && (
          <div style={{ background: "var(--surface2)", color: "var(--muted)" }} className="rounded-lg p-2 text-[10px] mb-2">
            Hasil baca: "{rawText.trim().slice(0, 100)}"
          </div>
        )}

        {imagePreview && !scanning && (
          <button
            onClick={() => { if (fileInputRef.current) fileInputRef.current.value = ""; fileInputRef.current?.click(); }}
            style={{ background: "var(--surface2)", color: "var(--text)" }}
            className="w-full py-2 rounded-lg text-xs font-medium"
          >
            Ganti Foto
          </button>
        )}
      </div>
    </div>
  );
}

function Field({ label, children }) {
  return (
    <div>
      <label style={{ color: "var(--muted)" }} className="text-xs mb-1 block">{label}</label>
      {children}
    </div>
  );
}
function Input({ value, onChange, type = "text", placeholder, onBlur }) {
  return (
    <input
      type={type} value={value} onChange={(e) => onChange(e.target.value)} placeholder={placeholder} onBlur={onBlur}
      style={{ background: "var(--surface2)", color: "var(--text)", borderColor: "var(--border)" }}
      className="w-full rounded-lg border px-3 py-2 text-sm outline-none"
    />
  );
}

/* ---------------- Riwayat ---------------- */
function Riwayat({ transactions, onOpenInvoice, onVoid, onReturn }) {
  const [query, setQuery] = useState("");
  const [returnModal, setReturnModal] = useState(null);
  const sorted = [...transactions].sort((a, b) => new Date(b.date) - new Date(a.date));
  const filtered = sorted.filter((t) => {
    const q = query.trim().toLowerCase();
    return !q || t.invoiceNo.toLowerCase().includes(q) || t.customerName.toLowerCase().includes(q);
  });

  return (
    <div className="space-y-4">
      <h1 style={{ fontFamily: FONT_DISPLAY }} className="text-xl font-semibold">Riwayat Transaksi</h1>
      <div style={{ background: "var(--surface)", borderColor: "var(--border)" }} className="rounded-xl border p-2 flex items-center gap-2 max-w-sm">
        <Search size={15} style={{ color: "var(--muted)" }} />
        <input value={query} onChange={(e) => setQuery(e.target.value)} placeholder="Cari no. invoice / nama pelanggan..." style={{ color: "var(--text)" }} className="bg-transparent outline-none text-sm flex-1" />
      </div>

      <div style={{ background: "var(--surface)", borderColor: "var(--border)" }} className="rounded-xl border divide-y" >
        {filtered.length === 0 && <div style={{ color: "var(--muted)" }} className="text-sm text-center py-10">Belum ada transaksi.</div>}
        {filtered.map((t) => (
          <div key={t.id} style={{ borderColor: "var(--border)" }} className="flex items-center justify-between p-3 gap-2 flex-wrap">
            <div className="cursor-pointer" onClick={() => onOpenInvoice(t)}>
              <div style={{ fontFamily: FONT_MONO }} className="text-xs font-medium">{t.invoiceNo}</div>
              <div style={{ color: "var(--muted)" }} className="text-xs">{fmtDate(t.date)} · {t.customerName} · {t.items.length} item{t.employeeName ? ` · ${t.employeeName}` : ""}</div>
            </div>
            <div className="flex items-center gap-3">
              {t.status === "dibatalkan" ? (
                <span style={{ color: "var(--danger)" }} className="text-xs font-medium">Dibatalkan</span>
              ) : (
                <div className="text-right">
                  {txReturnStatus(t) !== "none" && (
                    <div style={{ color: "var(--warning)" }} className="text-[10px] font-medium">{txReturnStatus(t) === "full" ? "Retur Penuh" : "Retur Sebagian"}</div>
                  )}
                  <span style={{ fontFamily: FONT_MONO, color: "var(--accent)" }} className="text-sm font-semibold">{rp(txNetTotal(t))}</span>
                </div>
              )}
              <button onClick={() => onOpenInvoice(t)} style={{ color: "var(--muted)" }}><Printer size={14} /></button>
              {t.status !== "dibatalkan" && txReturnStatus(t) !== "full" && (
                <button onClick={() => setReturnModal(t)} style={{ color: "var(--warning)" }} title="Retur barang">
                  <RotateCcw size={14} />
                </button>
              )}
              {t.status !== "dibatalkan" && (
                <button onClick={() => confirm(`Batalkan transaksi ${t.invoiceNo}? Stok akan dikembalikan.`) && onVoid(t.id)} style={{ color: "var(--danger)" }}>
                  <Ban size={14} />
                </button>
              )}
            </div>
          </div>
        ))}
      </div>

      {returnModal && (
        <ReturnModal
          tx={returnModal}
          onClose={() => setReturnModal(null)}
          onConfirm={(payload) => { onReturn(returnModal.id, payload); setReturnModal(null); }}
        />
      )}
    </div>
  );
}

function ReturnModal({ tx, onClose, onConfirm }) {
  const [selected, setSelected] = useState({}); // idx -> qty
  const [reason, setReason] = useState("");

  const eligibleItems = tx.items.map((it, idx) => ({ ...it, idx })).filter((it) => it.qty - (it.returnedQty || 0) > 0);

  function toggleItem(idx) {
    setSelected((s) => {
      const next = { ...s };
      if (next[idx] !== undefined) delete next[idx];
      else next[idx] = 1;
      return next;
    });
  }
  function setQty(idx, qty, max) {
    setSelected((s) => ({ ...s, [idx]: Math.min(Math.max(1, qty), max) }));
  }
  function confirmReturn() {
    const items = Object.entries(selected).map(([idx, qty]) => ({ idx: Number(idx), qty }));
    if (items.length === 0) return;
    onConfirm({ items, reason: reason.trim() });
  }

  return (
    <div className="fixed inset-0 z-50 flex items-center justify-center p-4" style={{ background: "rgba(0,0,0,0.6)" }}>
      <div style={{ background: "var(--surface)", borderColor: "var(--border)" }} className="rounded-xl border p-4 w-full max-w-sm max-h-[85vh] overflow-y-auto">
        <div className="flex items-center justify-between mb-3">
          <div style={{ fontFamily: FONT_DISPLAY }} className="text-sm font-semibold">Retur Barang — {tx.invoiceNo}</div>
          <button onClick={onClose}><X size={16} style={{ color: "var(--muted)" }} /></button>
        </div>
        <div className="space-y-2 mb-3">
          {eligibleItems.length === 0 && <div style={{ color: "var(--muted)" }} className="text-xs">Semua item sudah diretur.</div>}
          {eligibleItems.map((it) => {
            const max = it.qty - (it.returnedQty || 0);
            const checked = selected[it.idx] !== undefined;
            return (
              <div key={it.idx} style={{ background: "var(--surface2)", borderColor: "var(--border)" }} className="rounded-lg border p-2">
                <label className="flex items-center gap-2 text-xs">
                  <input type="checkbox" checked={checked} onChange={() => toggleItem(it.idx)} />
                  <span className="flex-1 truncate">{it.name}{it.imei ? ` (IMEI ${it.imei}${it.color ? " · " + it.color : ""}${it.condition ? " · " + it.condition : ""}${it.completeness ? " · " + it.completeness : ""})` : ""}</span>
                </label>
                {checked && max > 1 && (
                  <div className="flex items-center gap-2 mt-1 pl-5">
                    <span style={{ color: "var(--muted)" }} className="text-[10px]">Qty retur:</span>
                    <input
                      type="number" min="1" max={max} value={selected[it.idx]}
                      onChange={(e) => setQty(it.idx, Number(e.target.value), max)}
                      style={{ background: "var(--surface)", color: "var(--text)", borderColor: "var(--border)", fontFamily: FONT_MONO }}
                      className="w-16 rounded border px-1.5 py-0.5 text-[10px] outline-none"
                    />
                    <span style={{ color: "var(--muted)" }} className="text-[10px]">dari {max}</span>
                  </div>
                )}
              </div>
            );
          })}
        </div>
        <textarea
          value={reason} onChange={(e) => setReason(e.target.value)} placeholder="Alasan retur (opsional)" rows={2}
          style={{ background: "var(--surface2)", color: "var(--text)", borderColor: "var(--border)" }}
          className="w-full rounded-lg border px-3 py-2 text-xs outline-none mb-3"
        />
        <button
          onClick={confirmReturn}
          disabled={Object.keys(selected).length === 0}
          style={{ background: "var(--warning)", opacity: Object.keys(selected).length === 0 ? 0.5 : 1 }}
          className="w-full py-2.5 rounded-lg text-sm font-semibold text-black flex items-center justify-center gap-2"
        >
          <RotateCcw size={15} /> Proses Retur & Kembalikan Stok
        </button>
      </div>
    </div>
  );
}

/* ---------------- Pesanan Online, Tukar Tambah, Notifikasi Stok ---------------- */
function toWaNumber(phone) {
  let n = String(phone || "").replace(/[^0-9]/g, "");
  if (n.length < 8) return "";
  if (n.startsWith("0")) n = "62" + n.slice(1);
  else if (!n.startsWith("62")) n = "62" + n;
  return n;
}
function waLink(phone, text) {
  const n = toWaNumber(phone);
  return n ? `https://wa.me/${n}?text=${encodeURIComponent(text)}` : "";
}

const ORDER_STATUS = {
  baru: { label: "Baru", color: "var(--accent)", bg: "var(--accentSoft)" },
  dikonfirmasi: { label: "Dikonfirmasi", color: "var(--warning)", bg: "var(--warningSoft)" },
  selesai: { label: "Selesai", color: "#0B7A47", bg: "var(--successSoft)" },
  dibatalkan: { label: "Dibatalkan", color: "var(--danger)", bg: "var(--dangerSoft)" },
};
const TRADE_STATUS = {
  baru: { label: "Baru", color: "var(--accent)", bg: "var(--accentSoft)" },
  ditaksir: { label: "Sudah ditaksir", color: "var(--warning)", bg: "var(--warningSoft)" },
  selesai: { label: "Selesai", color: "#0B7A47", bg: "var(--successSoft)" },
  ditolak: { label: "Ditolak", color: "var(--danger)", bg: "var(--dangerSoft)" },
};

function StatusPill({ map, status }) {
  const m = map[status] || { label: status, color: "var(--muted)", bg: "var(--surface2)" };
  return <span style={{ background: m.bg, color: m.color }} className="text-xs font-semibold rounded-full px-2.5 py-0.5 whitespace-nowrap">{m.label}</span>;
}

function FilterChips({ options, value, onChange }) {
  return (
    <div className="flex gap-1.5 flex-wrap">
      {options.map((o) => {
        const active = value === o.id;
        return (
          <button
            key={o.id} onClick={() => onChange(o.id)}
            style={{ background: active ? "var(--accent)" : "var(--surface)", color: active ? "#fff" : "var(--text)", borderColor: active ? "var(--accent)" : "var(--border)" }}
            className="px-3 py-1.5 rounded-full text-xs font-semibold border"
          >
            {o.label}{o.count != null ? ` (${o.count})` : ""}
          </button>
        );
      })}
    </div>
  );
}

// Catatan staf: tersimpan saat kolom ditinggalkan, bukan di tiap ketikan
function NoteField({ value, onSave, placeholder }) {
  const [v, setV] = useState(value || "");
  useEffect(() => { setV(value || ""); }, [value]);
  return (
    <textarea
      value={v} onChange={(e) => setV(e.target.value)} onBlur={() => { if (v.trim() !== (value || "")) onSave(v.trim()); }}
      placeholder={placeholder} rows={2} maxLength={500}
      style={{ background: "var(--surface2)", color: "var(--text)", borderColor: "var(--border)" }}
      className="w-full rounded-lg border px-3 py-2 text-xs outline-none resize-y"
    />
  );
}

function orderItemsText(items) {
  return (Array.isArray(items) ? items : []).map((i) => `${i.qty}x ${i.name}${i.variant ? ` (${i.variant})` : ""} - ${rp((Number(i.price) || 0) * (Number(i.qty) || 1))}`).join("\n");
}

function OnlineOrdersView({ orders, missing, onUpdate, storeName }) {
  const [filter, setFilter] = useState("aktif");
  const count = (fn) => orders.filter(fn).length;
  const shown = orders.filter((o) => (filter === "semua" ? true : filter === "aktif" ? o.status === "baru" || o.status === "dikonfirmasi" : o.status === filter));

  function replyText(o) {
    const head = `Halo ${o.customer_name}, `;
    if (o.status === "dikonfirmasi") return `${head}pesanan ${o.order_no} di ${storeName || "toko kami"} sudah kami konfirmasi, stok tersedia.\n${orderItemsText(o.items)}\nTotal ${rp(o.total)}.\nSilakan datang ke toko atau konfirmasi pembayarannya ya.`;
    return `${head}pesanan ${o.order_no} di ${storeName || "toko kami"} sudah kami terima:\n${orderItemsText(o.items)}\nTotal ${rp(o.total)}.\nKami cek stoknya dulu, sebentar lagi kami kabari ya.`;
  }
  function actionsFor(o) {
    if (o.status === "baru") return [{ to: "dikonfirmasi", label: "Konfirmasi", primary: true }, { to: "dibatalkan", label: "Batalkan", danger: true }];
    if (o.status === "dikonfirmasi") return [{ to: "selesai", label: "Tandai selesai", primary: true }, { to: "dibatalkan", label: "Batalkan", danger: true }];
    return [{ to: "baru", label: "Buka lagi" }];
  }

  return (
    <div className="space-y-4 max-w-3xl">
      <h1 style={{ fontFamily: FONT_DISPLAY }} className="text-xl font-semibold">Pesanan Online</h1>
      <div style={{ color: "var(--muted)" }} className="text-xs">Pesanan yang dikirim pembeli dari keranjang katalog. Stok belum berkurang sampai kamu memprosesnya di Kasir.</div>
      {missing && <MigrationNotice file="migrasi-pesanan-online.sql" />}
      {!missing && (
        <FilterChips
          value={filter} onChange={setFilter}
          options={[
            { id: "aktif", label: "Perlu diproses", count: count((o) => o.status === "baru" || o.status === "dikonfirmasi") },
            { id: "selesai", label: "Selesai", count: count((o) => o.status === "selesai") },
            { id: "dibatalkan", label: "Dibatalkan", count: count((o) => o.status === "dibatalkan") },
            { id: "semua", label: "Semua", count: orders.length },
          ]}
        />
      )}
      {!missing && shown.length === 0 && (
        <div style={{ background: "var(--surface)", borderColor: "var(--border)", color: "var(--muted)" }} className="rounded-xl border p-8 text-sm text-center">
          {orders.length === 0 ? "Belum ada pesanan online. Pesanan dari katalog akan muncul di sini dan berbunyi kalau ada yang baru." : "Tidak ada pesanan di kategori ini."}
        </div>
      )}
      {shown.map((o) => {
        const wa = waLink(o.customer_phone, replyText(o));
        return (
          <div key={o.id} style={{ background: "var(--surface)", borderColor: "var(--border)" }} className="rounded-xl border p-4 space-y-3">
            <div className="flex items-start justify-between gap-3 flex-wrap">
              <div>
                <div style={{ fontFamily: FONT_MONO, color: "var(--accent)" }} className="text-sm font-bold">{o.order_no}</div>
                <div style={{ color: "var(--muted)" }} className="text-xs">{fmtDate(o.created_at)}</div>
              </div>
              <StatusPill map={ORDER_STATUS} status={o.status} />
            </div>
            <div className="text-sm">
              <span className="font-semibold">{o.customer_name}</span>
              <span style={{ color: "var(--muted)" }}> · {o.customer_phone}</span>
            </div>
            <div style={{ background: "var(--surface2)", borderColor: "var(--border)" }} className="rounded-lg border divide-y text-sm">
              {(Array.isArray(o.items) ? o.items : []).map((i, idx) => (
                <div key={idx} style={{ borderColor: "var(--border)" }} className="flex items-start justify-between gap-3 px-3 py-2">
                  <div className="min-w-0">
                    <div className="font-medium">{i.qty}x {i.name}</div>
                    {i.variant && <div style={{ color: "var(--muted)" }} className="text-xs">{i.variant}</div>}
                  </div>
                  <div style={{ fontFamily: FONT_MONO, color: "var(--accent)" }} className="text-xs font-bold whitespace-nowrap">{Number(i.price) ? rp(i.price * i.qty) : "Tanya harga"}</div>
                </div>
              ))}
              <div style={{ borderColor: "var(--border)" }} className="flex items-center justify-between px-3 py-2">
                <span style={{ color: "var(--muted)" }} className="text-xs">Total</span>
                <span style={{ fontFamily: FONT_MONO, color: "var(--accent)" }} className="text-sm font-bold">{rp(o.total)}</span>
              </div>
            </div>
            {o.note && <div className="text-xs"><span style={{ color: "var(--muted)" }}>Catatan pembeli: </span>{o.note}</div>}
            <NoteField value={o.staff_note} onSave={(v) => onUpdate(o.id, { staff_note: v })} placeholder="Catatan staf (opsional)" />
            <div className="flex gap-2 flex-wrap items-center">
              {wa && (
                <a href={wa} target="_blank" rel="noopener noreferrer" style={{ background: "#0F7B41" }} className="px-3 py-2 rounded-lg text-xs font-semibold text-white">Balas WhatsApp</a>
              )}
              <div className="flex-1" />
              {actionsFor(o).map((a) => (
                <button
                  key={a.to}
                  onClick={() => { if (a.danger && !confirm(`Batalkan pesanan ${o.order_no}?`)) return; onUpdate(o.id, { status: a.to }); }}
                  style={a.primary ? { background: "var(--accent)", color: "#fff", borderColor: "var(--accent)" } : { background: "var(--surface2)", color: a.danger ? "var(--danger)" : "var(--text)", borderColor: "var(--border)" }}
                  className="px-3 py-2 rounded-lg text-xs font-semibold border"
                >
                  {a.label}
                </button>
              ))}
            </div>
          </div>
        );
      })}
    </div>
  );
}

function TradeInView({ requests, missing, onUpdate, storeName }) {
  const [filter, setFilter] = useState("aktif");
  const count = (fn) => requests.filter(fn).length;
  const shown = requests.filter((t) => (filter === "semua" ? true : filter === "aktif" ? t.status === "baru" || t.status === "ditaksir" : t.status === filter));

  return (
    <div className="space-y-4 max-w-3xl">
      <h1 style={{ fontFamily: FONT_DISPLAY }} className="text-xl font-semibold">Tukar Tambah</h1>
      <div style={{ color: "var(--muted)" }} className="text-xs">Pengajuan tukar tambah dari katalog. Isi taksiran harga, lalu kirim ke pembeli lewat WhatsApp.</div>
      {missing && <MigrationNotice file="migrasi-pesanan-online.sql" />}
      {!missing && (
        <FilterChips
          value={filter} onChange={setFilter}
          options={[
            { id: "aktif", label: "Perlu diproses", count: count((t) => t.status === "baru" || t.status === "ditaksir") },
            { id: "selesai", label: "Selesai", count: count((t) => t.status === "selesai") },
            { id: "ditolak", label: "Ditolak", count: count((t) => t.status === "ditolak") },
            { id: "semua", label: "Semua", count: requests.length },
          ]}
        />
      )}
      {!missing && shown.length === 0 && (
        <div style={{ background: "var(--surface)", borderColor: "var(--border)", color: "var(--muted)" }} className="rounded-xl border p-8 text-sm text-center">
          {requests.length === 0 ? "Belum ada pengajuan tukar tambah. Pengajuan dari katalog akan muncul di sini." : "Tidak ada pengajuan di kategori ini."}
        </div>
      )}
      {shown.map((t) => <TradeInCard key={t.id} t={t} onUpdate={onUpdate} storeName={storeName} />)}
    </div>
  );
}

function TradeInCard({ t, onUpdate, storeName }) {
  const [est, setEst] = useState(t.estimate ? String(t.estimate) : "");
  useEffect(() => { setEst(t.estimate ? String(t.estimate) : ""); }, [t.estimate]);
  const estNum = Number(est) || 0;
  const text = `Halo ${t.customer_name}, ini taksiran dari ${storeName || "toko kami"} untuk tukar tambah ${t.old_phone}${t.target_name ? ` ke ${t.target_name}` : ""} (No. ${t.request_no}):\nTaksiran HP lama: ${rp(estNum)}.\nHarga final dikonfirmasi setelah unit dicek langsung di toko. Silakan datang kapan saja ya.`;
  const wa = estNum > 0 ? waLink(t.customer_phone, text) : "";
  const rows = [
    ["HP lama", t.old_phone], ["Kondisi", t.condition], ["Kelengkapan", t.completeness], ["Mau tukar ke", t.target_name], ["Catatan", t.note],
  ].filter(([, v]) => v);

  return (
    <div style={{ background: "var(--surface)", borderColor: "var(--border)" }} className="rounded-xl border p-4 space-y-3">
      <div className="flex items-start justify-between gap-3 flex-wrap">
        <div>
          <div style={{ fontFamily: FONT_MONO, color: "var(--accent)" }} className="text-sm font-bold">{t.request_no}</div>
          <div style={{ color: "var(--muted)" }} className="text-xs">{fmtDate(t.created_at)}</div>
        </div>
        <StatusPill map={TRADE_STATUS} status={t.status} />
      </div>
      <div className="text-sm"><span className="font-semibold">{t.customer_name}</span><span style={{ color: "var(--muted)" }}> · {t.customer_phone}</span></div>
      <div style={{ background: "var(--surface2)", borderColor: "var(--border)" }} className="rounded-lg border divide-y text-sm">
        {rows.map(([k, v]) => (
          <div key={k} style={{ borderColor: "var(--border)" }} className="flex gap-3 px-3 py-2">
            <div style={{ color: "var(--muted)" }} className="text-xs w-24 shrink-0 pt-0.5">{k}</div>
            <div className="font-medium min-w-0 break-words">{v}</div>
          </div>
        ))}
      </div>
      <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
        <Field label="Taksiran harga HP lama (Rp)">
          <Input
            value={est} type="number" placeholder="Contoh: 2500000" onChange={setEst}
            onBlur={() => { if (estNum !== (Number(t.estimate) || 0)) onUpdate(t.id, { estimate: estNum || null }); }}
          />
        </Field>
        <Field label="Status">
          <select
            value={t.status} onChange={(e) => onUpdate(t.id, { status: e.target.value })}
            style={{ background: "var(--surface2)", color: "var(--text)", borderColor: "var(--border)" }}
            className="w-full rounded-lg border px-3 py-2 text-sm outline-none"
          >
            {Object.entries(TRADE_STATUS).map(([k, v]) => <option key={k} value={k}>{v.label}</option>)}
          </select>
        </Field>
      </div>
      <NoteField value={t.staff_note} onSave={(v) => onUpdate(t.id, { staff_note: v })} placeholder="Catatan staf (opsional)" />
      <div className="flex gap-2 flex-wrap items-center">
        {wa ? (
          <a
            href={wa} target="_blank" rel="noopener noreferrer"
            onClick={() => { const patch = { estimate: estNum }; if (t.status === "baru") patch.status = "ditaksir"; onUpdate(t.id, patch); }}
            style={{ background: "#0F7B41" }} className="px-3 py-2 rounded-lg text-xs font-semibold text-white"
          >
            Kirim taksiran via WhatsApp
          </a>
        ) : (
          <span style={{ color: "var(--muted)" }} className="text-xs">{estNum > 0 ? "Nomor WhatsApp pembeli tidak valid." : "Isi taksiran harga dulu untuk kirim lewat WhatsApp."}</span>
        )}
      </div>
    </div>
  );
}

function StokNotifSection({ title, color, rows }) {
  if (rows.length === 0) return null;
  return (
    <div style={{ background: "var(--surface)", borderColor: "var(--border)" }} className="rounded-xl border p-4 space-y-2">
      <div style={{ fontFamily: FONT_DISPLAY, color }} className="text-sm font-semibold">{title} ({rows.length})</div>
      <div className="divide-y" style={{ borderColor: "var(--border)" }}>
        {rows.map((x) => (
          <div key={x.p.id} style={{ borderColor: "var(--border)" }} className="flex items-center justify-between gap-3 py-2">
            <div className="min-w-0">
              <div className="text-sm font-medium truncate">{x.p.name}</div>
              <div style={{ color: "var(--muted)" }} className="text-xs">{[x.p.brand, x.p.type === "phone" ? "Handphone" : (x.p.category || "Aksesoris")].filter(Boolean).join(" · ")}</div>
            </div>
            <div className="text-right shrink-0">
              <div style={{ fontFamily: FONT_MONO, color }} className="text-sm font-bold">{x.stock} {x.p.type === "phone" ? "unit" : "pcs"}</div>
              <div style={{ color: "var(--muted)" }} className="text-xs">batas ≤ {x.limit}</div>
            </div>
          </div>
        ))}
      </div>
    </div>
  );
}

function StokNotifView({ products, storeName }) {
  const [copied, setCopied] = useState(false);
  const items = products
    .map((p) => ({ p, stock: availableStock(p), limit: p.type === "phone" ? PHONE_LOW : ACCESSORY_LOW }))
    .filter((x) => x.stock <= x.limit)
    .sort((a, b) => a.stock - b.stock || a.p.name.localeCompare(b.p.name, "id"));
  const empty = items.filter((x) => x.stock === 0);
  const low = items.filter((x) => x.stock > 0);

  const line = (x) => `- ${x.p.name}${x.p.brand ? ` (${x.p.brand})` : ""}${x.stock > 0 ? `, sisa ${x.stock}` : ""}`;
  const text =
    `Stok perlu diisi ulang di ${storeName || "toko"} (${new Date().toLocaleDateString("id-ID", { day: "2-digit", month: "long", year: "numeric" })}):\n` +
    (empty.length ? `\nHABIS:\n${empty.map(line).join("\n")}\n` : "") +
    (low.length ? `\nMENIPIS:\n${low.map(line).join("\n")}\n` : "");

  async function copy() {
    try { await navigator.clipboard.writeText(text); setCopied(true); setTimeout(() => setCopied(false), 1600); }
    catch (e) { alert("Tidak bisa menyalin otomatis. Pakai tombol WhatsApp saja."); }
  }

  return (
    <div className="space-y-4 max-w-3xl">
      <h1 style={{ fontFamily: FONT_DISPLAY }} className="text-xl font-semibold">Notifikasi Stok</h1>
      <div style={{ color: "var(--muted)" }} className="text-xs">Produk yang habis atau hampir habis. Batas menipis: HP {PHONE_LOW} unit, aksesoris {ACCESSORY_LOW} pcs.</div>
      {items.length === 0 ? (
        <div style={{ background: "var(--surface)", borderColor: "var(--border)", color: "var(--muted)" }} className="rounded-xl border p-8 text-sm text-center">Semua stok aman. Tidak ada produk yang perlu diisi ulang.</div>
      ) : (
        <>
          <div className="flex gap-2 flex-wrap">
            <button onClick={copy} style={{ background: "var(--surface)", color: "var(--accent)", borderColor: "var(--border)" }} className="px-3 py-2 rounded-lg text-xs font-semibold border">{copied ? "Tersalin ✓" : "Salin daftar"}</button>
            <a href={`https://wa.me/?text=${encodeURIComponent(text)}`} target="_blank" rel="noopener noreferrer" style={{ background: "#0F7B41" }} className="px-3 py-2 rounded-lg text-xs font-semibold text-white">Bagikan ke WhatsApp</a>
          </div>
          <StokNotifSection title="Habis" color="var(--danger)" rows={empty} />
          <StokNotifSection title="Menipis" color="var(--warning)" rows={low} />
        </>
      )}
    </div>
  );
}

/* ---------------- Katalog online: Slide Utama, Banner Promosi, Ikon Merek ---------------- */
const SMALL_BTN_STYLE = { background: "var(--surface2)", color: "var(--text)", borderColor: "var(--border)" };

function CatalogCard({ title, hint, children }) {
  return (
    <div style={{ background: "var(--surface)", borderColor: "var(--border)" }} className="rounded-xl border p-4 space-y-3">
      <div style={{ fontFamily: FONT_DISPLAY }} className="text-sm font-semibold">{title}</div>
      {hint && <div style={{ color: "var(--muted)" }} className="text-xs">{hint}</div>}
      {children}
    </div>
  );
}

function MigrationNotice({ file = "migrasi-banner-merek.sql" }) {
  return (
    <div style={{ background: "var(--warningSoft)", color: "var(--warning)" }} className="rounded-lg p-3 text-xs">
      Tabel ini belum ada di database. Jalankan file <b>{file}</b> di Supabase (SQL Editor), lalu buka ulang halaman ini.
    </div>
  );
}

function CatalogPdfCard() {
  const base = typeof window !== "undefined" ? window.location.origin : "";
  const [copied, setCopied] = useState(false);
  async function copy() {
    try { await navigator.clipboard.writeText(base + "/"); setCopied(true); setTimeout(() => setCopied(false), 1600); }
    catch (e) { alert("Tidak bisa menyalin otomatis. Salin dari kolom alamat browser."); }
  }
  return (
    <CatalogCard title="Katalog PDF" hint="Daftar produk siap cetak lengkap dengan foto dan harga terbaru. Buka halamannya, pilih Handphone atau Aksesoris, tekan Cetak lalu pilih Simpan sebagai PDF, kemudian kirim file-nya ke pelanggan.">
      <div className="flex gap-2 flex-wrap">
        <a href="/katalog-pdf" target="_blank" rel="noopener noreferrer" style={{ background: "var(--accent)" }} className="px-3 py-2 rounded-lg text-xs font-semibold text-white">Buka Katalog PDF</a>
        <a href={`https://wa.me/?text=${encodeURIComponent("Katalog terbaru Eksfone, cek stok dan harga di sini: " + base + "/")}`} target="_blank" rel="noopener noreferrer" style={{ background: "#0F7B41" }} className="px-3 py-2 rounded-lg text-xs font-semibold text-white">Bagikan link katalog ke WhatsApp</a>
        <button onClick={copy} style={SMALL_BTN_STYLE} className="px-3 py-2 rounded-lg text-xs font-semibold border">{copied ? "Tersalin ✓" : "Salin link katalog"}</button>
      </div>
    </CatalogCard>
  );
}

function HeroSlideCard({ settings, onSave }) {
  const [busy, setBusy] = useState(false);
  const [msg, setMsg] = useState({ text: "", bad: false });
  const image = settings.heroImageUrl || "";

  async function persist(next) {
    const res = await onSave(next);
    if (res === "no-hero-columns") setMsg({ text: "Belum tersimpan permanen: jalankan file migrasi-banner-merek.sql di Supabase dulu.", bad: true });
    else if (res === "error") setMsg({ text: "Gagal menyimpan. Cek koneksi internet.", bad: true });
    else setMsg({ text: "Tersimpan ✓", bad: false });
    return res;
  }

  async function pick(e) {
    const file = e.target.files[0];
    e.target.value = "";
    if (!file) return;
    setBusy(true); setMsg({ text: "", bad: false });
    try {
      const blob = await resizeImage(file, 1600, 1000, "image/jpeg", 0.85);
      const url = await uploadPublicImage(blob, "hero", "slide-utama");
      if (!url) throw new Error("Upload gagal. Cek koneksi internet.");
      const old = image;
      const res = await persist({ ...settings, heroImageUrl: url });
      if (res === "ok" && old) removeStoredImage(old);
    } catch (err) {
      setMsg({ text: err.message, bad: true });
    }
    setBusy(false);
  }

  async function clear() {
    const old = image;
    setBusy(true);
    const res = await persist({ ...settings, heroImageUrl: "" });
    if (res === "ok" && old) removeStoredImage(old);
    setBusy(false);
  }

  return (
    <CatalogCard title="Slide Utama Katalog" hint="Slide pertama di bagian atas katalog. Kosongkan gambar kalau mau pakai tulisan bawaan.">
      <div
        style={{ aspectRatio: "16 / 5", background: image ? "var(--surface2)" : settings.heroTextDark ? "linear-gradient(135deg,#FFFFFF,#EDE7FF)" : "linear-gradient(135deg,#1E1B2E,#3A1FA0)", borderColor: "var(--border)" }}
        className="rounded-lg border overflow-hidden flex items-center justify-center"
      >
        {image ? (
          <img src={image} alt="Slide utama" className="w-full h-full object-cover" />
        ) : (
          <span style={{ color: settings.heroTextDark ? "#1E1B2E" : "#FFFFFF", fontFamily: FONT_DISPLAY }} className="text-lg font-semibold px-4 text-center">semuanya di {settings.storeName || "toko kami"}.</span>
        )}
      </div>
      <div className="flex gap-2 flex-wrap">
        <label style={SMALL_BTN_STYLE} className="px-3 py-2 rounded-lg text-xs font-semibold border flex items-center gap-2 cursor-pointer">
          <Upload size={14} /> {busy ? "Memproses..." : image ? "Ganti gambar" : "Upload gambar"}
          <input type="file" accept="image/*" onChange={pick} disabled={busy} className="hidden" />
        </label>
        {image && (
          <button onClick={clear} disabled={busy} style={{ ...SMALL_BTN_STYLE, color: "var(--danger)" }} className="px-3 py-2 rounded-lg text-xs font-semibold border flex items-center gap-2">
            <Trash2 size={14} /> Hapus gambar
          </button>
        )}
      </div>
      {!image && (
        <label className="flex items-center gap-2 text-xs" style={{ color: "var(--text)" }}>
          <input type="checkbox" checked={!!settings.heroTextDark} onChange={(e) => persist({ ...settings, heroTextDark: e.target.checked })} />
          Pakai warna terang (tulisan gelap) untuk slide tanpa gambar
        </label>
      )}
      <div style={{ color: "var(--muted)" }} className="text-xs">Ukuran ideal 1600 x 500 px. Taruh tulisan di bagian tengah gambar karena tepi bisa terpotong di HP.</div>
      {msg.text && <div style={{ color: msg.bad ? "var(--danger)" : "var(--success)" }} className="text-xs">{msg.text}</div>}
    </CatalogCard>
  );
}

function BannerManager() {
  const [rows, setRows] = useState([]);
  const [loading, setLoading] = useState(true);
  const [missing, setMissing] = useState(false);
  const [busy, setBusy] = useState(false);
  const [msg, setMsg] = useState({ text: "", bad: false });

  async function reload() {
    const r = await fetchHeroBanners();
    setRows(r.rows); setMissing(r.missing); setLoading(false);
  }
  useEffect(() => { reload(); }, []);

  async function addFiles(e) {
    const files = Array.from(e.target.files || []);
    e.target.value = "";
    if (!files.length) return;
    setBusy(true); setMsg({ text: "", bad: false });
    let next = rows.reduce((m, r) => Math.max(m, Number(r.sort_order) || 0), -1) + 1;
    let added = 0;
    for (const file of files) {
      try {
        const blob = await resizeImage(file, 1600, 1000, "image/jpeg", 0.85);
        const url = await uploadPublicImage(blob, "banners", "banner");
        if (!url) throw new Error("Upload gagal. Cek koneksi internet.");
        const { error } = await supabase.from("hero_banners").insert({ title: "", subtitle: "", image_url: url, sort_order: next, active: true });
        if (error) { console.error("insert hero_banners", error); throw new Error("Gagal menyimpan banner."); }
        next += 1; added += 1;
      } catch (err) {
        setMsg({ text: err.message, bad: true });
        break;
      }
    }
    await reload();
    if (added) setMsg({ text: added + " banner ditambahkan ✓", bad: false });
    setBusy(false);
  }

  function setLocal(id, patch) { setRows((rs) => rs.map((r) => (r.id === id ? { ...r, ...patch } : r))); }
  async function saveRow(id, patch) {
    const { error } = await supabase.from("hero_banners").update(patch).eq("id", id);
    if (error) { console.error("update hero_banners", error); setMsg({ text: "Gagal menyimpan perubahan banner.", bad: true }); }
  }
  async function move(i, dir) {
    const j = i + dir;
    if (j < 0 || j >= rows.length) return;
    const next = rows.slice();
    [next[i], next[j]] = [next[j], next[i]];
    const reordered = next.map((r, idx) => ({ ...r, sort_order: idx }));
    setRows(reordered);
    await Promise.all(reordered.filter((r, idx) => Number(rows.find((o) => o.id === r.id)?.sort_order) !== idx).map((r) => saveRow(r.id, { sort_order: r.sort_order })));
  }
  async function remove(row) {
    if (!confirm("Hapus banner ini dari katalog?")) return;
    const { error } = await supabase.from("hero_banners").delete().eq("id", row.id);
    if (error) { console.error("delete hero_banners", error); setMsg({ text: "Gagal menghapus banner.", bad: true }); return; }
    removeStoredImage(row.image_url);
    reload();
  }

  return (
    <CatalogCard title="Banner Promosi" hint="Slide promo yang muncul setelah slide utama di katalog. Urutan dari atas ke bawah sama dengan urutan geser di katalog. Disarankan maksimal 6 banner.">
      {missing && <MigrationNotice />}
      {loading && !missing && <div style={{ color: "var(--muted)" }} className="text-xs">Memuat banner...</div>}
      {!loading && !missing && rows.length === 0 && (
        <div style={{ color: "var(--muted)" }} className="text-xs">Belum ada banner. Katalog memakai slide bawaan sampai kamu menambahkan banner sendiri.</div>
      )}
      {rows.map((b, i) => (
        <div key={b.id} style={{ borderColor: "var(--border)", background: "var(--surface2)" }} className="rounded-lg border p-2 space-y-2">
          <div style={{ aspectRatio: "16 / 5", background: "var(--border)" }} className="rounded-md overflow-hidden relative">
            {b.image_url ? <img src={b.image_url} alt={b.title || "Banner"} className="w-full h-full object-cover" /> : <div style={{ color: "var(--muted)" }} className="w-full h-full flex items-center justify-center text-xs">Tanpa gambar</div>}
            {!b.active && <div style={{ background: "rgba(255,255,255,0.75)", color: "var(--text)" }} className="absolute inset-0 flex items-center justify-center text-xs font-semibold">Tidak ditampilkan</div>}
          </div>
          <Input value={b.title || ""} onChange={(v) => setLocal(b.id, { title: v })} onBlur={() => saveRow(b.id, { title: b.title || "" })} placeholder="Judul di atas gambar (opsional)" />
          <Input value={b.subtitle || ""} onChange={(v) => setLocal(b.id, { subtitle: v })} onBlur={() => saveRow(b.id, { subtitle: b.subtitle || "" })} placeholder="Keterangan singkat (opsional)" />
          <div className="flex items-center gap-2 flex-wrap">
            <label className="flex items-center gap-1.5 text-xs" style={{ color: "var(--text)" }}>
              <input type="checkbox" checked={b.active !== false} onChange={(e) => { setLocal(b.id, { active: e.target.checked }); saveRow(b.id, { active: e.target.checked }); }} />
              Tampilkan
            </label>
            <div className="flex-1" />
            <button onClick={() => move(i, -1)} disabled={i === 0} aria-label="Naikkan" style={SMALL_BTN_STYLE} className="w-9 h-9 rounded-lg border text-sm font-semibold disabled:opacity-40">↑</button>
            <button onClick={() => move(i, 1)} disabled={i === rows.length - 1} aria-label="Turunkan" style={SMALL_BTN_STYLE} className="w-9 h-9 rounded-lg border text-sm font-semibold disabled:opacity-40">↓</button>
            <button onClick={() => remove(b)} aria-label="Hapus banner" style={{ ...SMALL_BTN_STYLE, color: "var(--danger)" }} className="w-9 h-9 rounded-lg border flex items-center justify-center"><Trash2 size={15} /></button>
          </div>
        </div>
      ))}
      {!missing && (
        <label style={{ background: "var(--accent)" }} className="w-full py-2.5 rounded-lg text-sm font-semibold text-white flex items-center justify-center gap-2 cursor-pointer">
          <Plus size={15} /> {busy ? "Memproses..." : "Tambah banner (bisa pilih banyak)"}
          <input type="file" accept="image/*" multiple onChange={addFiles} disabled={busy} className="hidden" />
        </label>
      )}
      {msg.text && <div style={{ color: msg.bad ? "var(--danger)" : "var(--success)" }} className="text-xs">{msg.text}</div>}
    </CatalogCard>
  );
}

function BrandIconManager({ products }) {
  const [icons, setIcons] = useState([]);
  const [loading, setLoading] = useState(true);
  const [missing, setMissing] = useState(false);
  const [busyBrand, setBusyBrand] = useState("");
  const [msg, setMsg] = useState({ text: "", bad: false });

  async function reload() {
    const r = await fetchBrandIcons();
    setIcons(r.rows); setMissing(r.missing); setLoading(false);
  }
  useEffect(() => { reload(); }, []);

  const brands = useMemo(() => {
    const out = BRAND_OPTIONS.filter((b) => b !== "Lainnya");
    const seen = new Set(out.map((b) => b.toLowerCase()));
    (products || []).forEach((p) => {
      const b = (p.brand || "").trim();
      if (b && !seen.has(b.toLowerCase())) { seen.add(b.toLowerCase()); out.push(b); }
    });
    return out;
  }, [products]);

  const iconOf = (brand) => icons.find((r) => String(r.brand).toLowerCase() === brand.toLowerCase());

  async function pick(brand, e) {
    const file = e.target.files[0];
    e.target.value = "";
    if (!file) return;
    setBusyBrand(brand); setMsg({ text: "", bad: false });
    try {
      const blob = await resizeImage(file, 256, 256, "image/png");
      const url = await uploadPublicImage(blob, "brand-icons", brand);
      if (!url) throw new Error("Upload gagal. Cek koneksi internet.");
      const existing = iconOf(brand);
      const { error } = await supabase.from("brand_icons").upsert({ brand: existing ? existing.brand : brand, image_url: url });
      if (error) { console.error("upsert brand_icons", error); throw new Error("Gagal menyimpan ikon."); }
      if (existing) removeStoredImage(existing.image_url);
      await reload();
      setMsg({ text: "Ikon " + brand + " tersimpan ✓", bad: false });
    } catch (err) {
      setMsg({ text: err.message, bad: true });
    }
    setBusyBrand("");
  }

  async function remove(brand) {
    const existing = iconOf(brand);
    if (!existing) return;
    const { error } = await supabase.from("brand_icons").delete().eq("brand", existing.brand);
    if (error) { console.error("delete brand_icons", error); setMsg({ text: "Gagal menghapus ikon.", bad: true }); return; }
    removeStoredImage(existing.image_url);
    reload();
  }

  return (
    <CatalogCard title="Ikon Merek Handphone" hint="Logo kecil untuk navigasi “Belanja berdasarkan Merek” di katalog. Pakai gambar persegi, latar transparan paling bagus. Merek tanpa ikon tampil sebagai inisial.">
      {missing && <MigrationNotice />}
      {loading && !missing && <div style={{ color: "var(--muted)" }} className="text-xs">Memuat ikon merek...</div>}
      {!missing && brands.map((brand) => {
        const ic = iconOf(brand);
        const busy = busyBrand === brand;
        return (
          <div key={brand} style={{ borderColor: "var(--border)", background: "var(--surface2)" }} className="rounded-lg border p-2 flex items-center gap-3">
            <div style={{ background: "var(--surface)", borderColor: "var(--border)", color: "var(--accent)" }} className="w-12 h-12 rounded-xl border overflow-hidden flex items-center justify-center flex-none text-sm font-bold">
              {ic ? <img src={ic.image_url} alt="" className="w-full h-full object-contain p-1" /> : brand.slice(0, 2)}
            </div>
            <div className="flex-1 min-w-0 text-sm font-semibold truncate">{brand}</div>
            <label style={SMALL_BTN_STYLE} className="px-3 py-2 rounded-lg text-xs font-semibold border flex items-center gap-1.5 cursor-pointer flex-none">
              <Upload size={13} /> {busy ? "..." : ic ? "Ganti" : "Upload"}
              <input type="file" accept="image/*" onChange={(e) => pick(brand, e)} disabled={!!busyBrand} className="hidden" />
            </label>
            {ic && (
              <button onClick={() => remove(brand)} aria-label={"Hapus ikon " + brand} style={{ ...SMALL_BTN_STYLE, color: "var(--danger)" }} className="w-9 h-9 rounded-lg border flex items-center justify-center flex-none"><Trash2 size={14} /></button>
            )}
          </div>
        );
      })}
      {msg.text && <div style={{ color: msg.bad ? "var(--danger)" : "var(--success)" }} className="text-xs">{msg.text}</div>}
    </CatalogCard>
  );
}

/* ---------------- Pengaturan ---------------- */
function Pengaturan({ settings, onSave, products, transactions, customers, cashEntries, onRestore }) {
  const [storeName, setStoreName] = useState(settings.storeName || "");
  const [address, setAddress] = useState(settings.address || "");
  const [phone, setPhone] = useState(settings.phone || "");
  const [pointsPerRupiah, setPointsPerRupiah] = useState(settings.pointsPerRupiah || 10000);
  const [rupiahPerPoint, setRupiahPerPoint] = useState(settings.rupiahPerPoint || 100);
  const [taxEnabled, setTaxEnabled] = useState(settings.taxEnabled || false);
  const [taxPercent, setTaxPercent] = useState(settings.taxPercent || 11);
  const [saved, setSaved] = useState(false);
  const [restoreMsg, setRestoreMsg] = useState("");

  function save() {
    onSave({
      ...settings,
      storeName: storeName.trim(), address: address.trim(), phone: phone.trim(),
      pointsPerRupiah: Number(pointsPerRupiah) || 10000, rupiahPerPoint: Number(rupiahPerPoint) || 100,
      taxEnabled, taxPercent: Number(taxPercent) || 11,
    });
    setSaved(true);
    setTimeout(() => setSaved(false), 1500);
  }

  function handleBackup() {
    const payload = JSON.stringify({ products, transactions, customers, cashEntries, settings, exportedAt: new Date().toISOString() }, null, 2);
    const blob = new Blob([payload], { type: "application/json" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = `backup-pos-${todayStr()}.json`;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    URL.revokeObjectURL(url);
  }

  function handleRestoreFile(e) {
    const file = e.target.files[0];
    if (!file) return;
    setRestoreMsg("");
    const reader = new FileReader();
    reader.onload = async () => {
      try {
        const parsed = JSON.parse(reader.result);
        if (!Array.isArray(parsed.products) || !Array.isArray(parsed.transactions)) throw new Error("format file tidak sesuai");
        if (confirm("Pulihkan data dari file ini? Data yang sedang berjalan saat ini akan ditimpa.")) {
          setRestoreMsg("Memulihkan data...");
          await onRestore(parsed);
          setRestoreMsg("Data berhasil dipulihkan.");
        }
      } catch (err) {
        setRestoreMsg("Gagal membaca file backup: " + err.message);
      }
    };
    reader.readAsText(file);
    e.target.value = "";
  }

  return (
    <div className="space-y-4 max-w-2xl">
      <div className="flex items-center justify-between gap-3 flex-wrap">
        <h1 style={{ fontFamily: FONT_DISPLAY }} className="text-xl font-semibold">Pengaturan Toko</h1>
        <a href="/" target="_blank" rel="noopener noreferrer" style={{ color: "var(--accent)", borderColor: "var(--border)", background: "var(--surface)" }} className="text-xs font-semibold border rounded-lg px-3 py-1.5">Lihat katalog online</a>
      </div>
      <div style={{ background: "var(--surface)", borderColor: "var(--border)" }} className="rounded-xl border p-4 space-y-3">
        <Field label={<span className="flex items-center gap-1"><Store size={12} /> Nama Toko</span>}><Input value={storeName} onChange={setStoreName} placeholder="Toko HP Saya" /></Field>
        <Field label={<span className="flex items-center gap-1"><MapPin size={12} /> Alamat</span>}><Input value={address} onChange={setAddress} placeholder="Jl. Contoh No. 1" /></Field>
        <Field label={<span className="flex items-center gap-1"><Phone size={12} /> No. Telepon / WhatsApp (dipakai tombol WA di katalog)</span>}><Input value={phone} onChange={setPhone} placeholder="0812xxxxxxx" /></Field>
        <button onClick={save} style={{ background: "var(--accent)" }} className="w-full py-2.5 rounded-lg text-sm font-semibold text-white">
          {saved ? "Tersimpan ✓" : "Simpan Pengaturan"}
        </button>
      </div>

      <HeroSlideCard settings={settings} onSave={onSave} />
      <BannerManager />
      <BrandIconManager products={products} />
      <CatalogPdfCard />

      <div style={{ background: "var(--surface)", borderColor: "var(--border)" }} className="rounded-xl border p-4 space-y-3">
        <div style={{ fontFamily: FONT_DISPLAY }} className="text-sm font-semibold">Program Loyalitas</div>
        <div style={{ color: "var(--muted)" }} className="text-xs">Atur cara pelanggan dapat poin dan cara poin ditukar jadi diskon.</div>
        <Field label="Belanja berapa Rupiah untuk dapat 1 poin"><Input value={pointsPerRupiah} onChange={setPointsPerRupiah} type="number" placeholder="10000" /></Field>
        <Field label="Nilai 1 poin saat ditukar (Rp)"><Input value={rupiahPerPoint} onChange={setRupiahPerPoint} type="number" placeholder="100" /></Field>
      </div>

      <div style={{ background: "var(--surface)", borderColor: "var(--border)" }} className="rounded-xl border p-4 space-y-3">
        <div style={{ fontFamily: FONT_DISPLAY }} className="text-sm font-semibold">Pajak (PPN)</div>
        <div style={{ color: "var(--muted)" }} className="text-xs">Kalau diaktifkan, PPN otomatis ditambahin sebagai baris terpisah pas checkout & di invoice.</div>
        <label className="flex items-center gap-2 text-xs" style={{ color: "var(--text)" }}>
          <input type="checkbox" checked={taxEnabled} onChange={(e) => setTaxEnabled(e.target.checked)} />
          Aktifkan PPN
        </label>
        {taxEnabled && (
          <Field label="Persentase PPN (%)"><Input value={taxPercent} onChange={setTaxPercent} type="number" placeholder="11" /></Field>
        )}
      </div>

      <div style={{ background: "var(--surface)", borderColor: "var(--border)" }} className="rounded-xl border p-4 space-y-3">
        <div style={{ fontFamily: FONT_DISPLAY }} className="text-sm font-semibold">Cadangkan & Pulihkan Data</div>
        <div style={{ color: "var(--muted)" }} className="text-xs">
          Data produk, stok, dan transaksi tersimpan online di database dan otomatis sinkron ke semua device. Tetap disarankan unduh cadangan secara berkala untuk jaga-jaga.
        </div>
        <button
          onClick={handleBackup}
          style={{ background: "var(--surface2)", color: "var(--accent)", borderColor: "var(--border)" }}
          className="w-full py-2.5 rounded-lg text-sm font-semibold border flex items-center justify-center gap-2"
        >
          <Download size={15} /> Unduh Backup (JSON)
        </button>
        <label
          style={{ background: "var(--surface2)", color: "var(--text)", borderColor: "var(--border)" }}
          className="w-full py-2.5 rounded-lg text-sm font-semibold border flex items-center justify-center gap-2 cursor-pointer"
        >
          <Upload size={15} /> Pulihkan dari Backup
          <input type="file" accept="application/json" onChange={handleRestoreFile} className="hidden" />
        </label>
        {restoreMsg && (
          <div style={{ color: restoreMsg.startsWith("Gagal") ? "var(--danger)" : "var(--success)" }} className="text-xs">{restoreMsg}</div>
        )}
      </div>
    </div>
  );
}

/* ---------------- Pelanggan (CRM) ---------------- */
function PelangganView({ customers, transactions, onSave, onDelete }) {
  const [query, setQuery] = useState("");
  const [modal, setModal] = useState(null); // null | 'new' | customer object
  const [detailId, setDetailId] = useState(null);

  const filtered = customers.filter((c) => {
    const q = query.trim().toLowerCase();
    return !q || c.name.toLowerCase().includes(q) || (c.phone || "").includes(q);
  });

  const detail = customers.find((c) => c.id === detailId) || null;
  const detailTx = detail
    ? transactions.filter((t) => t.customerId === detail.id).sort((a, b) => new Date(b.date) - new Date(a.date))
    : [];

  return (
    <div className="space-y-4">
      <div className="flex items-center justify-between flex-wrap gap-3">
        <h1 style={{ fontFamily: FONT_DISPLAY }} className="text-xl font-semibold">Pelanggan</h1>
        <button
          onClick={() => setModal("new")}
          style={{ background: "var(--accent)" }}
          className="flex items-center gap-1.5 px-3 py-2 rounded-lg text-sm font-medium text-white"
        >
          <Plus size={15} /> Tambah Pelanggan
        </button>
      </div>

      <div style={{ background: "var(--surface)", borderColor: "var(--border)" }} className="rounded-xl border p-2 flex items-center gap-2 max-w-sm">
        <Search size={15} style={{ color: "var(--muted)" }} />
        <input value={query} onChange={(e) => setQuery(e.target.value)} placeholder="Cari nama / no. HP..." style={{ color: "var(--text)" }} className="bg-transparent outline-none text-sm flex-1" />
      </div>

      <div className="grid sm:grid-cols-2 lg:grid-cols-3 gap-3">
        {filtered.length === 0 && <div style={{ color: "var(--muted)" }} className="text-sm col-span-full text-center py-10">Belum ada pelanggan. Tambahin biar bisa mulai kumpulin poin.</div>}
        {filtered.map((c) => (
          <button
            key={c.id}
            onClick={() => setDetailId(c.id)}
            style={{ background: "var(--surface)", borderColor: "var(--border)" }}
            className="text-left rounded-xl border p-4 hover:opacity-90"
          >
            <div className="flex items-start justify-between gap-2">
              <div className="min-w-0">
                <div className="text-sm font-medium truncate">{c.name}</div>
                <div style={{ color: "var(--muted)" }} className="text-xs">{c.phone || "-"}</div>
              </div>
              <span style={{ background: "var(--successSoft)", color: "var(--success)" }} className="text-xs px-2 py-0.5 rounded-full font-medium shrink-0">
                {c.points} poin
              </span>
            </div>
          </button>
        ))}
      </div>

      {modal && (
        <CustomerModal
          customer={modal === "new" ? null : modal}
          onClose={() => setModal(null)}
          onSave={(c) => { onSave(c); setModal(null); }}
        />
      )}
      {detail && (
        <CustomerDetailModal
          customer={detail}
          transactions={detailTx}
          onClose={() => setDetailId(null)}
          onEdit={() => { setModal(detail); setDetailId(null); }}
          onDelete={() => {
            if (confirm(`Hapus pelanggan "${detail.name}"? Riwayat transaksinya tetap tersimpan.`)) {
              onDelete(detail.id);
              setDetailId(null);
            }
          }}
        />
      )}
    </div>
  );
}

function CustomerModal({ customer, onClose, onSave }) {
  const [name, setName] = useState(customer?.name || "");
  const [phone, setPhone] = useState(customer?.phone || "");
  const [email, setEmail] = useState(customer?.email || "");
  const [address, setAddress] = useState(customer?.address || "");
  const [notes, setNotes] = useState(customer?.notes || "");
  const [error, setError] = useState("");

  function save() {
    if (!name.trim()) return setError("Nama wajib diisi.");
    setError("");
    onSave({
      id: customer?.id || genId(),
      name: name.trim(), phone: phone.trim(), email: email.trim(), address: address.trim(), notes: notes.trim(),
      points: customer?.points || 0,
    });
  }

  return (
    <div className="fixed inset-0 z-50 flex items-center justify-center p-4" style={{ background: "rgba(0,0,0,0.6)" }}>
      <div style={{ background: "var(--surface)", borderColor: "var(--border)" }} className="rounded-xl border p-5 w-full max-w-md max-h-[85vh] overflow-y-auto">
        <div className="flex items-center justify-between mb-4">
          <div style={{ fontFamily: FONT_DISPLAY }} className="text-sm font-semibold">{customer ? "Edit Pelanggan" : "Tambah Pelanggan"}</div>
          <button onClick={onClose}><X size={16} style={{ color: "var(--muted)" }} /></button>
        </div>
        <div className="space-y-3">
          <Field label="Nama"><Input value={name} onChange={setName} placeholder="Nama pelanggan" /></Field>
          <div className="grid grid-cols-2 gap-2">
            <Field label="No. HP"><Input value={phone} onChange={setPhone} placeholder="08xxxxxxxxxx" /></Field>
            <Field label="Email"><Input value={email} onChange={setEmail} placeholder="opsional" /></Field>
          </div>
          <Field label="Alamat"><Input value={address} onChange={setAddress} placeholder="opsional" /></Field>
          <Field label="Catatan"><Input value={notes} onChange={setNotes} placeholder="opsional" /></Field>
          {error && <div style={{ color: "var(--danger)" }} className="text-xs">{error}</div>}
          <button onClick={save} style={{ background: "var(--accent)" }} className="w-full py-2.5 rounded-lg text-sm font-semibold text-white">Simpan</button>
        </div>
      </div>
    </div>
  );
}

function CustomerDetailModal({ customer, transactions, onClose, onEdit, onDelete }) {
  return (
    <div className="fixed inset-0 z-50 flex items-center justify-center p-4" style={{ background: "rgba(0,0,0,0.6)" }}>
      <div style={{ background: "var(--surface)", borderColor: "var(--border)" }} className="rounded-xl border p-5 w-full max-w-md max-h-[85vh] overflow-y-auto">
        <div className="flex items-center justify-between mb-3">
          <div style={{ fontFamily: FONT_DISPLAY }} className="text-sm font-semibold">{customer.name}</div>
          <button onClick={onClose}><X size={16} style={{ color: "var(--muted)" }} /></button>
        </div>
        <div style={{ color: "var(--muted)" }} className="text-xs space-y-0.5 mb-3">
          {customer.phone && <div>Telp: {customer.phone}</div>}
          {customer.email && <div>Email: {customer.email}</div>}
          {customer.address && <div>Alamat: {customer.address}</div>}
          {customer.notes && <div>Catatan: {customer.notes}</div>}
        </div>
        <div style={{ background: "var(--successSoft)", color: "var(--success)" }} className="rounded-lg px-3 py-2 text-sm font-semibold mb-3">
          {customer.points} poin tersedia
        </div>
        <div className="flex gap-2 mb-4">
          <button onClick={onEdit} style={{ background: "var(--surface2)", color: "var(--accent)" }} className="flex-1 py-2 rounded-lg text-xs font-medium">Edit</button>
          <button onClick={onDelete} style={{ background: "var(--dangerSoft)", color: "var(--danger)" }} className="flex-1 py-2 rounded-lg text-xs font-medium">Hapus</button>
        </div>
        <div style={{ fontFamily: FONT_DISPLAY }} className="text-xs font-semibold mb-2">Riwayat Pembelian</div>
        <div className="space-y-1 max-h-56 overflow-y-auto">
          {transactions.length === 0 && <div style={{ color: "var(--muted)" }} className="text-xs">Belum ada transaksi.</div>}
          {transactions.map((t) => (
            <div key={t.id} style={{ borderColor: "var(--border)" }} className="flex items-center justify-between text-xs border-b py-1.5 last:border-b-0">
              <div>
                <div style={{ fontFamily: FONT_MONO }}>{t.invoiceNo}</div>
                <div style={{ color: "var(--muted)" }} className="text-[10px]">{fmtDate(t.date)}</div>
              </div>
              <span style={{ fontFamily: FONT_MONO, color: "var(--accent)" }}>{rp(txNetTotal(t))}</span>
            </div>
          ))}
        </div>
      </div>
    </div>
  );
}

/* ---------------- Invoice Modal ---------------- */
function InvoiceModal({ tx, settings, customers, onClose }) {
  const [link, setLink] = useState("");
  const [busy, setBusy] = useState(false);
  const [copied, setCopied] = useState(false);
  const [msg, setMsg] = useState("");
  const customer = (customers || []).find((c) => c.id === tx.customerId);

  async function makeLink() {
    setBusy(true); setMsg("");
    const r = await ensureInvoiceToken(tx);
    setBusy(false);
    if (r.ok) setLink(`${window.location.origin}/invoice?t=${r.token}`);
    else setMsg(r.missing ? "Fitur ini butuh database diperbarui: jalankan file migrasi-invoice.sql di Supabase, lalu coba lagi." : "Gagal membuat link. Cek koneksi internet lalu coba lagi.");
  }
  async function copyLink() {
    try { await navigator.clipboard.writeText(link); setCopied(true); setTimeout(() => setCopied(false), 1600); }
    catch (e) { setMsg("Tidak bisa menyalin otomatis. Tekan lama pada link lalu salin."); }
  }
  const shareText = `Halo ${tx.customerName && tx.customerName !== "Umum" ? tx.customerName : "Kak"}, terima kasih sudah belanja di ${settings.storeName || "toko kami"}. Ini invoice digital kamu (${tx.invoiceNo}, total ${rp(tx.grandTotal || tx.total)}):\n${link}`;
  const shareHref = link ? (waLink(customer && customer.phone, shareText) || `https://wa.me/?text=${encodeURIComponent(shareText)}`) : "";

  return (
    <div className="fixed inset-0 z-50 flex items-center justify-center p-4" style={{ background: "rgba(0,0,0,0.6)" }}>
      <div style={{ background: "var(--surface)", borderColor: "var(--border)" }} className="rounded-xl border w-full max-w-sm max-h-[90vh] overflow-y-auto">
        <div className="flex items-center justify-between p-4 pb-0">
          <div style={{ fontFamily: FONT_DISPLAY }} className="text-sm font-semibold">Invoice</div>
          <button onClick={onClose}><X size={16} style={{ color: "var(--muted)" }} /></button>
        </div>

        <div id="print-invoice" className="p-5">
          <div style={{ background: "#fff", color: "#111", fontFamily: FONT_MONO }} className="rounded-lg p-4 relative">
            <div className="text-center mb-3">
              <div style={{ fontFamily: FONT_DISPLAY }} className="text-sm font-bold">{settings.storeName || "Toko HP"}</div>
              {settings.address && <div className="text-[10px]">{settings.address}</div>}
              {settings.phone && <div className="text-[10px]">{settings.phone}</div>}
            </div>
            <div className="border-t border-dashed border-gray-400 my-2" />
            <div className="text-[10px] flex justify-between"><span>No. Invoice</span><span>{tx.invoiceNo}</span></div>
            <div className="text-[10px] flex justify-between"><span>Tanggal</span><span>{fmtDate(tx.date)}</span></div>
            <div className="text-[10px] flex justify-between"><span>Pelanggan</span><span>{tx.customerName}</span></div>
            {tx.referral && <div className="text-[10px] flex justify-between"><span>Referral</span><span>{tx.referral}</span></div>}
            <div className="border-t border-dashed border-gray-400 my-2" />
            {tx.items.map((it, i) => (
              <div key={i} className="text-[10px] mb-1.5">
                <div className="flex justify-between font-semibold"><span>{it.name}</span><span>{rp(it.price * it.qty)}</span></div>
                <div className="flex justify-between text-gray-500">
                  <span>{it.qty} x {rp(it.price)}{it.imei ? ` · IMEI ${it.imei}${it.color ? " · " + it.color : ""}${it.condition ? " · " + it.condition : ""}${it.completeness ? " · " + it.completeness : ""}` : ""}</span>
                </div>
              </div>
            ))}
            <div className="border-t border-dashed border-gray-400 my-2" />
            <div className="text-[10px] flex justify-between"><span>Subtotal</span><span>{rp(tx.subtotal)}</span></div>
            {tx.discount > 0 && <div className="text-[10px] flex justify-between"><span>Diskon</span><span>-{rp(tx.discount)}</span></div>}
            {tx.pointsDiscount > 0 && <div className="text-[10px] flex justify-between"><span>Diskon poin ({tx.pointsRedeemed})</span><span>-{rp(tx.pointsDiscount)}</span></div>}
            {tx.tax > 0 && <div className="text-[10px] flex justify-between"><span>PPN ({tx.taxPercent}%)</span><span>{rp(tx.tax)}</span></div>}
            <div className="text-xs flex justify-between font-bold mt-1"><span>TOTAL</span><span>{rp(tx.grandTotal || tx.total)}</span></div>
            <div className="border-t border-dashed border-gray-400 my-2" />
            <div className="text-[10px] flex justify-between"><span>Bayar ({tx.paymentMethod})</span><span>{rp(tx.cashGiven)}</span></div>
            {tx.paymentMethod === "Tunai" && <div className="text-[10px] flex justify-between"><span>Kembali</span><span>{rp(tx.change)}</span></div>}
            {tx.pointsEarned > 0 && <div className="text-[10px] flex justify-between"><span>Poin didapat</span><span>+{tx.pointsEarned}</span></div>}
            <div className="text-center text-[10px] mt-3">Terima kasih atas kunjungan Anda</div>
          </div>
        </div>

        <div className="p-4 pt-0 space-y-2">
          <button onClick={() => window.print()} style={{ background: "var(--accent)" }} className="w-full py-2.5 rounded-lg text-sm font-semibold text-white flex items-center justify-center gap-2">
            <Printer size={15} /> Cetak Invoice
          </button>
          {!link ? (
            <button onClick={makeLink} disabled={busy} style={{ background: "var(--surface2)", color: "var(--text)", borderColor: "var(--border)" }} className="w-full py-2.5 rounded-lg text-sm font-semibold border flex items-center justify-center gap-2 disabled:opacity-60">
              <Link2 size={15} /> {busy ? "Membuat link..." : "Buat link invoice digital"}
            </button>
          ) : (
            <div className="space-y-2">
              <div style={{ background: "var(--surface2)", borderColor: "var(--border)", color: "var(--muted)", fontFamily: FONT_MONO }} className="rounded-lg border p-2 text-[10px] break-all select-all">{link}</div>
              <div className="flex gap-2">
                <a href={shareHref} target="_blank" rel="noopener noreferrer" style={{ background: "#0F7B41" }} className="flex-1 py-2.5 rounded-lg text-sm font-semibold text-white text-center">Kirim via WhatsApp</a>
                <button onClick={copyLink} style={{ background: "var(--surface2)", color: "var(--accent)", borderColor: "var(--border)" }} className="px-4 py-2.5 rounded-lg text-sm font-semibold border">{copied ? "Tersalin ✓" : "Salin link"}</button>
              </div>
              {customer && customer.phone ? <div style={{ color: "var(--muted)" }} className="text-[10px]">Pesan dikirim ke nomor pelanggan {customer.phone}.</div> : <div style={{ color: "var(--muted)" }} className="text-[10px]">Pelanggan ini belum punya nomor HP, jadi kamu pilih sendiri penerimanya di WhatsApp.</div>}
            </div>
          )}
          {msg && <div style={{ color: "var(--danger)" }} className="text-xs">{msg}</div>}
        </div>
      </div>
    </div>
  );
}
