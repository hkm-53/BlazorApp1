using BlazorApp1.Models;
using BlazorApp1.Pages;
using ClosedXML.Excel;
using DocumentFormat.OpenXml.Office2010.ExcelAc;
using DocumentFormat.OpenXml.Spreadsheet;
using DocumentFormat.OpenXml.Wordprocessing;
using System.Data;
using System.Globalization;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using static System.Runtime.InteropServices.JavaScript.JSType;

namespace BlazorApp1.Services
{
    public class ExcelService
    {
        private readonly CultureInfo _atCulture = new("de-AT");

        public List<MenueEintrag> LeseMenue(byte[] menueBytes)
        {
            var liste = new List<MenueEintrag>();
            using var ms = new MemoryStream(menueBytes);
            using var workbook = new XLWorkbook(ms);

            var sheet = workbook.TryGetWorksheet("Menue", out var s) ? s : workbook.Worksheet(1);
            int letzteZeile = sheet.LastRowUsed()?.RowNumber() ?? 1;

            for (int r = 2; r <= letzteZeile; r++)
            {
                string id = sheet.Cell(r, 1).GetString().Trim();
                string name = sheet.Cell(r, 2).GetString().Trim();
                string paramPfad = sheet.Cell(r, 3).GetString().Trim();
                string basis = sheet.Cell(r, 4).GetString().Trim();
                string unter = sheet.Cell(r, 5).GetString().Trim();
                string datei = sheet.Cell(r, 6).GetString().Trim();
                string blatt = sheet.Cell(r, 7).GetString().Trim();
                string status = sheet.Cell(r, 8).GetString().Trim();

                if (string.IsNullOrEmpty(id) || string.IsNullOrEmpty(name)) continue;
                if (!string.IsNullOrEmpty(status) && !status.Equals("Aktiv", StringComparison.OrdinalIgnoreCase)) continue;

                liste.Add(new MenueEintrag
                {
                    MenueId = id,
                    Programmname = name,
                    ParamVerzeichnis = paramPfad,
                    Basisverzeichnis = basis,
                    UnterordnerSchema = unter,
                    DateinameSchema = datei,
                    Zielblatt = string.IsNullOrEmpty(blatt) ? "Erfassung" : blatt,
                    Status = status
                });
            }

            return liste;
        }

        public ExcelSteuerungDaten LeseSteuerung(XLWorkbook paramWorkbook, XLWorkbook? datenWorkbook = null)
        {
            var steuerung = new ExcelSteuerungDaten();

            // 1. SYS_Param auslesen
            if (paramWorkbook.TryGetWorksheet("SYS_Param", out var paramSheet))
            {
                int letzteZeile = paramSheet.LastRowUsed()?.RowNumber() ?? 1;

                for (int r = 1; r <= letzteZeile; r++)
                {
                    string c1 = paramSheet.Cell(r, 1).GetString().Trim();
                    string c2 = paramSheet.Cell(r, 2).GetString().Trim();
                    string c3 = paramSheet.Cell(r, 3).GetString().Trim();

                    if (string.IsNullOrEmpty(c1) || string.IsNullOrEmpty(c2)) continue;
                    if (c1.Equals("Parameter", StringComparison.OrdinalIgnoreCase)) continue;
                    if (c1.Equals("Blatt", StringComparison.OrdinalIgnoreCase)) continue;

                    if (c1.Equals("Version_Excel", StringComparison.OrdinalIgnoreCase) ||
                        c1.Equals("Version_Programm", StringComparison.OrdinalIgnoreCase) ||
                        c1.Equals("Benutzer", StringComparison.OrdinalIgnoreCase) ||
                        c1.Equals("Letzter_Zugriff", StringComparison.OrdinalIgnoreCase) ||
                        c1.Equals("Sperre_Datei", StringComparison.OrdinalIgnoreCase))
                    {
                        steuerung.GlobalParameter[c1] = c2;
                    }
                    else
                    {
                        steuerung.BlattParameter[$"{c1}|{c2}"] = c3;
                    }
                }
            }

            // 2. SYS_Felder auslesen (inkl. Standardwert, Formel, Format)
            if (paramWorkbook.TryGetWorksheet("SYS_Felder", out var felderSheet))
            {
                int letzteZeile = felderSheet.LastRowUsed()?.RowNumber() ?? 1;
                for (int r = 2; r <= letzteZeile; r++)
                {
                    string blatt = felderSheet.Cell(r, 1).GetString().Trim();
                    string feldname = felderSheet.Cell(r, 2).GetString().Trim();
                    string typ = felderSheet.Cell(r, 3).GetString().Trim();
                    string bezeichnung = felderSheet.Cell(r, 4).GetString().Trim();
                    string standardwert = felderSheet.Cell(r, 5).GetString().Trim();
                    string formel = felderSheet.Cell(r, 6).GetString().Trim();
                    string format = felderSheet.Cell(r, 7).GetString().Trim();

                    if (string.IsNullOrEmpty(blatt) || string.IsNullOrEmpty(feldname) || blatt.StartsWith("xxx") || blatt.StartsWith("Info"))
                        continue;

                    steuerung.FeldDefinitionen.Add(new FeldDefinition
                    {
                        Blatt = blatt,
                        Feldname = feldname,
                        Typ = string.IsNullOrEmpty(typ) ? "Text" : typ,
                        Bezeichnung = bezeichnung,
                        Standardwert = standardwert,
                        Formel = formel,
                        Format = format
                    });
                }
            }

            // 3. SYS_Kombifelder auslesen
            if (paramWorkbook.TryGetWorksheet("SYS_Kombifelder", out var kombiSheet))
            {
                int letzteZeile = kombiSheet.LastRowUsed()?.RowNumber() ?? 1;
                for (int r = 2; r <= letzteZeile; r++)
                {
                    string blatt = kombiSheet.Cell(r, 1).GetString().Trim();
                    string feldname = kombiSheet.Cell(r, 2).GetString().Trim();
                    string wert = kombiSheet.Cell(r, 3).GetString().Trim();
                    string bezeichnung = kombiSheet.Cell(r, 4).GetString().Trim();

                    if (string.IsNullOrEmpty(blatt) || string.IsNullOrEmpty(feldname) || string.IsNullOrEmpty(wert))
                        continue;

                    steuerung.Kombifelder.Add(new KombiEintrag
                    {
                        Blatt = blatt,
                        Feldname = feldname,
                        Wert = wert,
                        Bezeichnung = bezeichnung
                    });
                }
            }

            // 4. Konstanten auslesen (zuerst aus SysParam, dann ggf. mit Monatsdatei überschreiben!)
            LeseKonstantenAusWorkbook(paramWorkbook, steuerung);
            if (datenWorkbook != null)
                LeseKonstantenAusWorkbook(datenWorkbook, steuerung);

            return steuerung;
        }

        private void LeseKonstantenAusWorkbook(XLWorkbook wb, ExcelSteuerungDaten steuerung)
        {
            if (!wb.TryGetWorksheet("Konstanten", out var kSheet)) return;
            int letzteZeile = kSheet.LastRowUsed()?.RowNumber() ?? 1;

            for (int r = 2; r <= letzteZeile; r++)
            {
                string name = kSheet.Cell(r, 1).GetString().Trim();
                if (string.IsNullOrEmpty(name)) continue;

                var zelle = kSheet.Cell(r, 2);
                if (zelle.DataType == XLDataType.Number)
                    steuerung.Konstanten[name] = zelle.GetDouble();
                else if (double.TryParse(zelle.GetString().Trim(), NumberStyles.Any, _atCulture, out double d))
                    steuerung.Konstanten[name] = d;
                else if (double.TryParse(zelle.GetString().Trim(), NumberStyles.Any, CultureInfo.InvariantCulture, out double dInv))
                    steuerung.Konstanten[name] = dInv;
            }
        }

        public List<string> GetSichtbareBlaetter(XLWorkbook workbook)
        {
            return workbook.Worksheets
                .Where(w => !w.Name.StartsWith("SYS_", StringComparison.OrdinalIgnoreCase) &&
                            !w.Name.Equals("Konstanten", StringComparison.OrdinalIgnoreCase))
                .Select(w => w.Name)
                .ToList();
        }

        public IXLWorksheet GetArbeitsblatt(IXLWorkbook workbook, string bevorzugterName = "Erfassung")
        {
            if (workbook.TryGetWorksheet(bevorzugterName, out var sheet))
                return sheet;

            return workbook.Worksheets.First(w => !w.Name.StartsWith("SYS_", StringComparison.OrdinalIgnoreCase));
        }

        public List<ZeilenInfo> LeseZeilenListe(IXLWorksheet sheet, ExcelSteuerungDaten steuerung, out int standardZeile)
        {
            var liste = new List<ZeilenInfo>();
            int ersterDs = steuerung.GetErsterDs(sheet.Name);
            int letzterDs = steuerung.GetLetzterDs(sheet.Name);
            int uebertragsDs = steuerung.GetUebertragsDs(sheet.Name);

            if (uebertragsDs > 0 && ersterDs <= uebertragsDs)
                ersterDs = uebertragsDs + 1;

            if (letzterDs <= 0)
                letzterDs = sheet.LastRowUsed()?.RowNumber() ?? ersterDs;

            string heuteText = DateTime.Now.ToString("dd.MM.yyyy");
            string heuteIso = DateTime.Now.ToString("yyyy-MM-dd");
            standardZeile = ersterDs;

            for (int row = ersterDs; row <= letzterDs; row++)
            {
                var zelle1 = sheet.Cell(row, 1);
                string datumText = zelle1.DataType == XLDataType.DateTime
                    ? zelle1.GetDateTime().ToString("dd.MM.yyyy")
                    : zelle1.GetString().Trim();

                if (string.IsNullOrEmpty(datumText) ||
                    datumText.Contains("1899") ||
                    datumText.StartsWith("Mittelwert", StringComparison.OrdinalIgnoreCase) ||
                    datumText.StartsWith("Summe", StringComparison.OrdinalIgnoreCase))
                {
                    continue;
                }

                string zeitText = sheet.Cell(row, 2).GetFormattedString().Trim();
                string anzeige = $"{datumText} {zeitText}".Trim();

                liste.Add(new ZeilenInfo { ZeilenNummer = row, AnzeigeText = anzeige });
                if (datumText.Contains(heuteText) || datumText.Contains(heuteIso))
                    standardZeile = row;
            }
            return liste;
        }
        public List<FeldItem> LeseZeilenFelder(IXLWorksheet sheet, int zeile, ExcelSteuerungDaten steuerung)
        {
            var felder = new List<FeldItem>();
            int kopfZeile = steuerung.GetUeberschriftDs(sheet.Name);
            int letzteSpalte = sheet.Row(kopfZeile).LastCellUsed()?.Address.ColumnNumber ?? 0;

            for (int col = 1; col <= letzteSpalte; col++)
            {
                string spaltenName = sheet.Cell(kopfZeile, col).GetString().Trim();
                if (string.IsNullOrEmpty(spaltenName)) continue;

                var def = steuerung.FeldDefinitionen.FirstOrDefault(f =>
                    f.Blatt.Equals(sheet.Name, StringComparison.OrdinalIgnoreCase) &&
                    f.Feldname.Equals(spaltenName, StringComparison.OrdinalIgnoreCase));

                string typ = def?.Typ ?? "Text";
                if (typ.Equals("Ausblenden", StringComparison.OrdinalIgnoreCase)) continue;

                var zelle = sheet.Cell(zeile, col);
                bool hatProgFormel = !string.IsNullOrWhiteSpace(def?.Formel);
                bool istDatum = spaltenName.Equals("Datum", StringComparison.OrdinalIgnoreCase) ||
                                typ.StartsWith("Datum", StringComparison.OrdinalIgnoreCase);
                bool istZeit = spaltenName.Equals("Zeit", StringComparison.OrdinalIgnoreCase) ||
                               typ.StartsWith("Zeit", StringComparison.OrdinalIgnoreCase);

                bool istFormel = hatProgFormel ||
                                 zelle.HasFormula ||
                                 typ.StartsWith("Formel", StringComparison.OrdinalIgnoreCase) ||
                                 istDatum;

                if (def == null && !istDatum && !istZeit && zelle.DataType == XLDataType.Number)
                    typ = "Zahl";

                if (istZeit && !istFormel)
                    typ = "ZeitAusw";

                string format = def?.Format ?? "";
                bool istProzent = format.Contains("%") || zelle.Style.NumberFormat.Format.Contains("%");
                string wert;

                if (istDatum)
                {
                    wert = zelle.DataType == XLDataType.DateTime
                        ? zelle.GetDateTime().ToString("dd.MM.yyyy")
                        : zelle.GetFormattedString();
                }
                else if (istZeit)
                {
                    if (zelle.IsEmpty())
                        wert = DateTime.Now.ToString("HH:mm");
                    else if (zelle.DataType == XLDataType.DateTime)
                        wert = zelle.GetDateTime().ToString("HH:mm");
                    else if (zelle.DataType == XLDataType.TimeSpan)
                        wert = zelle.GetTimeSpan().ToString(@"hh\:mm");
                    else
                    {
                        string rohZeit = zelle.GetFormattedString().Trim();
                        wert = TimeSpan.TryParse(rohZeit, out var ts) ? ts.ToString(@"hh\:mm") : rohZeit;
                    }
                }
                else if (istFormel)
                {
                    wert = zelle.GetFormattedString();
                }
                else if (istProzent && zelle.DataType == XLDataType.Number)
                {
                    wert = Math.Round(zelle.GetDouble() * 100, 1).ToString(_atCulture);
                }
                else if (zelle.DataType == XLDataType.Number)
                {
                    //wert = zelle.GetDouble().ToString(_atCulture);
                    wert = string.IsNullOrWhiteSpace(format)
                        ? zelle.GetDouble().ToString(_atCulture)
                        : FormatiereZahl(zelle.GetDouble(), format);
                }
                else
                {
                    wert = zelle.GetString();
                }

                if (string.IsNullOrEmpty(wert) && !string.IsNullOrEmpty(def?.Standardwert))
                    wert = def.Standardwert;

                var kombis = steuerung.Kombifelder
                    .Where(k => k.Blatt.Equals(sheet.Name, StringComparison.OrdinalIgnoreCase) &&
                                k.Feldname.Equals(spaltenName, StringComparison.OrdinalIgnoreCase))
                    .ToList();

                if (kombis.Count > 0) typ = "Kombifeld";

                felder.Add(new FeldItem
                {
                    SpaltenNummer = col,
                    SpaltenName = spaltenName,
                    AnzeigeLabel = string.IsNullOrWhiteSpace(def?.Bezeichnung) ? spaltenName : def.Bezeichnung,
                    Wert = wert,
                    Typ = typ,
                    Formel = def?.Formel ?? "",
                    Format = format,
                    IstFormel = istFormel,
                    IstProzent = istProzent,
                    KombiOptionen = kombis
                });
            }

            BerechneFormeln(sheet.Workbook, sheet.Name, zeile, felder, steuerung);
            return felder;
        }

        public void BerechneFormeln(IXLWorkbook workbook, string blattName, int zeile, List<FeldItem> felder, ExcelSteuerungDaten steuerung)
        {
            var sheet = GetArbeitsblatt(workbook, blattName);
            int kopfZeile = steuerung.GetUeberschriftDs(sheet.Name);
            int vortagZeile = zeile - 1;

            var werteMap = new Dictionary<string, double>(StringComparer.OrdinalIgnoreCase);
            foreach (var f in felder)
            {
                if (!string.IsNullOrWhiteSpace(f.Formel)) continue;
                werteMap[f.SpaltenName] = ParseZahl(f.Wert);
            }


            //var vortagMap = new Dictionary<string, double>(StringComparer.OrdinalIgnoreCase);
            //if (vortagZeile >= 1)
            //{
            //    int letzteSpalte = sheet.Row(kopfZeile).LastCellUsed()?.Address.ColumnNumber ?? 0;
            //    for (int col = 1; col <= letzteSpalte; col++)
            //    {
            //        string name = sheet.Cell(kopfZeile, col).GetString().Trim();
            //        if (string.IsNullOrEmpty(name)) continue;
            //        var z = sheet.Cell(vortagZeile, col);
            //        vortagMap[name] = z.DataType == XLDataType.Number ? z.GetDouble() : ParseZahl(z.GetFormattedString());
            //    }
            //}

            // 2. Vortagswerte aus Zeile - 1 lesen (auch wenn in Zeile 2 eine Formel/CachedValue steht!)
            var vortagMap = new Dictionary<string, double>(StringComparer.OrdinalIgnoreCase);
            if (vortagZeile >= 1)
            {
                int letzteSpalte = sheet.Row(kopfZeile).LastCellUsed()?.Address.ColumnNumber ?? 0;
                for (int col = 1; col <= letzteSpalte; col++)
                {
                    string name = sheet.Cell(kopfZeile, col).GetString().Trim();
                    if (string.IsNullOrEmpty(name)) continue;

                    var z = sheet.Cell(vortagZeile, col);
                    double wert = 0;
                    if (z.DataType == XLDataType.Number)
                        wert = z.GetDouble();
                    else if (z.HasFormula && z.CachedValue.IsNumber)
                        wert = z.CachedValue.GetNumber();
                    else
                        wert = ParseZahl(z.GetFormattedString());

                    vortagMap[name] = wert;
                }
            }



            for (int pass = 0; pass < 4; pass++)
            {
                foreach (var f in felder.Where(x => !string.IsNullOrWhiteSpace(x.Formel)))
                {
                    string expr = f.Formel.Trim();
                    if (expr.StartsWith("=")) expr = expr.Substring(1).Trim();

                    if (expr.Contains("!") && !expr.Contains("+") && !expr.Contains("-") && !expr.Contains("*") && !expr.Contains("/"))
                    {
                        var teile = expr.Split('!');
                        if (teile.Length == 2 && workbook.TryGetWorksheet(teile[0].Trim(), out var refSheet))
                        {
                            string refFeld = teile[1].Trim();
                            int refKopf = steuerung.GetUeberschriftDs(refSheet.Name);
                            int refSpalte = FindeSpalteByName(refSheet, refKopf, refFeld);
                            int refZeile = FindePassendeZeile(refSheet, sheet, zeile, steuerung);

                            if (refSpalte > 0 && refZeile > 0)
                            {
                                var refZelle = refSheet.Cell(refZeile, refSpalte);
                                if (refZelle.DataType == XLDataType.DateTime)
                                {
                                    f.Wert = refZelle.GetDateTime().ToString("dd.MM.yyyy");
                                    continue;
                                }
                                double val = refZelle.DataType == XLDataType.Number ? refZelle.GetDouble() : ParseZahl(refZelle.GetFormattedString());
                                werteMap[f.SpaltenName] = val;
                                f.Wert = FormatiereZahl(val, f.Format);
                            }
                        }
                        continue;
                    }

                    //expr = Regex.Replace(expr, @"VortagDiff\(([^)]+)\)", m =>
                    //{
                    //    string target = m.Groups[1].Value.Trim();
                    //    double aktuell = werteMap.TryGetValue(target, out var a) ? a : 0;
                    //    double vortag = vortagMap.TryGetValue(target, out var v) ? v : 0;
                    //    double diff = (aktuell > 0 && aktuell > vortag) ? Math.Round(aktuell - vortag, 4) : 0;
                    //    return diff.ToString(CultureInfo.InvariantCulture);
                    //}, RegexOptions.IgnoreCase);

                    //expr = Regex.Replace(expr, @"VortagDiff\(([^)]+)\)", m =>
                    //{
                    //    string target = m.Groups[1].Value.Trim();
                    //    double aktuell = werteMap.TryGetValue(target, out var a) ? a : 0;
                    //    double vortag = vortagMap.TryGetValue(target, out var v) ? v : 0;
                    //    double diff = (aktuell > 0 && vortag > 0 && aktuell > vortag) ? Math.Round(aktuell - vortag, 4) : 0;
                    //    return diff.ToString(CultureInfo.InvariantCulture);
                    //}, RegexOptions.IgnoreCase);

                    // B) VortagDiff(Feldname) ersetzen
                    bool vortagWarLeer = false;
                    expr = Regex.Replace(expr, @"VortagDiff\(([^)]+)\)", m =>
                    {
                        string target = m.Groups[1].Value.Trim();
                        double aktuell = werteMap.TryGetValue(target, out var a) ? a : 0;
                        double vortag = vortagMap.TryGetValue(target, out var v) ? v : 0;

                        if (aktuell > 0 && vortag <= 0)
                        {
                            vortagWarLeer = true;
                            return "0";
                        }

                        double diff = (aktuell > 0 && vortag > 0 && aktuell > vortag)
                            ? Math.Round(aktuell - vortag, 4)
                            : 0;
                        return diff.ToString(CultureInfo.InvariantCulture);
                    }, RegexOptions.IgnoreCase);

                    // Wenn der gesamte Ausdruck nur VortagDiff(...) war und der Vortag leer ist -> direkt "Vortag leer" anzeigen!
                    if (vortagWarLeer && f.Formel.Trim().TrimStart('=').Trim().StartsWith("VortagDiff(", StringComparison.OrdinalIgnoreCase))
                    {
                        werteMap[f.SpaltenName] = 0;
                        f.Wert = "Vortag leer";
                        continue;
                    }



                    expr = Regex.Replace(expr, @"(\d+),(\d+)", "$1.$2");

                    foreach (var k in steuerung.Konstanten.OrderByDescending(x => x.Key.Length))
                    {
                        expr = Regex.Replace(expr, $@"\b{Regex.Escape(k.Key)}\b",
                            k.Value.ToString(CultureInfo.InvariantCulture), RegexOptions.IgnoreCase);
                    }

                    foreach (var w in werteMap.OrderByDescending(x => x.Key.Length))
                    {
                        expr = Regex.Replace(expr, $@"\b{Regex.Escape(w.Key)}\b",
                            w.Value.ToString(CultureInfo.InvariantCulture), RegexOptions.IgnoreCase);
                    }

                    try
                    {
                        var dt = new DataTable();
                        var resObj = dt.Compute(expr, "");
                        double ergebnis = Convert.ToDouble(resObj, CultureInfo.InvariantCulture);
                        if (double.IsNaN(ergebnis) || double.IsInfinity(ergebnis)) ergebnis = 0;

                        werteMap[f.SpaltenName] = ergebnis;
                        f.Wert = FormatiereZahl(ergebnis, f.Format);
                    }
                    catch
                    {
                    }
                }
            }
        }

        private int FindeSpalteByName(IXLWorksheet sheet, int kopfZeile, string feldName)
        {
            int letzteSpalte = sheet.Row(kopfZeile).LastCellUsed()?.Address.ColumnNumber ?? 0;
            for (int c = 1; c <= letzteSpalte; c++)
            {
                if (sheet.Cell(kopfZeile, c).GetString().Trim().Equals(feldName, StringComparison.OrdinalIgnoreCase))
                    return c;
            }
            return 0;
        }

        private int FindePassendeZeile(IXLWorksheet zielSheet, IXLWorksheet quellSheet, int quellZeile, ExcelSteuerungDaten steuerung)
        {
            var qZelle = quellSheet.Cell(quellZeile, 1);
            string qDatum = qZelle.DataType == XLDataType.DateTime
            ? qZelle.GetDateTime().ToString("dd.MM.yyyy")
            : qZelle.GetFormattedString().Trim();
            int start = steuerung.GetErsterDs(zielSheet.Name);
            int ende = steuerung.GetLetzterDs(zielSheet.Name);
            if (ende <= 0) ende = zielSheet.LastRowUsed()?.RowNumber() ?? start;
            for (int r = start; r <= ende; r++)
            {
                var zZelle = zielSheet.Cell(r, 1);
                string zDatum = zZelle.DataType == XLDataType.DateTime
                ? zZelle.GetDateTime().ToString("dd.MM.yyyy")
                : zZelle.GetFormattedString().Trim();
                if (!string.IsNullOrEmpty(qDatum) && zDatum == qDatum)
                    return r;
            }
            return quellZeile;
        }
        private double ParseZahl(string? text)
        {
            if (string.IsNullOrWhiteSpace(text)) return 0;
            string bereinigt = text.Replace("%", "").Replace("€", "").Trim();
            if (double.TryParse(bereinigt, NumberStyles.Any, _atCulture, out double d)) return d;
            if (double.TryParse(bereinigt, NumberStyles.Any, CultureInfo.InvariantCulture, out double dInv)) return dInv;
            return 0;
        }
        //private string FormatiereZahl(double wert, string format)
        //{
        //    int dezimalstellen = 2;
        //    if (!string.IsNullOrWhiteSpace(format))
        //    {
        //        int kommaIdx = format.IndexOf(',');
        //        if (kommaIdx >= 0)
        //            dezimalstellen = format.Substring(kommaIdx + 1).Count(c => c == '0' || c == '#');
        //        else if (format.Contains("0"))
        //            dezimalstellen = 0;
        //    }
        //    return Math.Round(wert, dezimalstellen).ToString($"F{dezimalstellen}", _atCulture);
        //}

        private string FormatiereZahl(double wert, string format)
        {
            int dezimalstellen = 2;
            if (!string.IsNullOrWhiteSpace(format))
            {
                int kommaIdx = format.IndexOf(',');
                if (kommaIdx >= 0)
                    dezimalstellen = format.Substring(kommaIdx + 1).Count(c => c == '0' || c == '#');
                else if (format.Contains("0"))
                    dezimalstellen = 0;
            }
            return Math.Round(wert, dezimalstellen).ToString($"N{dezimalstellen}", _atCulture);
        }


        public byte[] SchreibeZeile(byte[] originalBytes, string blattName, int zeile, List<FeldItem> felder, ExcelSteuerungDaten steuerung)


        {
            using var ms = new MemoryStream(originalBytes);
            using var workbook = new XLWorkbook(ms);
            var sheet = GetArbeitsblatt(workbook, blattName);
            int ersterDs = steuerung.GetErsterDs(sheet.Name);
            BerechneFormeln(workbook, sheet.Name, zeile, felder, steuerung);
            foreach (var feld in felder)
            {
                var zelle = sheet.Cell(zeile, feld.SpaltenNummer);
                if (zeile != ersterDs)
                    zelle.Style = sheet.Cell(ersterDs, feld.SpaltenNummer).Style;
                if (!string.IsNullOrWhiteSpace(feld.Formel))
                {
                    if (DateTime.TryParseExact(feld.Wert, "dd.MM.yyyy", _atCulture, DateTimeStyles.None, out var fDt))
                        zelle.Value = fDt.Date;
                    else
                        zelle.Value = ParseZahl(feld.Wert);
                    continue;
                }
                if (feld.IstFormel || zelle.HasFormula)
                    continue;
                string eingabe = feld.Wert?.Trim() ?? "";
                if (string.IsNullOrEmpty(eingabe))
                {
                    zelle.Clear(XLClearOptions.Contents);
                    continue;
                }
                if (feld.Typ.Equals("ZeitAusw", StringComparison.OrdinalIgnoreCase) && TimeSpan.TryParse(eingabe, out var ts))
                    zelle.Value = ts;
                else if (feld.IstProzent)
                {
                    string ohneProzent = eingabe.Replace("%", "").Trim();
                    if (double.TryParse(ohneProzent, NumberStyles.Any, _atCulture, out double pct))
                        zelle.Value = pct > 1 ? pct / 100.0 : pct;
                    else
                        zelle.Value = eingabe;
                }
                else if (double.TryParse(eingabe, NumberStyles.Any, _atCulture, out double zahl))
                    zelle.Value = zahl;
                else
                    zelle.Value = eingabe;
            }
            using var outStream = new MemoryStream();
            workbook.SaveAs(outStream);
            return outStream.ToArray();
        }
    }
}
