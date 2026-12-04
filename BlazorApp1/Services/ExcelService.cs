using System.Globalization;
using BlazorApp1.Models;
using ClosedXML.Excel;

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


        public ExcelSteuerungDaten LeseSteuerung(XLWorkbook workbook)
        {
            var steuerung = new ExcelSteuerungDaten();

            // 1. SYS_Param auslesen (globale & blattbezogene Parameter)
            if (workbook.TryGetWorksheet("SYS_Param", out var paramSheet))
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

                    // Globaler Parameter (Spalte A = Name, Spalte B = Wert, Spalte C = Bemerkung)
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
                        // Blatt-Parameter (Spalte A = Blatt, Spalte B = Parameter, Spalte C = Wert)
                        steuerung.BlattParameter[$"{c1}|{c2}"] = c3;
                    }
                }
            }



            // 2. SYS_Felder auslesen
            if (workbook.TryGetWorksheet("SYS_Felder", out var felderSheet))
            {
                int letzteZeile = felderSheet.LastRowUsed()?.RowNumber() ?? 1;
                for (int r = 2; r <= letzteZeile; r++)
                {
                    string blatt = felderSheet.Cell(r, 1).GetString().Trim();
                    string feldname = felderSheet.Cell(r, 2).GetString().Trim();
                    string typ = felderSheet.Cell(r, 3).GetString().Trim();
                    string bezeichnung = felderSheet.Cell(r, 4).GetString().Trim();

                    if (string.IsNullOrEmpty(blatt) || string.IsNullOrEmpty(feldname) || blatt.StartsWith("xxx") || blatt.StartsWith("Info"))
                        continue;

                    steuerung.FeldDefinitionen.Add(new FeldDefinition
                    {
                        Blatt = blatt,
                        Feldname = feldname,
                        Typ = string.IsNullOrEmpty(typ) ? "Text" : typ,
                        Bezeichnung = bezeichnung
                    });
                }
            }

            // 3. SYS_Kombifelder auslesen
            if (workbook.TryGetWorksheet("SYS_Kombifelder", out var kombiSheet))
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

            return steuerung;
        }

        public IXLWorksheet GetArbeitsblatt(XLWorkbook workbook, string bevorzugterName = "Erfassung")
        {
            if (workbook.TryGetWorksheet(bevorzugterName, out var sheet))
                return sheet;

            return workbook.Worksheets.First(w => !w.Name.StartsWith("SYS_", StringComparison.OrdinalIgnoreCase));
        }

        public List<string> GetSichtbareBlaetter(XLWorkbook workbook)
        {
            return workbook.Worksheets
                .Where(w => !w.Name.StartsWith("SYS_", StringComparison.OrdinalIgnoreCase))
                .Select(w => w.Name)
                .ToList();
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

                // Leere Zeilen, Dummy-Daten (1899) oder Summen-/Mittelwertzeilen überspringen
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
                bool istDatum = spaltenName.Equals("Datum", StringComparison.OrdinalIgnoreCase) ||
                                typ.StartsWith("Datum", StringComparison.OrdinalIgnoreCase);
                bool istZeit = spaltenName.Equals("Zeit", StringComparison.OrdinalIgnoreCase) ||
                               typ.StartsWith("Zeit", StringComparison.OrdinalIgnoreCase);

                bool istFormel = zelle.HasFormula ||
                                 typ.StartsWith("Formel", StringComparison.OrdinalIgnoreCase) ||
                                 istDatum; // Datum darf nicht verändert werden!

                if (def == null && !istDatum && !istZeit && zelle.DataType == XLDataType.Number)
                    typ = "Zahl";

                if (istZeit && !istFormel)
                    typ = "ZeitAusw";

                bool istProzent = zelle.Style.NumberFormat.Format.Contains("%");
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
                    {
                        wert = DateTime.Now.ToString("HH:mm");
                    }
                    else if (zelle.DataType == XLDataType.DateTime)
                    {
                        wert = zelle.GetDateTime().ToString("HH:mm");
                    }
                    else if (zelle.DataType == XLDataType.TimeSpan)
                    {
                        wert = zelle.GetTimeSpan().ToString(@"hh\:mm");
                    }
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
                    wert = zelle.GetDouble().ToString(_atCulture);
                }
                else
                {
                    wert = zelle.GetString();
                }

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
                    IstFormel = istFormel,
                    IstProzent = istProzent,
                    KombiOptionen = kombis
                });
            }

            return felder;
        }


        public byte[] SchreibeZeile(byte[] originalBytes, string blattName, int zeile, List<FeldItem> felder, ExcelSteuerungDaten steuerung)
        {
            using var ms = new MemoryStream(originalBytes);
            using var workbook = new XLWorkbook(ms);
            var sheet = GetArbeitsblatt(workbook, blattName);
            int ersterDs = steuerung.GetErsterDs(sheet.Name);

            foreach (var feld in felder)
            {
                var zelle = sheet.Cell(zeile, feld.SpaltenNummer);

                // Formatierung aus der ersten Datenzeile (Erster_Ds) übernehmen
                if (zeile != ersterDs)
                {
                    zelle.Style = sheet.Cell(ersterDs, feld.SpaltenNummer).Style;
                }
                // Formelzellen niemals überschreiben!
                if (feld.IstFormel || zelle.HasFormula)
                {
                    continue;
                }

                string eingabe = feld.Wert?.Trim() ?? "";
                if (string.IsNullOrEmpty(eingabe))
                {
                    zelle.Clear(XLClearOptions.Contents);
                    continue;
                }

                if (feld.Typ.Equals("DatumAusw", StringComparison.OrdinalIgnoreCase) && DateTime.TryParse(eingabe, out var dt))
                {
                    zelle.Value = dt.Date;
                }
                else if (feld.Typ.Equals("ZeitAusw", StringComparison.OrdinalIgnoreCase) && TimeSpan.TryParse(eingabe, out var ts))
                {
                    zelle.Value = ts;
                }
                else if (feld.IstProzent)
                {
                    string ohneProzent = eingabe.Replace("%", "").Trim();
                    if (double.TryParse(ohneProzent, NumberStyles.Any, _atCulture, out double pct))
                        zelle.Value = pct > 1 ? pct / 100.0 : pct;
                    else
                        zelle.Value = eingabe;
                }
                else if (double.TryParse(eingabe, NumberStyles.Any, _atCulture, out double zahl))
                {
                    zelle.Value = zahl;
                }
                else
                {
                    zelle.Value = eingabe;
                }
            }

            using var outStream = new MemoryStream();
            workbook.SaveAs(outStream);
            return outStream.ToArray();
        }
    }
}
