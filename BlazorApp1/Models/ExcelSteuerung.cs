namespace BlazorApp1.Models
{
    public class KombiEintrag
    {
        public string Blatt { get; set; } = "";
        public string Feldname { get; set; } = "";
        public string Wert { get; set; } = "";
        public string Bezeichnung { get; set; } = "";
        public string AnzeigeText => string.IsNullOrWhiteSpace(Bezeichnung)
            ? Wert
            : $"{Wert} – {Bezeichnung}";
    }

    public class FeldDefinition
    {
        public string Blatt { get; set; } = "";
        public string Feldname { get; set; } = "";
        public string Typ { get; set; } = "Text";
        public string Bezeichnung { get; set; } = "";
        public string Standardwert { get; set; } = "";
        public string Formel { get; set; } = "";
        public string Format { get; set; } = "";
    }

    public class FeldItem
    {
        public int SpaltenNummer { get; set; }
        public string SpaltenName { get; set; } = "";
        public string AnzeigeLabel { get; set; } = "";
        public string Wert { get; set; } = "";
        public string Typ { get; set; } = "Text";
        public string Formel { get; set; } = "";
        public string Format { get; set; } = "";
        public bool IstFormel { get; set; } = false;
        public bool IstProzent { get; set; } = false;
        public List<KombiEintrag> KombiOptionen { get; set; } = new();
    }

    public class ZeilenInfo
    {
        public int ZeilenNummer { get; set; }
        public string AnzeigeText { get; set; } = "";
    }

    public class ExcelSteuerungDaten
    {
        public Dictionary<string, string> GlobalParameter { get; set; } = new(StringComparer.OrdinalIgnoreCase);
        public Dictionary<string, string> BlattParameter { get; set; } = new(StringComparer.OrdinalIgnoreCase);
        public Dictionary<string, double> Konstanten { get; set; } = new(StringComparer.OrdinalIgnoreCase);
        public List<KombiEintrag> Kombifelder { get; set; } = new();
        public List<FeldDefinition> FeldDefinitionen { get; set; } = new();

        public int GetUeberschriftDs(string blatt) =>
            BlattParameter.TryGetValue($"{blatt.Trim()}|Überschrift_Ds", out var v) && int.TryParse(v.Trim(), out int z) ? z : 1;

        public int GetUebertragsDs(string blatt)
        {
            string key = $"{blatt.Trim()}|Übertrags_Ds";
            if (!BlattParameter.TryGetValue(key, out var v) || string.IsNullOrWhiteSpace(v))
                return -1;
            return int.TryParse(v.Trim(), out int z) ? z : -1;
        }

        public int GetErsterDs(string blatt)
        {
            string key = $"{blatt.Trim()}|Erster_Ds";
            if (BlattParameter.TryGetValue(key, out var v) && int.TryParse(v.Trim(), out int z) && z > 0)
                return z;
            return 2;
        }

        public int GetLetzterDs(string blatt) =>
            BlattParameter.TryGetValue($"{blatt.Trim()}|Letzter_Ds", out var v) && int.TryParse(v.Trim(), out int z) ? z : 0;

        public int GetSummenzeile(string blatt) =>
            BlattParameter.TryGetValue($"{blatt.Trim()}|Summenzeile", out var v) && int.TryParse(v.Trim(), out int z) ? z : 0;
    }

    public class MenueEintrag
    {
        public string MenueId { get; set; } = "";
        public string Programmname { get; set; } = "";
        public string ParamVerzeichnis { get; set; } = "";
        public string Basisverzeichnis { get; set; } = "";
        public string UnterordnerSchema { get; set; } = "";
        public string DateinameSchema { get; set; } = "";
        public string Zielblatt { get; set; } = "Erfassung";
        public string Status { get; set; } = "Aktiv";

        public string AnzeigeText => $"{MenueId} – {Programmname}";
        public bool IstFreieAuswahl =>
            UnterordnerSchema.Contains("Auswahl", StringComparison.OrdinalIgnoreCase) ||
            DateinameSchema.Contains("Auswahl", StringComparison.OrdinalIgnoreCase);
    }

    public class DriveEintrag
    {
        public string Id { get; set; } = "";
        public string Name { get; set; } = "";
        public bool IstOrdner { get; set; } = false;
    }
}
