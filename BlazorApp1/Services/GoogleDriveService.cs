using System.Net.Http.Headers;
using System.Text.Json;
using BlazorApp1.Models;

namespace BlazorApp1.Services
{
    public class GoogleDriveService
    {
        private readonly HttpClient _http;
        private const string ClientNummer = "532480087224-7cv3n70c8jechg9gnn57asvc0hesdvm9";

        public GoogleDriveService(HttpClient http)
        {
            _http = http;
        }

        public string GeneriereGoogleAuthUrl()
        {
            string volleClientId = ClientNummer + ".apps.googleusercontent.com";
            string authBasis = "https:" + "//accounts." + "google.com" + "/o/oauth2/v2/auth";
            string zielSeite = "https:" + "//hkm-53." + "github.io" + "/BlazorApp1/";
            string bereich = "https:" + "//www." + "googleapis.com" + "/auth/drive";

            return authBasis +
                   "?client_id=" + Uri.EscapeDataString(volleClientId) +
                   "&redirect_uri=" + Uri.EscapeDataString(zielSeite) +
                   "&response_type=token" +
                   "&scope=" + Uri.EscapeDataString(bereich);
        }

        private string ApiHost => "https:" + "//www." + "googleapis.com";

        public string BereinigePfad(string windowsPfad)
        {
            string p = (windowsPfad ?? "").Replace("\\", "/").Trim();
            int idx = p.IndexOf("Meine Ablage/", StringComparison.OrdinalIgnoreCase);
            if (idx >= 0)
                p = p.Substring(idx + "Meine Ablage/".Length);
            return p.Trim('/');
        }

        public async Task<(string? OrdnerId, string? Fehler)> FindeOrdnerIdByPfadAsync(string token, string pfad)
        {
            string bereinigt = BereinigePfad(pfad);
            if (string.IsNullOrEmpty(bereinigt))
                return ("root", null);

            string[] teile = bereinigt.Split('/', StringSplitOptions.RemoveEmptyEntries);
            string aktuelleParentId = "root";

            foreach (string ordnerName in teile)
            {
                string safeName = ordnerName.Replace("'", "\\'");
                string q = $"name = '{safeName}' and '{aktuelleParentId}' in parents and mimeType = 'application/vnd.google-apps.folder' and trashed = false";
                string url = ApiHost + "/drive/v3/files" + $"?q={Uri.EscapeDataString(q)}&fields=files(id,name)";

                var req = new HttpRequestMessage(HttpMethod.Get, url);
                req.Headers.Authorization = new AuthenticationHeaderValue("Bearer", token);
                var res = await _http.SendAsync(req);
                string json = await res.Content.ReadAsStringAsync();

                if (!res.IsSuccessStatusCode)
                    return (null, $"Ordnersuche '{ordnerName}' fehlgeschlagen ({res.StatusCode}): {json}");

                using var doc = JsonDocument.Parse(json);
                var files = doc.RootElement.GetProperty("files");
                if (files.GetArrayLength() == 0)
                    return (null, $"Ordner '{ordnerName}' im Pfad '{bereinigt}' wurde nicht gefunden.");

                aktuelleParentId = files.EnumerateArray().First().GetProperty("id").GetString() ?? "root";
            }

            return (aktuelleParentId, null);
        }

        public async Task<(string? DateiId, string DateiName, byte[]? Bytes, string? Fehler)> LadeDateiInOrdnerAsync(string token, string ordnerPfad, string exakterDateiname)
        {
            try
            {
                var ordnerRes = await FindeOrdnerIdByPfadAsync(token, ordnerPfad);
                if (ordnerRes.OrdnerId == null)
                    return (null, exakterDateiname, null, ordnerRes.Fehler);

                string safeFile = exakterDateiname.Replace("'", "\\'");
                string q = $"name = '{safeFile}' and '{ordnerRes.OrdnerId}' in parents and trashed = false";
                string suchUrl = ApiHost + "/drive/v3/files" + $"?q={Uri.EscapeDataString(q)}&fields=files(id,name)";

                var suchReq = new HttpRequestMessage(HttpMethod.Get, suchUrl);
                suchReq.Headers.Authorization = new AuthenticationHeaderValue("Bearer", token);
                var suchRes = await _http.SendAsync(suchReq);
                string json = await suchRes.Content.ReadAsStringAsync();

                if (!suchRes.IsSuccessStatusCode)
                    return (null, exakterDateiname, null, $"Dateisuche fehlgeschlagen ({suchRes.StatusCode})");

                using var doc = JsonDocument.Parse(json);
                var files = doc.RootElement.GetProperty("files");
                if (files.GetArrayLength() == 0)
                    return (null, exakterDateiname, null, $"Datei '{exakterDateiname}' wurde in '{BereinigePfad(ordnerPfad)}' nicht gefunden.");

                //string? fileId = files[0].GetProperty("id").GetString();
                //string fileName = files.GetProperty("name").GetString() ?? exakterDateiname;
                var ersterTreffer = files.EnumerateArray().First();
                string? fileId = ersterTreffer.GetProperty("id").GetString();
                string fileName = ersterTreffer.GetProperty("name").GetString() ?? exakterDateiname;

                return await LadeDateiByIdAsync(token, fileId!, fileName);
            }
            catch (Exception ex)
            {
                return (null, exakterDateiname, null, ex.Message);
            }
        }

        public async Task<(string? DateiId, string DateiName, byte[]? Bytes, string? Fehler)> LadeDateiByIdAsync(string token, string fileId, string fileName)
        {
            try
            {
                string dlUrl = ApiHost + "/drive/v3/files/" + $"{fileId}?alt=media";
                var dlReq = new HttpRequestMessage(HttpMethod.Get, dlUrl);
                dlReq.Headers.Authorization = new AuthenticationHeaderValue("Bearer", token);
                var dlRes = await _http.SendAsync(dlReq);

                if (!dlRes.IsSuccessStatusCode)
                    return (fileId, fileName, null, $"Download-Fehler: {dlRes.StatusCode}");

                byte[] bytes = await dlRes.Content.ReadAsByteArrayAsync();
                return (fileId, fileName, bytes, null);
            }
            catch (Exception ex)
            {
                return (fileId, fileName, null, ex.Message);
            }
        }

        public async Task<(List<DriveEintrag> Eintraege, string? Fehler)> ListeOrdnerInhaltAsync(string token, string ordnerId)
        {
            var ergebnis = new List<DriveEintrag>();
            try
            {
                string q = $"'{ordnerId}' in parents and trashed = false and (mimeType = 'application/vnd.google-apps.folder' or name contains '.xlsx')";
                string url = ApiHost + "/drive/v3/files" + $"?q={Uri.EscapeDataString(q)}&orderBy=folder,name&fields=files(id,name,mimeType)";

                var req = new HttpRequestMessage(HttpMethod.Get, url);
                req.Headers.Authorization = new AuthenticationHeaderValue("Bearer", token);
                var res = await _http.SendAsync(req);
                string json = await res.Content.ReadAsStringAsync();

                if (!res.IsSuccessStatusCode)
                    return (ergebnis, $"Ordnerinhalt konnte nicht geladen werden ({res.StatusCode})");

                using var doc = JsonDocument.Parse(json);
                foreach (var item in doc.RootElement.GetProperty("files").EnumerateArray())
                {
                    string mime = item.GetProperty("mimeType").GetString() ?? "";
                    ergebnis.Add(new DriveEintrag
                    {
                        Id = item.GetProperty("id").GetString() ?? "",
                        Name = item.GetProperty("name").GetString() ?? "",
                        IstOrdner = mime == "application/vnd.google-apps.folder"
                    });
                }

                return (ergebnis, null);
            }
            catch (Exception ex)
            {
                return (ergebnis, ex.Message);
            }
        }

        public async Task<(bool Erfolg, string? Fehler)> UeberschreibeDateiAsync(string token, string fileId, byte[] daten)
        {
            try
            {
                string uploadUrl = ApiHost + "/upload/drive/v3/files/" + $"{fileId}?uploadType=media";
                var upReq = new HttpRequestMessage(HttpMethod.Patch, uploadUrl);
                upReq.Headers.Authorization = new AuthenticationHeaderValue("Bearer", token);
                upReq.Content = new ByteArrayContent(daten);
                upReq.Content.Headers.ContentType = new MediaTypeHeaderValue("application/vnd.openxmlformats-officedocument.spreadsheetml.sheet");

                var upRes = await _http.SendAsync(upReq);
                return upRes.IsSuccessStatusCode
                    ? (true, null)
                    : (false, $"Upload-Fehler ({upRes.StatusCode})");
            }
            catch (Exception ex)
            {
                return (false, ex.Message);
            }
        }
    }
}
