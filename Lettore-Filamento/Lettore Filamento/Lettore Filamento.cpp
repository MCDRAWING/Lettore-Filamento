#define NOMINMAX
#define WM_APP_ANALYSIS_DONE (WM_APP + 1)
#define WM_APP_PROGRESS (WM_APP + 2)

constexpr auto APP_NAME = L"Filament Reader";
constexpr auto APP_VERSION_STR = L"v1.0.0-beta";

#include "resource.h"

#include <windows.h>
#include <shellapi.h>
#include <commctrl.h>

#include <filesystem>
#include <fstream>
#include <regex>
#include <string>
#include <vector>
#include <optional>
#include <sstream>
#include <iomanip>
#include <algorithm>
#include <chrono>
#include <ctime>
#include <unordered_map>
#include <map>
#include <cctype>

#include <xlsxwriter.h>
#include <thread>
#include <atomic>
#include <cwctype>
#include <shobjidl.h>

#pragma comment(lib, "Ole32.lib")
#pragma warning(push)
#pragma warning(disable: 26433) // "function can be static" (Code Analysis)

namespace fs = std::filesystem;

// ============================================================
// GUI GLOBALS
// ============================================================
static HINSTANCE g_hInst = nullptr;

static std::atomic<bool> g_isRunning{ false };
static HWND g_hMainWnd = nullptr; // per PostMessage verso la finestra

static HWND g_hEdit = nullptr;
static HWND g_hBtnClose = nullptr;

static HWND g_hBtnBrowse = nullptr;
static HWND g_hBtnRun = nullptr;
static HWND g_hBtnOpenReport = nullptr;

static HWND g_hChkOnlyNew = nullptr;
static HWND g_hChkMonthly = nullptr;

static HWND g_hLblFolder = nullptr;
static HWND g_hLblStatus = nullptr; // per "Stato: ..."

static HWND g_hProgress = nullptr;
static HWND g_hLblProgress = nullptr;

static void save_settings();
static void load_settings();
static std::wstring settings_ini_path();

static std::wstring g_reportW;
static std::wstring g_selectedFolder; // vuoto = usa default gcode_in

static HWND g_hBtnClear = nullptr;
static HWND g_hBtnCopy = nullptr;
static HWND g_hBtnSaveTxt = nullptr;

static HWND g_hFindEdit = nullptr;
static HWND g_hBtnFind = nullptr;
static int  g_findPos = 0;

static HWND g_hLblVersion = nullptr;


// ============================================================
// CONFIG
// ============================================================
static std::wstring exe_dir() {
    wchar_t path[MAX_PATH]{};
    GetModuleFileNameW(nullptr, path, MAX_PATH);
    fs::path p(path);
    return p.parent_path().wstring();
}


static void save_settings() {
    std::wstring ini = settings_ini_path();

    WritePrivateProfileStringW(L"Settings", L"LastFolder",
        g_selectedFolder.empty() ? L"" : g_selectedFolder.c_str(),
        ini.c_str());

    wchar_t tmp[16]{};

    wsprintfW(tmp, L"%d", (int)(SendMessageW(g_hChkOnlyNew, BM_GETCHECK, 0, 0) == BST_CHECKED));
    WritePrivateProfileStringW(L"Settings", L"OnlyNew", tmp, ini.c_str());

    wsprintfW(tmp, L"%d", (int)(SendMessageW(g_hChkMonthly, BM_GETCHECK, 0, 0) == BST_CHECKED));
    WritePrivateProfileStringW(L"Settings", L"Monthly", tmp, ini.c_str());

    // Finestra: posizione e dimensioni
    RECT r{};
    if (g_hMainWnd && GetWindowRect(g_hMainWnd, &r)) {
        wchar_t tmp[32]{};

        wsprintfW(tmp, L"%d", r.left);
        WritePrivateProfileStringW(L"Window", L"Left", tmp, ini.c_str());

        wsprintfW(tmp, L"%d", r.top);
        WritePrivateProfileStringW(L"Window", L"Top", tmp, ini.c_str());

        wsprintfW(tmp, L"%d", (r.right - r.left));
        WritePrivateProfileStringW(L"Window", L"Width", tmp, ini.c_str());

        wsprintfW(tmp, L"%d", (r.bottom - r.top));
        WritePrivateProfileStringW(L"Window", L"Height", tmp, ini.c_str());
    }


}



struct AppConfig {
    double cost_per_kg = 20.0;
    std::string currency = "EUR";
};

// ============================================================
// DATA
// ============================================================
struct GcodeInfo {
    fs::path file_path;
    std::string file_name;
    std::string file_date; // "YYYY-MM-DD HH:MM:SS"
    uintmax_t file_size = 0;
    uint64_t content_hash = 0; // FNV-1a 64-bit

    std::optional<double> total_len_mm;
    std::optional<double> total_weight_g;

    std::vector<double> per_mat_len_mm;
    std::vector<double> per_mat_weight_g;
    std::vector<std::string> colours; // #RRGGBB

    std::string slicer;
    std::string printer_model;
    std::optional<double> nozzle_mm;
    std::optional<double> layer_height_mm;
    std::string filament_type;
    std::string job_name;
};

struct Totals {
    double len_mm = 0.0;
    double wgt_g = 0.0;
    void add_mm_g(double mm, double g) { len_mm += mm; wgt_g += g; }
};

// ============================================================
// UTILS
// ============================================================


static std::wstring get_edit_text(HWND hEdit) {
    if (!hEdit) return L"";
    int len = GetWindowTextLengthW(hEdit);
    std::wstring s;
    s.resize((size_t)len);
    if (len > 0) GetWindowTextW(hEdit, &s[0], len + 1);
    return s;
}



static void ensureFolderExists(const fs::path& p) {
    std::error_code ec;
    if (!fs::exists(p, ec)) fs::create_directories(p, ec);
}

static std::tm local_tm_from_time_t(std::time_t tt) {
    std::tm tm{};
#ifdef _WIN32
    localtime_s(&tm, &tt);
#else
    localtime_r(&tt, &tm);
#endif
    return tm;
}

static std::string now_date_folder() {
    auto now = std::chrono::system_clock::now();
    std::time_t tt = std::chrono::system_clock::to_time_t(now);
    std::tm tm = local_tm_from_time_t(tt);
    std::ostringstream oss;
    oss << std::put_time(&tm, "%Y-%m-%d");
    return oss.str();
}

static std::string now_month_folder() {
    auto now = std::chrono::system_clock::now();
    std::time_t tt = std::chrono::system_clock::to_time_t(now);
    std::tm tm = local_tm_from_time_t(tt);
    std::ostringstream oss;
    oss << std::put_time(&tm, "%Y-%m");
    return oss.str();
}

static std::string now_timestamp_for_filename() {
    auto now = std::chrono::system_clock::now();
    std::time_t tt = std::chrono::system_clock::to_time_t(now);
    std::tm tm = local_tm_from_time_t(tt);
    std::ostringstream oss;
    oss << std::put_time(&tm, "%Y-%m-%d_%H-%M-%S");
    return oss.str();
}

static std::string file_last_write_datetime(const fs::path& p) {
    std::error_code ec;
    auto ftime = fs::last_write_time(p, ec);
    if (ec) return "";

    auto sctp = std::chrono::time_point_cast<std::chrono::system_clock::duration>(
        ftime - fs::file_time_type::clock::now() + std::chrono::system_clock::now()
    );

    std::time_t tt = std::chrono::system_clock::to_time_t(sctp);
    std::tm tm = local_tm_from_time_t(tt);

    std::ostringstream oss;
    oss << std::put_time(&tm, "%Y-%m-%d %H:%M:%S");
    return oss.str();
}

static std::string date_only_yyyy_mm_dd(const std::string& dt) {
    if (dt.size() >= 10) return dt.substr(0, 10);
    return dt;
}

static std::string month_only_yyyy_mm(const std::string& dt) {
    if (dt.size() >= 7) return dt.substr(0, 7);
    return dt;
}

static fs::path get_exe_dir_w() {
    wchar_t buf[MAX_PATH];
    GetModuleFileNameW(nullptr, buf, MAX_PATH);
    fs::path p(buf);
    return p.parent_path();
}

static double mm_to_m(double mm) { return mm / 1000.0; }
static double g_to_kg(double g) { return g / 1000.0; }

static std::string fmt_fixed(double v, int prec) {
    std::ostringstream oss;
    oss.setf(std::ios::fixed);
    oss << std::setprecision(prec) << v;
    return oss.str();
}

static double sumVec(const std::vector<double>& v) {
    double s = 0.0;
    for (double x : v) s += x;
    return s;
}

static std::vector<double> parseNumberList(const std::string& s) {
    std::vector<double> out;
    static const std::regex re(R"(([0-9]+(?:\.[0-9]+)?))");
    for (std::sregex_iterator it(s.begin(), s.end(), re), end; it != end; ++it) {
        out.push_back(std::stod((*it)[1].str()));
    }
    return out;
}

static std::vector<std::string> parseColourList(const std::string& s) {
    std::vector<std::string> out;
    static const std::regex re(R"(#([0-9A-Fa-f]{6}))");
    for (std::sregex_iterator it(s.begin(), s.end(), re), end; it != end; ++it) {
        out.push_back("#" + (*it)[1].str());
    }
    return out;
}

static std::optional<double> percent_len(const GcodeInfo& x, size_t i, size_t nMat) {
    double denom = 0.0;
    if (!x.per_mat_len_mm.empty()) denom = sumVec(x.per_mat_len_mm);
    else if (nMat == 1 && x.total_len_mm) denom = *x.total_len_mm;
    if (denom <= 0.0) return std::nullopt;

    if (i < x.per_mat_len_mm.size()) return (x.per_mat_len_mm[i] / denom) * 100.0;
    if (nMat == 1 && x.total_len_mm) return 100.0;
    return std::nullopt;
}

static std::optional<double> percent_wgt(const GcodeInfo& x, size_t i, size_t nMat) {
    double denom = 0.0;
    if (!x.per_mat_weight_g.empty()) denom = sumVec(x.per_mat_weight_g);
    else if (nMat == 1 && x.total_weight_g) denom = *x.total_weight_g;
    if (denom <= 0.0) return std::nullopt;

    if (i < x.per_mat_weight_g.size()) return (x.per_mat_weight_g[i] / denom) * 100.0;
    if (nMat == 1 && x.total_weight_g) return 100.0;
    return std::nullopt;
}

static size_t maxSize3(size_t a, size_t b, size_t c) {
    return (a > b ? (a > c ? a : c) : (b > c ? b : c));
}

static void do_find_next(HWND hWnd) {
    if (!g_hFindEdit || !g_hEdit) return;

    wchar_t needle[256]{};
    GetWindowTextW(g_hFindEdit, needle, 256);
    std::wstring q = needle;

    if (q.empty()) return;

    std::wstring text = get_edit_text(g_hEdit);
    if (text.empty()) {
        MessageBoxW(hWnd, L"Il report è vuoto.", L"Info", MB_OK | MB_ICONINFORMATION);
        return;
    }

    // Cerca da g_findPos in poi (case-insensitive semplice)
    auto tolowerW = [](wchar_t c) { return (wchar_t)towlower(c); };

    std::wstring textL = text, qL = q;
    std::transform(textL.begin(), textL.end(), textL.begin(), tolowerW);
    std::transform(qL.begin(), qL.end(), qL.begin(), tolowerW);

    size_t pos = textL.find(qL, (size_t)g_findPos);
    if (pos == std::wstring::npos) {
        // riparti dall'inizio
        pos = textL.find(qL, 0);
        if (pos == std::wstring::npos) {
            MessageBoxW(hWnd, L"Testo non trovato.", L"Trova", MB_OK | MB_ICONINFORMATION);
            return;
        }
    }

    int start = (int)pos;
    int end = (int)(pos + q.size());

    SendMessageW(g_hEdit, EM_SETSEL, start, end);
    SendMessageW(g_hEdit, EM_SCROLLCARET, 0, 0);

    g_findPos = end; // prossima ricerca parte dopo la selezione
}

static bool copy_to_clipboard(HWND owner, const std::wstring& text) {
    if (!OpenClipboard(owner)) return false;
    EmptyClipboard();

    size_t bytes = (text.size() + 1) * sizeof(wchar_t);
    HGLOBAL hMem = GlobalAlloc(GMEM_MOVEABLE, bytes);
    if (!hMem) { CloseClipboard(); return false; }

    void* ptr = GlobalLock(hMem);
    if (!ptr) { GlobalFree(hMem); CloseClipboard(); return false; }

    memcpy(ptr, text.c_str(), bytes);
    GlobalUnlock(hMem);

    SetClipboardData(CF_UNICODETEXT, hMem);
    CloseClipboard();
    return true; // hMem ora è del clipboard
}

static fs::path current_report_folder() {
    // Base: cartella selezionata oppure default gcode_in accanto all'EXE
    fs::path base = g_selectedFolder.empty()
        ? (fs::path(exe_dir()) / L"gcode_in")
        : fs::path(g_selectedFolder);

    fs::path reportRoot = base / L"Report";
    ensureFolderExists(reportRoot);

    // Mensile o giornaliero
    bool monthly = (g_hChkMonthly && (SendMessageW(g_hChkMonthly, BM_GETCHECK, 0, 0) == BST_CHECKED));
    fs::path sub = monthly ? fs::path(now_month_folder()) : fs::path(now_date_folder());
    fs::path out = reportRoot / sub;

    // Se la sottocartella del periodo esiste, apri quella.
    // Se non esiste ancora (non hai generato report oggi), apri Report.
    std::error_code ec;
    if (fs::exists(out, ec) && fs::is_directory(out, ec)) return out;

    return reportRoot;
}
static void save_report_txt(HWND owner) {
    std::wstring txt = get_edit_text(g_hEdit);
    if (txt.empty()) {
        MessageBoxW(owner, L"Il report è vuoto.", L"Info", MB_OK | MB_ICONINFORMATION);
        return;
    }

    fs::path folder = current_report_folder();
    ensureFolderExists(folder);

    fs::path out = folder / fs::path(L"report_gui.txt");

    std::wofstream f(out);
    if (!f) {
        MessageBoxW(owner, L"Impossibile salvare il file TXT.", L"Errore", MB_OK | MB_ICONERROR);
        return;
    }
    f << txt;
    f.close();

    MessageBoxW(owner, (L"Salvato:\n" + out.wstring()).c_str(), L"OK", MB_OK | MB_ICONINFORMATION);
}



// ============================================================
// Forward declarations (prototipi)
// ============================================================

static void set_report_text(const std::wstring& w);
static std::wstring pick_folder(HWND owner);

// ============================================================
// SETTINGS (INI accanto all'EXE)
// ============================================================

static std::wstring settings_ini_path() {
    fs::path ini = fs::path(exe_dir()) / L"settings.ini";
    return ini.wstring();
}



static void load_settings() {
    std::wstring ini = settings_ini_path();

    // Cartella
    wchar_t folder[MAX_PATH]{};
    GetPrivateProfileStringW(L"Settings", L"LastFolder", L"", folder, MAX_PATH, ini.c_str());
    g_selectedFolder = folder;

    // Checkbox
    int onlyNew = GetPrivateProfileIntW(L"Settings", L"OnlyNew", 0, ini.c_str());
    if (g_hChkOnlyNew) SendMessageW(g_hChkOnlyNew, BM_SETCHECK, onlyNew ? BST_CHECKED : BST_UNCHECKED, 0);

    int monthly = GetPrivateProfileIntW(L"Settings", L"Monthly", 0, ini.c_str());
    if (g_hChkMonthly) SendMessageW(g_hChkMonthly, BM_SETCHECK, monthly ? BST_CHECKED : BST_UNCHECKED, 0);

}


// ============================================================
// HASH FNV-1a 64-bit
// ============================================================
static uint64_t fnv1a_64_file(const fs::path& p) {
    const uint64_t FNV_OFFSET = 1469598103934665603ULL;
    const uint64_t FNV_PRIME = 1099511628211ULL;

    std::ifstream in(p, std::ios::binary);
    if (!in) return 0;

    uint64_t h = FNV_OFFSET;

    std::vector<char> buf(1 << 15); // 32768 bytes su heap
    while (in) {
        in.read(buf.data(), (std::streamsize)buf.size());
        std::streamsize n = in.gcount();
        for (std::streamsize i = 0; i < n; ++i) {
            h ^= (unsigned char)buf[(size_t)i];
            h *= FNV_PRIME;
        }
    }
    return h;
}


// ============================================================
// VBA BIN FINDER
// ============================================================
static fs::path find_vba_bin(const fs::path& exeDir, const fs::path& workFolder) {
    fs::path p1 = exeDir / "vbaProject.bin";
    fs::path p2 = workFolder / "vbaProject.bin";
    fs::path p3 = fs::path(R"(C:\Users\39327\Desktop\MCDRAWING\Programmi\prova\Lettore Filamento\Lettore Filamento)") / "vbaProject.bin";

    if (fs::exists(p1)) return p1;
    if (fs::exists(p2)) return p2;
    if (fs::exists(p3)) return p3;
    return {};
}

// ============================================================
// CONFIG INI
// ============================================================
static std::string trim(const std::string& s) {
    size_t a = 0, b = s.size();
    while (a < b && std::isspace((unsigned char)s[a])) a++;
    while (b > a && std::isspace((unsigned char)s[b - 1])) b--;
    return s.substr(a, b - a);
}

static AppConfig load_config(const fs::path& exeDir) {
    AppConfig cfg;
    fs::path ini = exeDir / "config.ini";
    if (!fs::exists(ini)) return cfg;

    std::ifstream in(ini);
    if (!in) return cfg;

    std::string line;
    while (std::getline(in, line)) {
        line = trim(line);
        if (line.empty() || line[0] == ';' || line[0] == '#') continue;
        auto pos = line.find('=');
        if (pos == std::string::npos) continue;

        std::string k = trim(line.substr(0, pos));
        std::string v = trim(line.substr(pos + 1));

        std::transform(k.begin(), k.end(), k.begin(), [](unsigned char c) { return (char)std::tolower(c); });

        if (k == "cost_per_kg") {
            try { cfg.cost_per_kg = std::stod(v); }
            catch (...) {}
        }
        else if (k == "currency") {
            if (!v.empty()) cfg.currency = v;
        }
    }
    return cfg;
}

// ============================================================
// CSV helpers + DB
// ============================================================
static std::string csv_escape(const std::string& s) {
    bool need = false;
    for (char c : s) {
        if (c == '"' || c == ',' || c == '\n' || c == '\r') { need = true; break; }
    }
    if (!need) return s;

    std::string out;
    out.reserve(s.size() + 2);
    out.push_back('"');
    for (char c : s) {
        if (c == '"') out += "\"\"";
        else out.push_back(c);
    }
    out.push_back('"');
    return out;
}

static std::vector<std::string> csv_parse_line(const std::string& line) {
    std::vector<std::string> out;
    std::string cur;
    bool inq = false;
    for (size_t i = 0; i < line.size(); ++i) {
        char c = line[i];
        if (inq) {
            if (c == '"') {
                if (i + 1 < line.size() && line[i + 1] == '"') { cur.push_back('"'); ++i; }
                else inq = false;
            }
            else cur.push_back(c);
        }
        else {
            if (c == '"') inq = true;
            else if (c == ',') { out.push_back(cur); cur.clear(); }
            else cur.push_back(c);
        }
    }
    out.push_back(cur);
    return out;
}

static std::string join_numbers(const std::vector<double>& v) {
    std::ostringstream oss; oss.setf(std::ios::fixed); oss << std::setprecision(3);
    for (size_t i = 0; i < v.size(); ++i) { oss << v[i]; if (i + 1 < v.size()) oss << ";"; }
    return oss.str();
}
static std::string to_hex_16(uint64_t v) {
    std::ostringstream oss;
    oss << std::uppercase << std::hex << std::setw(16) << std::setfill('0') << v;
    return oss.str();
}

static std::string join_strings(const std::vector<std::string>& v) {
    std::ostringstream oss;
    for (size_t i = 0; i < v.size(); ++i) { oss << v[i]; if (i + 1 < v.size()) oss << ";"; }
    return oss.str();
}

static std::vector<double> split_numbers(const std::string& s) {
    std::vector<double> out;
    std::string cur;
    for (char c : s) {
        if (c == ';') {
            if (!cur.empty()) { try { out.push_back(std::stod(cur)); } catch (...) {} }
            cur.clear();
        }
        else cur.push_back(c);
    }
    if (!cur.empty()) { try { out.push_back(std::stod(cur)); } catch (...) {} }
    return out;
}

static std::vector<std::string> split_strings(const std::string& s) {
    std::vector<std::string> out;
    std::string cur;
    for (char c : s) {
        if (c == ';') { out.push_back(cur); cur.clear(); }
        else cur.push_back(c);
    }
    if (!cur.empty()) out.push_back(cur);
    return out;
}

static fs::path db_path(const fs::path& reportRoot) {
    return reportRoot / "processed_db.csv";
}

// DB columns:
// hash,file_name,file_path,file_date,file_size,total_len_mm,total_weight_g,colours,per_len_mm,per_wgt_g,slicer,printer_model,nozzle_mm,layer_height_mm,filament_type,job_name
static void db_save(const fs::path& dbp, const std::vector<GcodeInfo>& all) {
    std::ofstream out(dbp, std::ios::binary);
    if (!out) return;

    out << "hash,file_name,file_path,file_date,file_size,total_len_mm,total_weight_g,colours,per_len_mm,per_wgt_g,slicer,printer_model,nozzle_mm,layer_height_mm,filament_type,job_name\n";
    for (const auto& x : all) {
        out
            << x.content_hash << ","
            << csv_escape(x.file_name) << ","
            << csv_escape(x.file_path.string()) << ","
            << csv_escape(x.file_date) << ","
            << x.file_size << ","
            << (x.total_len_mm ? fmt_fixed(*x.total_len_mm, 3) : "") << ","
            << (x.total_weight_g ? fmt_fixed(*x.total_weight_g, 3) : "") << ","
            << csv_escape(join_strings(x.colours)) << ","
            << csv_escape(join_numbers(x.per_mat_len_mm)) << ","
            << csv_escape(join_numbers(x.per_mat_weight_g)) << ","
            << csv_escape(x.slicer) << ","
            << csv_escape(x.printer_model) << ","
            << (x.nozzle_mm ? fmt_fixed(*x.nozzle_mm, 3) : "") << ","
            << (x.layer_height_mm ? fmt_fixed(*x.layer_height_mm, 3) : "") << ","
            << csv_escape(x.filament_type) << ","
            << csv_escape(x.job_name)
            << "\n";
    }
}

static std::vector<GcodeInfo> db_load(const fs::path& dbp) {
    std::vector<GcodeInfo> out;
    if (!fs::exists(dbp)) return out;

    std::ifstream in(dbp, std::ios::binary);
    if (!in) return out;

    std::string line;
    bool first = true;
    while (std::getline(in, line)) {
        if (first) { first = false; continue; }
        if (line.empty()) continue;

        auto cols = csv_parse_line(line);
        if (cols.size() < 16) continue;

        GcodeInfo x;
        try { x.content_hash = (uint64_t)std::stoull(cols[0]); }
        catch (...) { x.content_hash = 0; }
        x.file_name = cols[1];
        x.file_path = fs::path(cols[2]);
        x.file_date = cols[3];
        try { x.file_size = (uintmax_t)std::stoull(cols[4]); }
        catch (...) { x.file_size = 0; }

        if (!cols[5].empty()) { try { x.total_len_mm = std::stod(cols[5]); } catch (...) {} }
        if (!cols[6].empty()) { try { x.total_weight_g = std::stod(cols[6]); } catch (...) {} }

        x.colours = split_strings(cols[7]);
        x.per_mat_len_mm = split_numbers(cols[8]);
        x.per_mat_weight_g = split_numbers(cols[9]);

        x.slicer = cols[10];
        x.printer_model = cols[11];
        if (!cols[12].empty()) { try { x.nozzle_mm = std::stod(cols[12]); } catch (...) {} }
        if (!cols[13].empty()) { try { x.layer_height_mm = std::stod(cols[13]); } catch (...) {} }
        x.filament_type = cols[14];
        x.job_name = cols[15];

        out.push_back(std::move(x));
    }
    return out;
}

// ============================================================
// GCODE PARSER
// ============================================================
static bool icontains(const std::string& s, const std::string& needle) {
    auto it = std::search(
        s.begin(), s.end(),
        needle.begin(), needle.end(),
        [](char a, char b) { return std::tolower((unsigned char)a) == std::tolower((unsigned char)b); }
    );
    return it != s.end();
}

static void set_if_empty(std::string& dst, const std::string& src) {
    if (dst.empty() && !src.empty()) dst = src;
}

static GcodeInfo parseGcode(const fs::path& filePath) {
    GcodeInfo info;
    info.file_path = filePath;
    info.file_name = filePath.filename().string();

    std::error_code ec;
    info.file_size = fs::file_size(filePath, ec);
    info.file_date = file_last_write_datetime(filePath);
    info.content_hash = fnv1a_64_file(filePath);

    std::ifstream in(filePath, std::ios::binary);
    if (!in) return info;

    const std::regex re_total_len(R"(^\s*;\s*total\s+filament\s+length\s*\[mm\]\s*:\s*([0-9]+(?:\.[0-9]+)?)\s*$)", std::regex::icase);
    const std::regex re_total_wgt(R"(^\s*;\s*total\s+filament\s+weight\s*\[g\]\s*:\s*([0-9]+(?:\.[0-9]+)?)\s*$)", std::regex::icase);

    const std::regex re_used_len(R"(^\s*;\s*filament\s+used.*\[\s*mm\s*\]\s*=\s*(.+)$)", std::regex::icase);
    const std::regex re_used_wgt(R"(^\s*;\s*filament\s+used.*\[\s*g\s*\]\s*=\s*(.+)$)", std::regex::icase);

    const std::regex re_colours(R"(^\s*;\s*filament_colou?r\s*=\s*(.+)$)", std::regex::icase);

    const std::regex re_printer(R"(^\s*;\s*(?:printer_model|machine|printer)\s*=\s*(.+)$)", std::regex::icase);
    const std::regex re_nozzle(R"(^\s*;\s*(?:nozzle_diameter|nozzle)\s*=\s*([0-9]+(?:\.[0-9]+)?)\s*$)", std::regex::icase);
    const std::regex re_layer(R"(^\s*;\s*(?:layer_height)\s*=\s*([0-9]+(?:\.[0-9]+)?)\s*$)", std::regex::icase);
    const std::regex re_filtype(R"(^\s*;\s*(?:filament_type|material)\s*=\s*(.+)$)", std::regex::icase);
    const std::regex re_job(R"(^\s*;\s*(?:job_name|project_name|plate_name|print_name)\s*=\s*(.+)$)", std::regex::icase);

    std::string line;
    int maxLines = 12000;
    int n = 0;

    while (n < maxLines && std::getline(in, line)) {
        std::smatch m;

        if (info.slicer.empty()) {
            if (icontains(line, "Bambu Studio")) info.slicer = "Bambu Studio";
            else if (icontains(line, "OrcaSlicer") || icontains(line, "Orca Slicer")) info.slicer = "OrcaSlicer";
            else if (icontains(line, "PrusaSlicer")) info.slicer = "PrusaSlicer";
            else if (icontains(line, "Cura")) info.slicer = "Cura";
        }

        if (!info.total_len_mm && std::regex_search(line, m, re_total_len))
            info.total_len_mm = std::stod(m[1].str());

        if (!info.total_weight_g && std::regex_search(line, m, re_total_wgt))
            info.total_weight_g = std::stod(m[1].str());

        if (info.per_mat_len_mm.empty() && std::regex_search(line, m, re_used_len))
            info.per_mat_len_mm = parseNumberList(m[1].str());

        if (info.per_mat_weight_g.empty() && std::regex_search(line, m, re_used_wgt))
            info.per_mat_weight_g = parseNumberList(m[1].str());

        if (info.colours.empty() && std::regex_search(line, m, re_colours))
            info.colours = parseColourList(m[1].str());

        if (info.printer_model.empty() && std::regex_search(line, m, re_printer))
            set_if_empty(info.printer_model, trim(m[1].str()));

        if (!info.nozzle_mm && std::regex_search(line, m, re_nozzle))
            info.nozzle_mm = std::stod(m[1].str());

        if (!info.layer_height_mm && std::regex_search(line, m, re_layer))
            info.layer_height_mm = std::stod(m[1].str());

        if (info.filament_type.empty() && std::regex_search(line, m, re_filtype))
            set_if_empty(info.filament_type, trim(m[1].str()));

        if (info.job_name.empty() && std::regex_search(line, m, re_job))
            set_if_empty(info.job_name, trim(m[1].str()));

        ++n;
    }

    return info;
}

// ============================================================
// CSV export
// ============================================================
static void export_csv_files(const fs::path& out, const std::vector<GcodeInfo>& data, const AppConfig& cfg) {
    std::ofstream f(out, std::ios::binary);
    if (!f) return;

    f << "file,file_date,file_size,hash,total_length_mm,total_length_m,total_weight_g,total_weight_kg,cost_"
        << cfg.currency
        << ",slicer,printer_model,nozzle_mm,layer_height_mm,filament_type,job_name,filament_colours\n";

    for (const auto& x : data) {
        double g = x.total_weight_g.value_or(0.0);
        double cost = g_to_kg(g) * cfg.cost_per_kg;

        f << csv_escape(x.file_name) << ","
            << csv_escape(x.file_date) << ","
            << x.file_size << ","
            << x.content_hash << ","
            << (x.total_len_mm ? fmt_fixed(*x.total_len_mm, 3) : "") << ","
            << (x.total_len_mm ? fmt_fixed(mm_to_m(*x.total_len_mm), 3) : "") << ","
            << (x.total_weight_g ? fmt_fixed(*x.total_weight_g, 3) : "") << ","
            << (x.total_weight_g ? fmt_fixed(g_to_kg(*x.total_weight_g), 3) : "") << ","
            << fmt_fixed(cost, 2) << ","
            << csv_escape(x.slicer) << ","
            << csv_escape(x.printer_model) << ","
            << (x.nozzle_mm ? fmt_fixed(*x.nozzle_mm, 3) : "") << ","
            << (x.layer_height_mm ? fmt_fixed(*x.layer_height_mm, 3) : "") << ","
            << csv_escape(x.filament_type) << ","
            << csv_escape(x.job_name) << ","
            << csv_escape(join_strings(x.colours))
            << "\n";
    }
}

static void export_csv_materials(const fs::path& out, const std::vector<GcodeInfo>& data, const AppConfig& cfg) {
    std::ofstream f(out, std::ios::binary);
    if (!f) return;

    f << "file,file_date,material_index,colour,length_mm,length_m,length_pct,weight_g,weight_kg,weight_pct,cost_"
        << cfg.currency << "\n";

    for (const auto& x : data) {
        size_t nMat = maxSize3(x.colours.size(), x.per_mat_len_mm.size(), x.per_mat_weight_g.size());
        if (nMat == 0 && (x.total_len_mm || x.total_weight_g || !x.colours.empty())) nMat = 1;

        for (size_t i = 0; i < nMat; ++i) {
            std::string colour = (i < x.colours.size()) ? x.colours[i] : "";

            std::optional<double> len_mm = (i < x.per_mat_len_mm.size()) ? std::optional<double>(x.per_mat_len_mm[i])
                : ((nMat == 1 && x.total_len_mm) ? x.total_len_mm : std::nullopt);

            std::optional<double> wgt_g = (i < x.per_mat_weight_g.size()) ? std::optional<double>(x.per_mat_weight_g[i])
                : ((nMat == 1 && x.total_weight_g) ? x.total_weight_g : std::nullopt);

            auto pl = percent_len(x, i, nMat);
            auto pw = percent_wgt(x, i, nMat);

            double cost = g_to_kg(wgt_g.value_or(0.0)) * cfg.cost_per_kg;

            f << csv_escape(x.file_name) << ","
                << csv_escape(x.file_date) << ","
                << (i + 1) << ","
                << csv_escape(colour) << ","
                << (len_mm ? fmt_fixed(*len_mm, 3) : "") << ","
                << (len_mm ? fmt_fixed(mm_to_m(*len_mm), 3) : "") << ","
                << (pl ? fmt_fixed(*pl, 1) : "") << ","
                << (wgt_g ? fmt_fixed(*wgt_g, 3) : "") << ","
                << (wgt_g ? fmt_fixed(g_to_kg(*wgt_g), 3) : "") << ","
                << (pw ? fmt_fixed(*pw, 1) : "") << ","
                << fmt_fixed(cost, 2)
                << "\n";
        }
    }
}

static void build_summary(const std::vector<GcodeInfo>& data,
    Totals& grand,
    std::map<std::string, Totals>& byColour,
    std::map<std::string, Totals>& byDay)
{
    grand = Totals{};
    byColour.clear();
    byDay.clear();

    for (const auto& x : data) {
        double mm = x.total_len_mm.value_or(0.0);
        double g = x.total_weight_g.value_or(0.0);
        grand.add_mm_g(mm, g);

        std::string day = date_only_yyyy_mm_dd(x.file_date);
        byDay[day].add_mm_g(mm, g);

        size_t nMat = maxSize3(x.colours.size(), x.per_mat_len_mm.size(), x.per_mat_weight_g.size());
        if (nMat == 0 && (x.total_len_mm || x.total_weight_g || !x.colours.empty())) nMat = 1;

        for (size_t i = 0; i < nMat; ++i) {
            std::string col = (i < x.colours.size() ? x.colours[i] : "UNKNOWN");
            double lmm = 0.0;
            double wg = 0.0;

            if (i < x.per_mat_len_mm.size()) lmm = x.per_mat_len_mm[i];
            else if (nMat == 1 && x.total_len_mm) lmm = *x.total_len_mm;

            if (i < x.per_mat_weight_g.size()) wg = x.per_mat_weight_g[i];
            else if (nMat == 1 && x.total_weight_g) wg = *x.total_weight_g;

            byColour[col].add_mm_g(lmm, wg);
        }
    }
}

static void export_csv_summary(const fs::path& out,
    const Totals& grand,
    const std::map<std::string, Totals>& byColour,
    const std::map<std::string, Totals>& byDay,
    const AppConfig& cfg)
{
    std::ofstream f(out, std::ios::binary);
    if (!f) return;

    f << "section,key,total_length_mm,total_length_m,total_weight_g,total_weight_kg,cost_" << cfg.currency << "\n";

    auto writeRow = [&](const std::string& section, const std::string& key, const Totals& t) {
        double cost = g_to_kg(t.wgt_g) * cfg.cost_per_kg;
        f << csv_escape(section) << ","
            << csv_escape(key) << ","
            << fmt_fixed(t.len_mm, 3) << ","
            << fmt_fixed(mm_to_m(t.len_mm), 3) << ","
            << fmt_fixed(t.wgt_g, 3) << ","
            << fmt_fixed(g_to_kg(t.wgt_g), 3) << ","
            << fmt_fixed(cost, 2)
            << "\n";
        };

    writeRow("TOTAL", "ALL", grand);
    for (const auto& kv : byColour) writeRow("BY_COLOUR", kv.first, kv.second);
    for (const auto& kv : byDay)    writeRow("BY_DAY", kv.first, kv.second);
}

// ============================================================
// EXCEL (uguale a prima, con autolarghezza "a codice")
// Nota: qui non riporto tutte le funzioni di autowidth tabellare
// perché il tuo file già le ha (e funzionavano). Manteniamo la logica.
// Se nel tuo progetto avevi già una write_excel() completa, lasciala.
// Qui sotto trovi la versione completa già funzionante (Files/Materials/Summary + chart).
// ============================================================

// AUTOWIDTH
static void update_col_width(std::vector<size_t>& widths, int col, const std::string& s) {
    if (col < 0) return;
    if ((size_t)col >= widths.size()) widths.resize((size_t)col + 1, 0);
    widths[(size_t)col] = std::max(widths[(size_t)col], s.size());
}

static void apply_col_widths(lxw_worksheet* ws, const std::vector<size_t>& widths) {
    const double MIN_W = 8.0;
    const double MAX_W = 70.0;
    for (int c = 0; c < (int)widths.size(); ++c) {
        double w = (double)widths[(size_t)c] + 2.0;
        if (w < MIN_W) w = MIN_W;
        if (w > MAX_W) w = MAX_W;
        worksheet_set_column(ws, c, c, w, NULL);
    }
}

static void write_excel(const fs::path& outPath,
    const std::vector<GcodeInfo>& data,
    const fs::path& vbaBinOrEmpty,
    const AppConfig& cfg)
{
    lxw_workbook* workbook = workbook_new(outPath.string().c_str());
    if (!workbook) throw std::runtime_error("Impossibile creare file Excel.");

    if (!vbaBinOrEmpty.empty() && fs::exists(vbaBinOrEmpty)) {
        workbook_add_vba_project(workbook, vbaBinOrEmpty.string().c_str());
    }

    lxw_format* header = workbook_add_format(workbook);
    format_set_bold(header);
    format_set_bg_color(header, 0xD9E1F2);
    format_set_border(header, LXW_BORDER_THIN);

    lxw_format* num3 = workbook_add_format(workbook);
    format_set_num_format(num3, "0.000");

    lxw_format* num2 = workbook_add_format(workbook);
    format_set_num_format(num2, "0.00");

    lxw_format* fmtKB0 = workbook_add_format(workbook);
    format_set_num_format(fmtKB0, "#,##0");  // separatore migliaia + 0 decimali

    lxw_format* pct1 = workbook_add_format(workbook);
    format_set_num_format(pct1, "0.0");

    lxw_format* totalFmt = workbook_add_format(workbook);
    format_set_bold(totalFmt);
    format_set_bg_color(totalFmt, 0xFFF2CC);
    format_set_border(totalFmt, LXW_BORDER_THIN);
    format_set_num_format(totalFmt, "0.000");

    lxw_format* totalFmt2 = workbook_add_format(workbook);
    format_set_bold(totalFmt2);
    format_set_bg_color(totalFmt2, 0xFFF2CC);
    format_set_border(totalFmt2, LXW_BORDER_THIN);
    format_set_num_format(totalFmt2, "0.00");

    lxw_format* totalLabel = workbook_add_format(workbook);
    format_set_bold(totalLabel);
    format_set_bg_color(totalLabel, 0xFFF2CC);
    format_set_border(totalLabel, LXW_BORDER_THIN);

    auto get_cost = [&](double weight_g) { return g_to_kg(weight_g) * cfg.cost_per_kg; };

    Totals grand{};
    std::map<std::string, Totals> byColour;
    std::map<std::string, Totals> byDay;
    build_summary(data, grand, byColour, byDay);

    // --- Files
    lxw_worksheet* wsFiles = workbook_add_worksheet(workbook, "Files");
    worksheet_freeze_panes(wsFiles, 1, 0);
    std::vector<size_t> wFiles;

    std::vector<std::string> filesHeaders = {
        "file","file_date","file_size_kb","hash",
        "total_length_mm","total_length_m","total_weight_g","total_weight_kg",("cost_" + cfg.currency),
        "slicer","printer_model","nozzle_mm","layer_height_mm","filament_type","job_name",
        "filament_colours","per_material_length_mm","per_material_weight_g"
    };

    for (int c = 0; c < (int)filesHeaders.size(); ++c) {
        worksheet_write_string(wsFiles, 0, c, filesHeaders[c].c_str(), header);
        update_col_width(wFiles, c, filesHeaders[c]);
    }

    double grand_cost = 0.0;
    lxw_row_t r = 1;

    for (const auto& x : data) {
        double gg = x.total_weight_g.value_or(0.0);
        double cost = get_cost(gg);

        worksheet_write_string(wsFiles, r, 0, x.file_name.c_str(), NULL); update_col_width(wFiles, 0, x.file_name);
        worksheet_write_string(wsFiles, r, 1, x.file_date.c_str(), NULL); update_col_width(wFiles, 1, x.file_date);
        // file_size in KB (1024 byte)
       // KB come Windows: valore intero arrotondato
        double size_kb = std::round((double)x.file_size / 1024.0);
        worksheet_write_number(wsFiles, r, 2, size_kb, fmtKB0);

        update_col_width(wFiles, 2, "999999.99");

        // hash come TESTO (evita notazione scientifica)
        std::string hhex = to_hex_16(x.content_hash);
        worksheet_write_string(wsFiles, r, 3, hhex.c_str(), NULL);
        update_col_width(wFiles, 3, hhex);


        if (x.total_len_mm) {
            worksheet_write_number(wsFiles, r, 4, *x.total_len_mm, num3);
            worksheet_write_number(wsFiles, r, 5, mm_to_m(*x.total_len_mm), num3);
        }
        if (x.total_weight_g) {
            worksheet_write_number(wsFiles, r, 6, *x.total_weight_g, num3);
            worksheet_write_number(wsFiles, r, 7, g_to_kg(*x.total_weight_g), num3);
        }

        worksheet_write_number(wsFiles, r, 8, cost, num2);
        worksheet_write_string(wsFiles, r, 9, x.slicer.c_str(), NULL);
        worksheet_write_string(wsFiles, r, 10, x.printer_model.c_str(), NULL);
        if (x.nozzle_mm) worksheet_write_number(wsFiles, r, 11, *x.nozzle_mm, num3);
        if (x.layer_height_mm) worksheet_write_number(wsFiles, r, 12, *x.layer_height_mm, num3);
        worksheet_write_string(wsFiles, r, 13, x.filament_type.c_str(), NULL);
        worksheet_write_string(wsFiles, r, 14, x.job_name.c_str(), NULL);

        std::string colours = join_strings(x.colours);
        std::string perLen = join_numbers(x.per_mat_len_mm);
        std::string perWgt = join_numbers(x.per_mat_weight_g);

        worksheet_write_string(wsFiles, r, 15, colours.c_str(), NULL);
        worksheet_write_string(wsFiles, r, 16, perLen.c_str(), NULL);
        worksheet_write_string(wsFiles, r, 17, perWgt.c_str(), NULL);

        grand_cost += cost;
        ++r;
    }

    worksheet_write_string(wsFiles, r, 0, "TOTALE", totalLabel);
    worksheet_write_number(wsFiles, r, 4, grand.len_mm, totalFmt);
    worksheet_write_number(wsFiles, r, 5, mm_to_m(grand.len_mm), totalFmt);
    worksheet_write_number(wsFiles, r, 6, grand.wgt_g, totalFmt);
    worksheet_write_number(wsFiles, r, 7, g_to_kg(grand.wgt_g), totalFmt);
    worksheet_write_number(wsFiles, r, 8, grand_cost, totalFmt2);

    apply_col_widths(wsFiles, wFiles);

    // --- Materials
    lxw_worksheet* wsMat = workbook_add_worksheet(workbook, "Materials");
    worksheet_freeze_panes(wsMat, 1, 0);
    std::vector<size_t> wMat;

    std::vector<std::string> matHeaders = {
        "file","file_date","material_index","colour",
        "length_mm","length_m","length_%","weight_g","weight_kg","weight_%",
        ("cost_" + cfg.currency)
    };
    for (int c = 0; c < (int)matHeaders.size(); ++c) {
        worksheet_write_string(wsMat, 0, c, matHeaders[c].c_str(), header);
        update_col_width(wMat, c, matHeaders[c]);
    }

    lxw_row_t mr = 1;
    for (const auto& x : data) {
        size_t nMat = maxSize3(x.colours.size(), x.per_mat_len_mm.size(), x.per_mat_weight_g.size());
        if (nMat == 0 && (x.total_len_mm || x.total_weight_g || !x.colours.empty())) nMat = 1;

        for (size_t i = 0; i < nMat; ++i) {
            std::string colour = (i < x.colours.size()) ? x.colours[i] : "";

            std::optional<double> len_mm = (i < x.per_mat_len_mm.size()) ? std::optional<double>(x.per_mat_len_mm[i])
                : ((nMat == 1 && x.total_len_mm) ? x.total_len_mm : std::nullopt);

            std::optional<double> wgt_g = (i < x.per_mat_weight_g.size()) ? std::optional<double>(x.per_mat_weight_g[i])
                : ((nMat == 1 && x.total_weight_g) ? x.total_weight_g : std::nullopt);

            auto pl = percent_len(x, i, nMat);
            auto pw = percent_wgt(x, i, nMat);

            double cost = get_cost(wgt_g.value_or(0.0));

            worksheet_write_string(wsMat, mr, 0, x.file_name.c_str(), NULL);
            worksheet_write_string(wsMat, mr, 1, x.file_date.c_str(), NULL);
            worksheet_write_number(wsMat, mr, 2, (double)(i + 1), NULL);
            worksheet_write_string(wsMat, mr, 3, colour.c_str(), NULL);

            if (len_mm) {
                worksheet_write_number(wsMat, mr, 4, *len_mm, num3);
                worksheet_write_number(wsMat, mr, 5, mm_to_m(*len_mm), num3);
            }
            if (pl) worksheet_write_number(wsMat, mr, 6, *pl, pct1);

            if (wgt_g) {
                worksheet_write_number(wsMat, mr, 7, *wgt_g, num3);
                worksheet_write_number(wsMat, mr, 8, g_to_kg(*wgt_g), num3);
            }
            if (pw) worksheet_write_number(wsMat, mr, 9, *pw, pct1);

            worksheet_write_number(wsMat, mr, 10, cost, num2);

            ++mr;
        }
    }

    apply_col_widths(wsMat, wMat);

    // --- Summary
    lxw_worksheet* wsSum = workbook_add_worksheet(workbook, "Summary");
    worksheet_freeze_panes(wsSum, 1, 0);
    std::vector<size_t> wSum;

    worksheet_write_string(wsSum, 0, 0, "Section", header);
    worksheet_write_string(wsSum, 0, 1, "Key", header);
    worksheet_write_string(wsSum, 0, 2, "Total_length_mm", header);
    worksheet_write_string(wsSum, 0, 3, "Total_length_m", header);
    worksheet_write_string(wsSum, 0, 4, "Total_weight_g", header);
    worksheet_write_string(wsSum, 0, 5, "Total_weight_kg", header);
    worksheet_write_string(wsSum, 0, 6, ("Cost_" + cfg.currency).c_str(), header);

    auto writeSumRow = [&](lxw_row_t rr, const std::string& sec, const std::string& key, const Totals& t) {
        double cost = g_to_kg(t.wgt_g) * cfg.cost_per_kg;
        worksheet_write_string(wsSum, rr, 0, sec.c_str(), NULL);
        worksheet_write_string(wsSum, rr, 1, key.c_str(), NULL);
        worksheet_write_number(wsSum, rr, 2, t.len_mm, num3);
        worksheet_write_number(wsSum, rr, 3, mm_to_m(t.len_mm), num3);
        worksheet_write_number(wsSum, rr, 4, t.wgt_g, num3);
        worksheet_write_number(wsSum, rr, 5, g_to_kg(t.wgt_g), num3);
        worksheet_write_number(wsSum, rr, 6, cost, num2);
        };

    lxw_row_t sr = 1;
    writeSumRow(sr++, "TOTAL", "ALL", grand);
    sr++;

    worksheet_write_string(wsSum, sr++, 0, "BY_COLOUR", totalLabel);
    lxw_row_t colourStart = sr;
    for (const auto& kv : byColour) writeSumRow(sr++, "BY_COLOUR", kv.first, kv.second);
    lxw_row_t colourEnd = sr - 1;

    sr++;
    worksheet_write_string(wsSum, sr++, 0, "BY_DAY", totalLabel);
    for (const auto& kv : byDay) writeSumRow(sr++, "BY_DAY", kv.first, kv.second);

    apply_col_widths(wsSum, wSum);

    // Chart: kg per colore
    if (!byColour.empty() && colourEnd >= colourStart) {
        lxw_chart* chart = workbook_add_chart(workbook, LXW_CHART_COLUMN);

        std::string cat_range = "='Summary'!$B$" + std::to_string((int)colourStart + 1) + ":$B$" + std::to_string((int)colourEnd + 1);
        std::string val_range = "='Summary'!$F$" + std::to_string((int)colourStart + 1) + ":$F$" + std::to_string((int)colourEnd + 1);

        chart_add_series(chart, cat_range.c_str(), val_range.c_str());
        chart_title_set_name(chart, "Peso (kg) per colore");
        chart_axis_set_name(chart->x_axis, "Colore");
        chart_axis_set_name(chart->y_axis, "kg");
        worksheet_insert_chart(wsSum, 1, 8, chart);
    }

    lxw_error err = workbook_close(workbook);
    if (err != LXW_NO_ERROR) throw std::runtime_error("Errore scrittura Excel (workbook_close).");
}

// ============================================================
// Helpers
// ============================================================
static std::vector<GcodeInfo> filter_by_month(const std::vector<GcodeInfo>& data, const std::string& yyyy_mm) {
    std::vector<GcodeInfo> out;
    out.reserve(data.size());
    for (const auto& x : data) {
        if (month_only_yyyy_mm(x.file_date) == yyyy_mm) out.push_back(x);
    }
    return out;
}

static std::string format_report_text(const fs::path& workFolder,
    const fs::path& exeDir,
    const AppConfig& cfg,
    bool onlyNew,
    bool monthly,
    const std::vector<GcodeInfo>& addedNow,
    size_t totalDbCount,
    const std::vector<fs::path>& createdFiles)
{
    std::ostringstream o;
    o << "Cartella G-code: " << workFolder.string() << "\r\n";
    o << "Cartella EXE:    " << exeDir.string() << "\r\n";
    o << "Costo:           " << cfg.cost_per_kg << " " << cfg.currency << "/kg\r\n";
    o << "Opzioni:         " << (onlyNew ? "[only-new] " : "") << (monthly ? "[monthly] " : "") << "\r\n\r\n";

    o << "Nuovi file aggiunti in questa esecuzione: " << addedNow.size() << "\r\n";
    o << "Totale file nel database: " << totalDbCount << "\r\n\r\n";

    if (!addedNow.empty()) {
        o << "Elenco nuovi file:\r\n";
        for (const auto& x : addedNow) {
            o << "- " << x.file_name << " | " << x.file_date << " | hash=" << x.content_hash << "\r\n";
        }
        o << "\r\n";
    }

    if (!createdFiles.empty()) {
        o << "File creati:\r\n";
        for (const auto& p : createdFiles) o << "- " << p.string() << "\r\n";
        o << "\r\n";
    }
    else {
        o << "Nessun file creato (es. --only-new e nessun nuovo file).\r\n\r\n";
    }

    o << "Suggerimenti:\r\n";
    o << "- Metti i .gcode in 'gcode_in'.\r\n";
    o << "- Trascina un .gcode sull'EXE per analizzare quel file.\r\n";
    return o.str();
}

// ============================================================
// Core program (logica) -> ritorna report testo + codice risultato
// ============================================================
static int run_core_program(const std::vector<std::wstring>& argvW,
    std::string& reportOut)
{
    // Flags
    bool onlyNew = false;
    bool monthly = false;

    for (size_t i = 1; i < argvW.size(); ++i) {
        std::wstring a = argvW[i];
        if (a == L"--only-new" || a == L"/only-new") onlyNew = true;
        if (a == L"--monthly" || a == L"/monthly")  monthly = true;
    }

    fs::path exeDir = get_exe_dir_w();
    AppConfig cfg = load_config(exeDir);

    // Input: cartella o file
    fs::path baseFolder = fs::current_path() / "gcode_in";
    ensureFolderExists(baseFolder);

    bool singleFileMode = false;
    fs::path targetFile;
    fs::path workFolder = baseFolder;

    // Primo argomento utile (non flag)
    for (size_t i = 1; i < argvW.size(); ++i) {
        std::wstring a = argvW[i];
        if (!a.empty() && (a[0] == L'-' || a[0] == L'/')) continue;

        fs::path arg = fs::path(a);
        std::error_code ec;

        if (fs::exists(arg, ec) && fs::is_regular_file(arg, ec)) {
            std::wstring ext = arg.extension().wstring();
            std::transform(ext.begin(), ext.end(), ext.begin(),
                [](wchar_t ch) { return (wchar_t)std::towlower(ch); });

            if (ext == L".gcode") {
                singleFileMode = true;
                targetFile = arg;
                workFolder = arg.parent_path();
            }
            else {
                workFolder = arg.parent_path();
            }
        }
        else if (fs::exists(arg, ec) && fs::is_directory(arg, ec)) {
            workFolder = arg;
        }
        break;
    }

    // Report root + DB
    fs::path reportRoot = workFolder / "Report";
    ensureFolderExists(reportRoot);

    fs::path dbp = db_path(reportRoot);
    std::vector<GcodeInfo> db = db_load(dbp);

    std::unordered_map<uint64_t, size_t> idx;
    idx.reserve(db.size() * 2 + 16);
    for (size_t i = 0; i < db.size(); ++i) idx[db[i].content_hash] = i;

    std::vector<GcodeInfo> addedNow;

    auto processOne = [&](const fs::path& p) {
        GcodeInfo info = parseGcode(p);
        if (info.content_hash == 0) return;
        if (idx.find(info.content_hash) != idx.end()) return;
        idx[info.content_hash] = db.size();
        db.push_back(info);
        addedNow.push_back(info);
        };

    if (singleFileMode) {
        processOne(targetFile);
    }
    else {
        std::error_code ec;
        for (const auto& entry : fs::recursive_directory_iterator(workFolder, ec)) {
            if (ec) break;
            if (!entry.is_regular_file()) continue;
            std::wstring ext = entry.path().extension().wstring();
            std::transform(ext.begin(), ext.end(), ext.begin(), ::towlower);
            if (ext == L".gcode") processOne(entry.path());
        }
    }

    db_save(dbp, db);

    if (db.empty()) {
        reportOut = "Nessun file presente nel database.\r\n";
        return 0;
    }

    const std::vector<GcodeInfo>& dailyDataRef = onlyNew ? addedNow : db;

    // VBA
    fs::path vbaBinPath = find_vba_bin(exeDir, workFolder);
    bool hasVba = (!vbaBinPath.empty() && fs::exists(vbaBinPath));

    std::vector<fs::path> createdFiles;

    // --- Giornaliero
    if (!(onlyNew && addedNow.empty())) {
        fs::path reportDay = reportRoot / now_date_folder();
        ensureFolderExists(reportDay);

        std::string stamp = now_timestamp_for_filename();
        fs::path excelOut = reportDay / ("filament_report_" + stamp + (hasVba ? ".xlsm" : ".xlsx"));

        try {
            write_excel(excelOut, dailyDataRef, hasVba ? vbaBinPath : fs::path{}, cfg);
            createdFiles.push_back(excelOut);
        }
        catch (...) {
            // Se fallisce Excel, continuiamo comunque (report lo segnala)
        }

        fs::path csvFiles = reportDay / "filament_report_files.csv";
        fs::path csvMaterials = reportDay / "filament_report_materials.csv";
        fs::path csvSummary = reportDay / "filament_report_summary.csv";

        export_csv_files(csvFiles, dailyDataRef, cfg);
        export_csv_materials(csvMaterials, dailyDataRef, cfg);

        Totals grand{};
        std::map<std::string, Totals> byColour;
        std::map<std::string, Totals> byDay;
        build_summary(dailyDataRef, grand, byColour, byDay);
        export_csv_summary(csvSummary, grand, byColour, byDay, cfg);

        createdFiles.push_back(csvFiles);
        createdFiles.push_back(csvMaterials);
        createdFiles.push_back(csvSummary);
    }

    // --- Mensile
    if (monthly) {
        std::string yyyy_mm = now_month_folder();
        std::vector<GcodeInfo> monthData = filter_by_month(onlyNew ? addedNow : db, yyyy_mm);

        if (!monthData.empty()) {
            fs::path monthlyRoot = reportRoot / "Monthly" / yyyy_mm;
            ensureFolderExists(monthlyRoot);

            std::string stamp = now_timestamp_for_filename();
            fs::path excelOut = monthlyRoot / ("filament_report_month_" + yyyy_mm + "_" + stamp + (hasVba ? ".xlsm" : ".xlsx"));

            try {
                write_excel(excelOut, monthData, hasVba ? vbaBinPath : fs::path{}, cfg);
                createdFiles.push_back(excelOut);
            }
            catch (...) {}

            fs::path csvFiles = monthlyRoot / "filament_report_files.csv";
            fs::path csvMaterials = monthlyRoot / "filament_report_materials.csv";
            fs::path csvSummary = monthlyRoot / "filament_report_summary.csv";

            export_csv_files(csvFiles, monthData, cfg);
            export_csv_materials(csvMaterials, monthData, cfg);

            Totals grand{};
            std::map<std::string, Totals> byColour;
            std::map<std::string, Totals> byDay;
            build_summary(monthData, grand, byColour, byDay);
            export_csv_summary(csvSummary, grand, byColour, byDay, cfg);

            createdFiles.push_back(csvFiles);
            createdFiles.push_back(csvMaterials);
            createdFiles.push_back(csvSummary);
        }
    }

    reportOut = format_report_text(workFolder, exeDir, cfg, onlyNew, monthly, addedNow, db.size(), createdFiles);
    return 0;
}

// ============================================================
// GUI
// ============================================================
static std::wstring utf8_to_wide(const std::string& s) {
    if (s.empty()) return L"";
    int n = MultiByteToWideChar(CP_UTF8, 0, s.c_str(), (int)s.size(), nullptr, 0);
    std::wstring w(n, 0);
    MultiByteToWideChar(CP_UTF8, 0, s.c_str(), (int)s.size(), w.data(), n);
    return w;
}





static void Layout(HWND hWnd) {
    RECT rc; GetClientRect(hWnd, &rc);
    int w = rc.right - rc.left;
    int h = rc.bottom - rc.top;

    const int pad = 10;
    const int btnH = 30;
    
    // Area in alto (2 righe testo + 1 riga bottoni)
    int y = pad;

    if (g_hLblFolder)  MoveWindow(g_hLblFolder, pad, y, w - 2 * pad, 20, TRUE);
    y += 20;

    if (g_hLblStatus)  MoveWindow(g_hLblStatus, pad, y, w - 2 * pad, 20, TRUE);
    y += 25;

    if (g_hBtnBrowse)  MoveWindow(g_hBtnBrowse, pad, y, 140, btnH, TRUE);
    if (g_hChkOnlyNew) MoveWindow(g_hChkOnlyNew, pad + 150, y + 5, 170, 20, TRUE);
    if (g_hChkMonthly) MoveWindow(g_hChkMonthly, pad + 330, y + 5, 120, 20, TRUE);

    // A destra: Apri report + Analizza
    if (g_hBtnRun)        MoveWindow(g_hBtnRun, w - pad - 140, y, 140, btnH, TRUE);
    if (g_hBtnOpenReport) MoveWindow(g_hBtnOpenReport, w - pad - 140 - 150, y, 140, btnH, TRUE);

    int progY = y + btnH + 6;
    if (g_hProgress) MoveWindow(g_hProgress, pad, progY, w - 2 * pad, 18, TRUE);
    if (g_hLblProgress) MoveWindow(g_hLblProgress, pad, progY + 20, w - 2 * pad, 18, TRUE);

    int editY = progY + 20 + 18 + pad;
    int editH = h - editY - pad - btnH - pad;
    if (editH < 50) editH = 50;

    if (g_hEdit) MoveWindow(g_hEdit, pad, editY, w - 2 * pad, editH, TRUE);

    // Pulsante chiudi in basso
    if (g_hBtnClose) MoveWindow(g_hBtnClose, w - pad - 120, h - pad - btnH, 120, btnH, TRUE);

    // Pulsanti in basso a sinistra
    const int btnW2 = 110;
    const int gap = 8;

    if (g_hBtnClear)   MoveWindow(g_hBtnClear, pad, h - pad - btnH, btnW2, btnH, TRUE);
    if (g_hBtnCopy)    MoveWindow(g_hBtnCopy, pad + btnW2 + gap, h - pad - btnH, btnW2, btnH, TRUE);
    if (g_hBtnSaveTxt) MoveWindow(g_hBtnSaveTxt, pad + 2 * (btnW2 + gap), h - pad - btnH, btnW2, btnH, TRUE);

    // Riga "Trova"
    int findY = editY - (18 + pad); // prima dell'edit
    // In alternativa: se preferisci, mettila subito sotto la progress label:
    findY = progY + 20 + 18 + 6;

    int findW = 260;
    int btnFindW = 80;

    if (g_hFindEdit) MoveWindow(g_hFindEdit, pad, findY, findW, 24, TRUE);
    if (g_hBtnFind)  MoveWindow(g_hBtnFind, pad + findW + 8, findY, btnFindW, 24, TRUE);

    // Sposta l'edit più in basso di una riga per fare spazio al trova:
    editY = findY + 24 + pad;
    editH = h - editY - pad - btnH - pad;
    if (editH < 50) editH = 50;
    if (g_hEdit) MoveWindow(g_hEdit, pad, editY, w - 2 * pad, editH, TRUE);

    if (g_hLblVersion) MoveWindow(g_hLblVersion, pad, h - pad - btnH - 20, 200, 18, TRUE);

}


// Selezione cartella (dialog Windows moderno)
static std::wstring pick_folder(HWND owner) {
    std::wstring result;

    IFileDialog* pfd = nullptr;
    HRESULT hr = CoCreateInstance(CLSID_FileOpenDialog, nullptr, CLSCTX_INPROC_SERVER, IID_PPV_ARGS(&pfd));
    if (FAILED(hr) || !pfd) return result;

    DWORD options = 0;
    pfd->GetOptions(&options);
    pfd->SetOptions(options | FOS_PICKFOLDERS | FOS_FORCEFILESYSTEM);

    hr = pfd->Show(owner);
    if (SUCCEEDED(hr)) {
        IShellItem* psi = nullptr;
        if (SUCCEEDED(pfd->GetResult(&psi)) && psi) {
            PWSTR pszPath = nullptr;
            if (SUCCEEDED(psi->GetDisplayName(SIGDN_FILESYSPATH, &pszPath)) && pszPath) {
                result = pszPath;
                CoTaskMemFree(pszPath);
            }
            psi->Release();
        }
    }
    pfd->Release();
    return result;
}

static void set_report_text(const std::wstring& w) {
    g_reportW = w;
    if (g_hEdit) SetWindowTextW(g_hEdit, g_reportW.c_str());
}
// Messaggio custom: il thread finisce e manda il report alla UI

static void start_analysis_async(HWND hWnd, std::vector<std::wstring> argsW) {
    HWND target = g_hMainWnd ? g_hMainWnd : hWnd;

    // Controllo "già in esecuzione" PRIMA di partire
    if (g_isRunning.exchange(true)) {
        MessageBoxW(target, L"Analisi già in corso. Attendi la fine.", L"Info", MB_OK | MB_ICONINFORMATION);
        return;
    }

    // Stato + disabilita controlli
    if (g_hLblStatus) SetWindowTextW(g_hLblStatus, L"Stato: Sto analizzando...");
    if (g_hBtnBrowse) EnableWindow(g_hBtnBrowse, FALSE);
    if (g_hBtnRun) EnableWindow(g_hBtnRun, FALSE);
    if (g_hBtnOpenReport) EnableWindow(g_hBtnOpenReport, FALSE);
    if (g_hChkOnlyNew) EnableWindow(g_hChkOnlyNew, FALSE);
    if (g_hChkMonthly) EnableWindow(g_hChkMonthly, FALSE);

    set_report_text(L"Analisi in corso...\r\n");

    // Thread unico
    std::thread([target, argsW = std::move(argsW)]() mutable {
        std::string report;

        PostMessageW(target, WM_APP_PROGRESS, 10, (LPARAM)L"Scansione file...");
        try {
            PostMessageW(target, WM_APP_PROGRESS, 40, (LPARAM)L"Analisi G-code...");
            run_core_program(argsW, report);
            PostMessageW(target, WM_APP_PROGRESS, 80, (LPARAM)L"Scrittura report...");
        }
        catch (const std::exception& e) {
            report = std::string("Errore: ") + e.what() + "\r\n";
        }
        catch (...) {
            report = "Errore sconosciuto.\r\n";
        }

        PostMessageW(target, WM_APP_PROGRESS, 100, (LPARAM)L"Completato");

        auto* heapStr = new std::string(std::move(report));
        PostMessageW(target, WM_APP_ANALYSIS_DONE, 0, (LPARAM)heapStr);
        }).detach();
}

static void set_folder_label() {
    std::wstring txt = L"Cartella: ";
    txt += (g_selectedFolder.empty() ? L"(default: gcode_in)" : g_selectedFolder);
    if (g_hLblFolder) SetWindowTextW(g_hLblFolder, txt.c_str());
}

static void set_status(const wchar_t* s) {
    if (g_hLblStatus) SetWindowTextW(g_hLblStatus, s);
}

static void set_controls_enabled(BOOL en) {
    EnableWindow(g_hBtnBrowse, en);
    EnableWindow(g_hBtnRun, en);
    EnableWindow(g_hBtnOpenReport, en);
    EnableWindow(g_hChkOnlyNew, en);
    EnableWindow(g_hChkMonthly, en);
}

static LRESULT CALLBACK WndProc(HWND hWnd, UINT msg, WPARAM wParam, LPARAM lParam) {
    switch (msg) {
    case WM_APP_ANALYSIS_DONE: {
        auto* heapStr = (std::string*)lParam;

        // aggiorna UI
        if (heapStr) {
            set_report_text(utf8_to_wide(*heapStr));
            g_findPos = 0;
            delete heapStr;
        }

        // riabilita controlli + stato
        if (g_hBtnBrowse) EnableWindow(g_hBtnBrowse, TRUE);
        if (g_hBtnRun) EnableWindow(g_hBtnRun, TRUE);
        if (g_hBtnOpenReport) EnableWindow(g_hBtnOpenReport, TRUE);
        if (g_hChkOnlyNew) EnableWindow(g_hChkOnlyNew, TRUE);
        if (g_hChkMonthly) EnableWindow(g_hChkMonthly, TRUE);

        if (g_hLblStatus) SetWindowTextW(g_hLblStatus, L"Stato: Pronto");

        g_isRunning = false;
        return 0;
    }
    case WM_APP_PROGRESS: {
        int percent = (int)wParam;
        const wchar_t* txt = (const wchar_t*)lParam;

        if (g_hProgress) {
            SendMessageW(g_hProgress, PBM_SETRANGE, 0, MAKELPARAM(0, 100));
            SendMessageW(g_hProgress, PBM_SETPOS, percent, 0);
        }
        if (g_hLblProgress && txt) {
            SetWindowTextW(g_hLblProgress, txt);
        }
        return 0;
    }

    case WM_DROPFILES: {
        HDROP hDrop = (HDROP)wParam;
        wchar_t path[MAX_PATH];

        if (DragQueryFileW(hDrop, 0, path, MAX_PATH)) {
            fs::path p(path);
            if (fs::exists(p)) {
                if (fs::is_directory(p)) {
                    g_selectedFolder = p.wstring();
                }
                else if (fs::is_regular_file(p)) {
                    std::wstring ext = p.extension().wstring();
                    std::transform(ext.begin(), ext.end(), ext.begin(),
                        [](wchar_t ch) { return (wchar_t)std::towlower(ch); });

                    if (ext == L".gcode") {
                        g_selectedFolder = p.parent_path().wstring();

                        // analizza direttamente quel file
                        std::vector<std::wstring> argsW;
                        argsW.push_back(L"LettoreFilamento.exe");
                        argsW.push_back(p.wstring()); // file .gcode

                        bool onlyNew = (SendMessageW(g_hChkOnlyNew, BM_GETCHECK, 0, 0) == BST_CHECKED);
                        bool monthly = (SendMessageW(g_hChkMonthly, BM_GETCHECK, 0, 0) == BST_CHECKED);
                        if (onlyNew) argsW.push_back(L"--only-new");
                        if (monthly) argsW.push_back(L"--monthly");

                        // Stato + disabilita (se hai le helper, altrimenti commenta queste 2 righe)
                        // set_status(L"Stato: Sto analizzando...");
                        // set_controls_enabled(FALSE);

                        save_settings();
                        start_analysis_async(hWnd, std::move(argsW));

                        // set_controls_enabled(TRUE);
                        // set_status(L"Stato: Pronto");
                    }
                }
            }
        }

        DragFinish(hDrop);
        return 0;
    }

    case WM_CREATE: {
        HFONT hFont = (HFONT)GetStockObject(DEFAULT_GUI_FONT);
               
        g_hLblFolder = CreateWindowExW(
            0, L"STATIC", L"",
            WS_CHILD | WS_VISIBLE,
            0, 0, 0, 0,
            hWnd, (HMENU)2001, g_hInst, nullptr);
        SendMessageW(g_hLblFolder, WM_SETFONT, (WPARAM)hFont, TRUE);

        g_hLblStatus = CreateWindowExW(
            0, L"STATIC", L"Stato: Pronto",
            WS_CHILD | WS_VISIBLE,
            0, 0, 0, 0,
            hWnd, (HMENU)2007, g_hInst, nullptr);
        SendMessageW(g_hLblStatus, WM_SETFONT, (WPARAM)hFont, TRUE);

        g_hBtnBrowse = CreateWindowExW(
            0, L"BUTTON", L"Scegli cartella...",
            WS_CHILD | WS_VISIBLE | BS_PUSHBUTTON,
            0, 0, 0, 0,
            hWnd, (HMENU)2002, g_hInst, nullptr);
        SendMessageW(g_hBtnBrowse, WM_SETFONT, (WPARAM)hFont, TRUE);

        g_hChkOnlyNew = CreateWindowExW(
            0, L"BUTTON", L"Solo nuovi",
            WS_CHILD | WS_VISIBLE | BS_AUTOCHECKBOX,
            0, 0, 0, 0,
            hWnd, (HMENU)2003, g_hInst, nullptr);
        SendMessageW(g_hChkOnlyNew, WM_SETFONT, (WPARAM)hFont, TRUE);

        g_hChkMonthly = CreateWindowExW(
            0, L"BUTTON", L"Mensile",
            WS_CHILD | WS_VISIBLE | BS_AUTOCHECKBOX,
            0, 0, 0, 0,
            hWnd, (HMENU)2004, g_hInst, nullptr);
        SendMessageW(g_hChkMonthly, WM_SETFONT, (WPARAM)hFont, TRUE);

        g_hBtnOpenReport = CreateWindowExW(
            0, L"BUTTON", L"Apri report",
            WS_CHILD | WS_VISIBLE | BS_PUSHBUTTON,
            0, 0, 0, 0,
            hWnd, (HMENU)2006, g_hInst, nullptr);
        SendMessageW(g_hBtnOpenReport, WM_SETFONT, (WPARAM)hFont, TRUE);

        g_hBtnRun = CreateWindowExW(
            0, L"BUTTON", L"Analizza",
            WS_CHILD | WS_VISIBLE | BS_PUSHBUTTON,
            0, 0, 0, 0,
            hWnd, (HMENU)2005, g_hInst, nullptr);
        SendMessageW(g_hBtnRun, WM_SETFONT, (WPARAM)hFont, TRUE);

        g_hEdit = CreateWindowExW(
            WS_EX_CLIENTEDGE, L"EDIT", L"",
            WS_CHILD | WS_VISIBLE | ES_MULTILINE | ES_AUTOVSCROLL | ES_READONLY | WS_VSCROLL,
            0, 0, 0, 0,
            hWnd, (HMENU)1001, g_hInst, nullptr);
        SendMessageW(g_hEdit, WM_SETFONT, (WPARAM)hFont, TRUE);
        SendMessageW(g_hEdit, EM_LIMITTEXT, (WPARAM)0, 0);
        SetWindowTextW(g_hEdit, g_reportW.c_str());

        g_hBtnClose = CreateWindowExW(
            0, L"BUTTON", L"Chiudi",
            WS_CHILD | WS_VISIBLE | BS_PUSHBUTTON,
            0, 0, 0, 0,
            hWnd, (HMENU)1002, g_hInst, nullptr);
        SendMessageW(g_hBtnClose, WM_SETFONT, (WPARAM)hFont, TRUE);
        
        g_hProgress = CreateWindowExW(
            0, PROGRESS_CLASSW, nullptr,
            WS_CHILD | WS_VISIBLE,
            0, 0, 0, 0,
            hWnd, (HMENU)2010, g_hInst, nullptr);

        g_hLblProgress = CreateWindowExW(
            0, L"STATIC", L"Pronto",
            WS_CHILD | WS_VISIBLE,
            0, 0, 0, 0,
            hWnd, (HMENU)2011, g_hInst, nullptr);

        SendMessageW(g_hLblProgress, WM_SETFONT, (WPARAM)hFont, TRUE);

        SendMessageW(g_hProgress, PBM_SETRANGE, 0, MAKELPARAM(0, 100));
        SendMessageW(g_hProgress, PBM_SETPOS, 0, 0);

        g_hBtnClear = CreateWindowExW(
            0, L"BUTTON", L"Pulisci",
            WS_CHILD | WS_VISIBLE | BS_PUSHBUTTON,
            0, 0, 0, 0,
            hWnd, (HMENU)2012, g_hInst, nullptr);
        SendMessageW(g_hBtnClear, WM_SETFONT, (WPARAM)hFont, TRUE);

        g_hBtnCopy = CreateWindowExW(
            0, L"BUTTON", L"Copia",
            WS_CHILD | WS_VISIBLE | BS_PUSHBUTTON,
            0, 0, 0, 0,
            hWnd, (HMENU)2013, g_hInst, nullptr);
        SendMessageW(g_hBtnCopy, WM_SETFONT, (WPARAM)hFont, TRUE);

        g_hBtnSaveTxt = CreateWindowExW(
            0, L"BUTTON", L"Salva TXT",
            WS_CHILD | WS_VISIBLE | BS_PUSHBUTTON,
            0, 0, 0, 0,
            hWnd, (HMENU)2014, g_hInst, nullptr);
        SendMessageW(g_hBtnSaveTxt, WM_SETFONT, (WPARAM)hFont, TRUE);

        g_hFindEdit = CreateWindowExW(
            WS_EX_CLIENTEDGE, L"EDIT", L"",
            WS_CHILD | WS_VISIBLE | ES_AUTOHSCROLL,
            0, 0, 0, 0,
            hWnd, (HMENU)2020, g_hInst, nullptr);
        SendMessageW(g_hFindEdit, WM_SETFONT, (WPARAM)hFont, TRUE);

        g_hBtnFind = CreateWindowExW(
            0, L"BUTTON", L"Trova",
            WS_CHILD | WS_VISIBLE | BS_PUSHBUTTON,
            0, 0, 0, 0,
            hWnd, (HMENU)2021, g_hInst, nullptr);
        SendMessageW(g_hBtnFind, WM_SETFONT, (WPARAM)hFont, TRUE);

        g_hLblVersion = CreateWindowExW(
            0, L"STATIC", APP_VERSION_STR,
            WS_CHILD | WS_VISIBLE,
            0, 0, 0, 0,
            hWnd, (HMENU)2030, g_hInst, nullptr);
        SendMessageW(g_hLblVersion, WM_SETFONT, (WPARAM)hFont, TRUE);


        load_settings();
        save_settings();


        DragAcceptFiles(hWnd, TRUE);

        Layout(hWnd);
        return 0;
    }

    case WM_SIZE:
        Layout(hWnd);
        return 0;

    

    case WM_COMMAND: {
        switch (LOWORD(wParam)) {

        case 1002: // Chiudi
            DestroyWindow(hWnd);
            return 0;

        case 2002: { // Scegli cartella...
            std::wstring p = pick_folder(hWnd);
            if (!p.empty()) {
                g_selectedFolder = p;
                set_folder_label();
                save_settings();
            }
            return 0;
        }

        case 2003: // Solo nuovi
        
        case 2004: // Mensile
            save_settings();
            return 0;


        

        case 2005: { // Analizza (async)
            bool onlyNew = (SendMessageW(g_hChkOnlyNew, BM_GETCHECK, 0, 0) == BST_CHECKED);
            bool monthly = (SendMessageW(g_hChkMonthly, BM_GETCHECK, 0, 0) == BST_CHECKED);

            std::vector<std::wstring> argsW;
            argsW.push_back(L"LettoreFilamento.exe");
            if (!g_selectedFolder.empty()) argsW.push_back(g_selectedFolder);
            if (onlyNew) argsW.push_back(L"--only-new");
            if (monthly) argsW.push_back(L"--monthly");

            save_settings();
            start_analysis_async(hWnd, std::move(argsW));   // <<< QUESTA DEVE ESSERCI

            return 0;
        }




        case 2006: { // Apri report (cartella corretta)
            fs::path folder = current_report_folder();
            ShellExecuteW(nullptr, L"open", folder.wstring().c_str(), nullptr, nullptr, SW_SHOWNORMAL);
            return 0;
        }

        case 2012: { // Pulisci
            set_report_text(L"");
            if (g_hLblStatus) SetWindowTextW(g_hLblStatus, L"Stato: Pronto");
            if (g_hLblProgress) SetWindowTextW(g_hLblProgress, L"Pronto");
            if (g_hProgress) SendMessageW(g_hProgress, PBM_SETPOS, 0, 0);
            return 0;
        }

        case 2013: { // Copia
            std::wstring txt = get_edit_text(g_hEdit);
            if (txt.empty()) {
                MessageBoxW(hWnd, L"Il report è vuoto.", L"Info", MB_OK | MB_ICONINFORMATION);
                return 0;
            }
            if (copy_to_clipboard(hWnd, txt))
                MessageBoxW(hWnd, L"Report copiato negli appunti.", L"OK", MB_OK | MB_ICONINFORMATION);
            else
                MessageBoxW(hWnd, L"Impossibile copiare negli appunti.", L"Errore", MB_OK | MB_ICONERROR);
            return 0;
        }

        case 2014: { // Salva TXT
            save_report_txt(hWnd);
            return 0;
        }

        case 2021: // Trova (bottone)
            do_find_next(hWnd);
            return 0;


        default:
            return 0;
        }
    }

    case WM_CLOSE:
        save_settings();
        DestroyWindow(hWnd);
        return 0;


    case WM_DESTROY:
        PostQuitMessage(0);
        return 0;
    
    }

    return DefWindowProcW(hWnd, msg, wParam, lParam);
}


// ============================================================
// WinMain (analizza subito e mostra report)
// ============================================================

int WINAPI wWinMain(_In_ HINSTANCE hInstance,
    _In_opt_ HINSTANCE hPrevInstance,
    _In_ PWSTR lpCmdLine,
    _In_ int nCmdShow)
{
    (void)hPrevInstance;
    (void)lpCmdLine;

    g_hInst = hInstance;

    // NECESSARIO per la finestra "Scegli cartella..."
    HRESULT hrCo = CoInitializeEx(nullptr, COINIT_APARTMENTTHREADED);
    if (FAILED(hrCo)) {
        MessageBoxW(nullptr, L"Errore inizializzazione COM (CoInitializeEx).", L"Errore", MB_OK | MB_ICONERROR);
        return 0;
    }

    // Prendo argv in wide
    int argc = 0;
    LPWSTR* argv = CommandLineToArgvW(GetCommandLineW(), &argc);
    std::vector<std::wstring> argsW;
    for (int i = 0; i < argc; ++i) argsW.push_back(argv[i]);
    LocalFree(argv);

    // Eseguo la logica e preparo report
    std::string report;
    run_core_program(argsW, report);
    g_reportW = utf8_to_wide(report);

    // Registro classe finestra
    const wchar_t* CLASS_NAME = L"LettoreFilamentoWnd";
    WNDCLASSW wc{};
    wc.lpfnWndProc = WndProc;
    wc.hInstance = hInstance;
    wc.lpszClassName = CLASS_NAME;
    wc.hCursor = LoadCursor(nullptr, IDC_ARROW);
    wc.hbrBackground = (HBRUSH)(COLOR_WINDOW + 1);
    wc.hIcon = LoadIconW(hInstance, MAKEINTRESOURCEW(IDI_ICON1));

    RegisterClassW(&wc);

    int winX = CW_USEDEFAULT, winY = CW_USEDEFAULT, winW = 900, winH = 550;

    std::wstring ini = settings_ini_path();
    int left = GetPrivateProfileIntW(L"Window", L"Left", -1, ini.c_str());
    int top = GetPrivateProfileIntW(L"Window", L"Top", -1, ini.c_str());
    int width = GetPrivateProfileIntW(L"Window", L"Width", -1, ini.c_str());
    int height = GetPrivateProfileIntW(L"Window", L"Height", -1, ini.c_str());

    if (left >= 0 && top >= 0 && width > 200 && height > 200) {
        winX = left;
        winY = top;
        winW = width;
        winH = height;
    }

    std::wstring title = std::wstring(APP_NAME) + L" - Report (" + APP_VERSION_STR + L")";

    HWND hWnd = CreateWindowExW(
        0, CLASS_NAME, title.c_str(),
        WS_OVERLAPPEDWINDOW,
        winX, winY, winW, winH,
        nullptr, nullptr, hInstance, nullptr);


    if (!hWnd) {
        CoUninitialize();
        return 0;
    }

    // Se la finestra finisce fuori schermo (monitor cambiato), riportala in default
    RECT wr{};
    if (GetWindowRect(hWnd, &wr)) {
        RECT wa{};
        SystemParametersInfoW(SPI_GETWORKAREA, 0, &wa, 0);

        bool off =
            (wr.right < wa.left + 50) || (wr.left > wa.right - 50) ||
            (wr.bottom < wa.top + 50) || (wr.top > wa.bottom - 50);

        if (off) {
            SetWindowPos(hWnd, nullptr, CW_USEDEFAULT, CW_USEDEFAULT, 900, 550,
                SWP_NOZORDER | SWP_NOACTIVATE);
        }
    }



    g_hMainWnd = hWnd;

    ShowWindow(hWnd, nCmdShow);
    UpdateWindow(hWnd);

    // Loop messaggi
    MSG msg;
    while (GetMessageW(&msg, nullptr, 0, 0)) {
        TranslateMessage(&msg);
        DispatchMessageW(&msg);
    }

    CoUninitialize();
    return 0;

#pragma warning(pop)

}