#include <windows.h>
#include <msiquery.h>
#include <restartmanager.h>
#include <filesystem>
#include <stdexcept>
#include <string>
#include <vector>

namespace fs = std::filesystem;

static std::wstring property(MSIHANDLE install, const wchar_t* name)
{
    DWORD size = 0;
    wchar_t empty = 0;
    UINT result = MsiGetPropertyW(install, name, &empty, &size);
    if (result == ERROR_SUCCESS) return {};
    if (result != ERROR_MORE_DATA) throw std::runtime_error("property");
    std::wstring value(size + 1, 0);
    ++size;
    if (MsiGetPropertyW(install, name, value.data(), &size) != ERROR_SUCCESS) throw std::runtime_error("property");
    value.resize(size);
    return value;
}

static UINT error(MSIHANDLE install, const wchar_t* message)
{
    PMSIHANDLE record = MsiCreateRecord(0);
    MsiRecordSetStringW(record, 0, message);
    MsiProcessMessage(install, INSTALLMESSAGE_ERROR, record);
    return ERROR_INSTALL_FAILURE;
}

// Locate the stable Windows distribution, including custom installations on Path.
// Do not search the installer's working directory or use an MSI property as a command.
static fs::path findVSCode()
{
    std::vector<fs::path> candidates;
    for (auto hive : {HKEY_CURRENT_USER, HKEY_LOCAL_MACHINE}) {
        wchar_t value[32768];
        DWORD size = sizeof(value);
        if (RegGetValueW(hive, L"Software\\Microsoft\\Windows\\CurrentVersion\\App Paths\\Code.exe",
            nullptr, RRF_RT_REG_SZ, nullptr, value, &size) == ERROR_SUCCESS)
            candidates.push_back(fs::path(value).parent_path() / L"bin");
    }
    for (auto folder : {L"%LOCALAPPDATA%\\Programs\\Microsoft VS Code\\bin",
                        L"%ProgramFiles%\\Microsoft VS Code\\bin", L"%ProgramFiles(x86)%\\Microsoft VS Code\\bin"}) {
        wchar_t value[32768];
        DWORD n = ExpandEnvironmentStringsW(folder, value, _countof(value));
        if (n && n <= _countof(value)) candidates.emplace_back(value);
    }
    if (const auto raw = _wgetenv(L"PATH")) {
        std::wstring paths(raw);
        for (size_t i = 0; i < paths.size();) {
            auto end = paths.find(L';', i);
            candidates.emplace_back(paths.substr(i, end - i));
            if (end == std::wstring::npos) break;
            i = end + 1;
        }
    }
    for (auto bin : candidates) {
        std::error_code ec;
        if (!bin.is_absolute() || bin.root_name().native().size() != 2) continue;
        if (!bin.has_filename()) bin = bin.parent_path();
        if (fs::is_regular_file(bin / L"code.cmd", ec) &&
            fs::is_regular_file(bin.parent_path() / L"Code.exe", ec)) return bin / L"code.cmd";
    }
    return {};
}

static bool installVSIX(const fs::path& code, const fs::path& vsix)
{
    // code.cmd selects the correct versioned VS Code CLI. Disable AutoRun and
    // delayed expansion and refuse paths subject to command expansion.
    for (const auto& file : {code, vsix})
        if (file.native().find_first_of(L"\"%!\r\n") != std::wstring::npos) return false;
    wchar_t system[MAX_PATH];
    auto n = GetSystemDirectoryW(system, _countof(system));
    if (!n || n >= _countof(system)) return false;
    const auto cmd = fs::path(system) / L"cmd.exe";
    std::wstring args = L"cmd.exe /d /v:off /s /c \"\"" + code.native() +
        L"\" --install-extension \"" + vsix.native() + L"\"\"";
    STARTUPINFOW startup{sizeof(startup)};
    PROCESS_INFORMATION process{};
    if (!CreateProcessW(cmd.c_str(), args.data(), nullptr, nullptr, FALSE, CREATE_NO_WINDOW,
        nullptr, system, &startup, &process)) return false;
    DWORD status = 1;
    bool ok = WaitForSingleObject(process.hProcess, 60000) == WAIT_OBJECT_0 &&
        GetExitCodeProcess(process.hProcess, &status) && status == 0;
    CloseHandle(process.hThread);
    CloseHandle(process.hProcess);
    return ok;
}

// UI only, after the MSI transaction commits. The extension belongs to the
// user's editor profile. Never run an editor installation elevated or on rollback.
extern "C" __declspec(dllexport) UINT __stdcall OfferVSCode(MSIHANDLE install)
{
    try {
        if (MsiQueryFeatureStateW(property(install, L"ProductCode").c_str(), L"Cli") != INSTALLSTATE_LOCAL)
            return ERROR_SUCCESS;
        const auto vsix = fs::path(property(install, L"INSTALLFOLDER")) / L"bin" / L"quickexcel-scripts.vsix";
        if (!vsix.is_absolute() || !fs::is_regular_file(vsix)) return ERROR_SUCCESS;
        auto code = findVSCode();
        if (code.empty()) return ERROR_SUCCESS;
        const auto owner = GetActiveWindow();
        const auto prompt = L"检测到 Visual Studio Code。\n" + code.native() +
            L"\n\n是否为当前用户安装或更新 QuickExcel Scripts 扩展？\n扩展提供脚本补全和 CLI 运行命令，可在 VS Code 中单独卸载。";
        if (MessageBoxW(owner, prompt.c_str(), L"QuickExcel", MB_YESNO | MB_DEFBUTTON2 | MB_ICONQUESTION) != IDYES)
            return ERROR_SUCCESS;
        TOKEN_ELEVATION elevation{};
        DWORD bytes = 0;
        if (!GetTokenInformation(GetCurrentProcessToken(), TokenElevation, &elevation, sizeof(elevation), &bytes) ||
            elevation.TokenIsElevated || !installVSIX(code, vsix)) {
            const auto message = L"QuickExcel CLI 已安装。未能确认扩展安装成功，请在普通用户的 VS Code 中选择“从 VSIX 安装”。\n" + vsix.native();
            MessageBoxW(owner, message.c_str(), L"QuickExcel", MB_OK | MB_ICONWARNING);
        }
    } catch (...) {
        MessageBoxW(GetActiveWindow(), L"CLI 已安装。可在 VS Code 中从 QuickExcel 安装目录的 bin\\quickexcel-scripts.vsix 安装扩展。",
            L"QuickExcel", MB_OK | MB_ICONWARNING);
    }
    return ERROR_SUCCESS;
}

static std::wstring userPath(MSIHANDLE install)
{
    PMSIHANDLE db = MsiGetActiveDatabase(install);
    PMSIHANDLE view, row;
    if (MsiDatabaseOpenViewW(db, L"SELECT `Name` FROM `Environment` WHERE `Environment` = 'UserCliPath'", &view) != ERROR_SUCCESS ||
        MsiViewExecute(view, 0) != ERROR_SUCCESS || MsiViewFetch(view, &row) != ERROR_SUCCESS)
        throw std::runtime_error("environment table");
    wchar_t field[256]{};
    DWORD length = _countof(field);
    if (MsiRecordGetStringW(row, 1, field, &length) != ERROR_SUCCESS) throw std::runtime_error("environment name");
    const auto name = field + wcsspn(field, L"=+-!*");
    DWORD bytes = 0;
    constexpr DWORD flags = RRF_RT_REG_SZ | RRF_RT_REG_EXPAND_SZ | RRF_NOEXPAND;
    LONG status = RegGetValueW(HKEY_CURRENT_USER, L"Environment", name, flags, nullptr, nullptr, &bytes);
    if (status == ERROR_FILE_NOT_FOUND) return {};
    if (status != ERROR_SUCCESS) throw std::runtime_error("Path");
    std::vector<wchar_t> data(bytes / sizeof(wchar_t) + 1);
    if (RegGetValueW(HKEY_CURRENT_USER, L"Environment", name, flags, nullptr, data.data(), &bytes) != ERROR_SUCCESS)
        throw std::runtime_error("Path");
    return data.data();
}

static bool sameDirectory(std::wstring item, const fs::path& directory)
{
    if (item.size() > 1 && item.front() == L'"' && item.back() == L'"') item = item.substr(1, item.size() - 2);
    DWORD size = ExpandEnvironmentStringsW(item.c_str(), nullptr, 0);
    if (!size) throw std::runtime_error("environment");
    std::vector<wchar_t> expanded(size);
    if (ExpandEnvironmentStringsW(item.c_str(), expanded.data(), size) != size) throw std::runtime_error("environment");
    fs::path path(expanded.data());
    if (!path.is_absolute()) return false;
    path = path.lexically_normal();
    if (!path.has_filename()) path = path.parent_path();
    std::error_code ignored;
    return _wcsicmp(path.c_str(), directory.c_str()) == 0 || fs::equivalent(path, directory, ignored);
}

// Read-only action. MSI's Environment/Registry tables own writes and rollback.
extern "C" __declspec(dllexport) UINT __stdcall CheckUserPath(MSIHANDLE install)
{
    try {
        fs::path folder = property(install, L"INSTALLFOLDER");
        if (folder.empty()) folder = fs::path(property(install, L"LocalAppDataFolder")) / L"Programs" / L"QuickExcel";
        bool alreadyPresent = false;
        const auto path = userPath(install);
        size_t begin = 0;
        while (begin < path.size()) {
            const auto end = path.find(L';', begin);
            if (sameDirectory(path.substr(begin, end - begin), folder / L"bin")) { alreadyPresent = true; break; }
            if (end == std::wstring::npos) break;
            begin = end + 1;
        }
        bool own = !alreadyPresent || !property(install, L"OWNEDPATH").empty();
        return MsiSetPropertyW(install, L"ADDCLIPATH", own ? L"1" : L"");
    } catch (...) { return error(install, L"QuickExcel could not read the current user's Path."); }
}

extern "C" __declspec(dllexport) UINT __stdcall CheckRunning(MSIHANDLE install)
{
    try {
        fs::path folder = property(install, L"INSTALLFOLDER");
        std::vector<std::wstring> files;
        for (auto name : {L"quickxl.exe", L"bin\\quickxl-cli.exe", L"QuickExcel.Avalonia.dll", L"ScriptWorker\\QuickExcel.ScriptWorker.exe"})
            if (fs::exists(folder / name)) files.push_back((folder / name).wstring());
        if (files.empty()) return ERROR_SUCCESS;
        DWORD session;
        wchar_t key[CCH_RM_SESSION_KEY + 1]{};
        if (RmStartSession(&session, 0, key) != ERROR_SUCCESS) throw std::runtime_error("session");
        struct EndSession { DWORD session; ~EndSession() { RmEndSession(session); } } end{session};
        std::vector<LPCWSTR> names;
        for (auto& file : files) names.push_back(file.c_str());
        if (RmRegisterResources(session, static_cast<UINT>(names.size()), names.data(), 0, nullptr, 0, nullptr) != ERROR_SUCCESS)
            throw std::runtime_error("resources");
        UINT needed = 0, count = 0;
        DWORD reason = 0;
        DWORD status = RmGetList(session, &needed, &count, nullptr, &reason);
        if (status == ERROR_MORE_DATA || needed != 0)
            return error(install, L"QuickExcel files are in use. Save your work, close QuickExcel and wait for CLI tasks to finish, then retry.");
        if (status != ERROR_SUCCESS) throw std::runtime_error("process list");
        return ERROR_SUCCESS;
    } catch (...) { return error(install, L"QuickExcel could not verify that the installed files are available."); }
}
