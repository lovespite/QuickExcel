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
