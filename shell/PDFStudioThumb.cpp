// Explorer thumbnail handler: hands the file to PDFStudio.exe --thumbnail and returns its bitmap.
#define UNICODE
#define _UNICODE
#include <windows.h>
#include <objidl.h>
#include <thumbcache.h>
#include <new>
#include <string>
#include <vector>

static const CLSID CLSID_Thumb = {0x6D0E5B7A, 0x3C1F, 0x4B8E, {0x9A, 0x52, 0x1F, 0x4C, 0x7E, 0x2B, 0x9D, 0x31}};
static HMODULE g_module;
static LONG g_refs;

static std::wstring TempName() {
    wchar_t dir[MAX_PATH], file[MAX_PATH];
    if (!GetTempPathW(MAX_PATH, dir) || !GetTempFileNameW(dir, L"pst", 0, file)) return L"";
    return file;
}

static bool SaveStream(IStream* stream, const std::wstring& path) {
    HANDLE file = CreateFileW(path.c_str(), GENERIC_WRITE, 0, nullptr, CREATE_ALWAYS, FILE_ATTRIBUTE_TEMPORARY, nullptr);
    if (file == INVALID_HANDLE_VALUE) return false;
    std::vector<BYTE> buffer(1 << 16);
    ULONGLONG total = 0;
    bool ok = true;
    for (;;) {
        ULONG got = 0;
        HRESULT hr = stream->Read(buffer.data(), (ULONG)buffer.size(), &got);
        if (FAILED(hr)) { ok = false; break; }
        if (!got) break;
        DWORD written = 0;
        total += got;
        if (total > 200ULL * 1024 * 1024 || !WriteFile(file, buffer.data(), got, &written, nullptr)) { ok = false; break; }
    }
    CloseHandle(file);
    return ok;
}

static bool RunApp(const std::wstring& in, const std::wstring& out, UINT size) {
    wchar_t dll[32768];
    DWORD length = GetModuleFileNameW(g_module, dll, 32768);
    if (!length || length == 32768) return false;
    std::wstring folder(dll, length);
    folder.resize(folder.find_last_of(L'\\'));
    std::wstring exe = folder + L"\\PDFStudio.exe";
    std::wstring command = L"\"" + exe + L"\" --thumbnail \"" + in + L"\" \"" + out + L"\" " + std::to_wstring(size);
    STARTUPINFOW startup = {sizeof(startup)};
    PROCESS_INFORMATION process = {};
    if (!CreateProcessW(exe.c_str(), &command[0], nullptr, nullptr, FALSE, CREATE_NO_WINDOW, nullptr, folder.c_str(),
                        &startup, &process)) return false;
    DWORD code = 1;
    if (WaitForSingleObject(process.hProcess, 25000) == WAIT_OBJECT_0) GetExitCodeProcess(process.hProcess, &code);
    else TerminateProcess(process.hProcess, 1);
    CloseHandle(process.hThread);
    CloseHandle(process.hProcess);
    return code == 0;
}

static HBITMAP LoadBitmapFile(const std::wstring& path) {
    HANDLE file = CreateFileW(path.c_str(), GENERIC_READ, FILE_SHARE_READ, nullptr, OPEN_EXISTING, 0, nullptr);
    if (file == INVALID_HANDLE_VALUE) return nullptr;
    char magic[4];
    int dim[2] = {0, 0};
    DWORD got = 0;
    HBITMAP bitmap = nullptr;
    if (ReadFile(file, magic, 4, &got, nullptr) && got == 4 && !memcmp(magic, "PSTH", 4) &&
        ReadFile(file, dim, 8, &got, nullptr) && got == 8 && dim[0] > 0 && dim[1] > 0 && dim[0] <= 1024 && dim[1] <= 1024) {
        BITMAPINFO info = {};
        info.bmiHeader = {sizeof(BITMAPINFOHEADER), dim[0], -dim[1], 1, 32, BI_RGB};
        void* bits = nullptr;
        bitmap = CreateDIBSection(nullptr, &info, DIB_RGB_COLORS, &bits, nullptr, 0);
        DWORD bytes = (DWORD)dim[0] * dim[1] * 4;
        if (bitmap && (!ReadFile(file, bits, bytes, &got, nullptr) || got != bytes)) {
            DeleteObject(bitmap);
            bitmap = nullptr;
        }
    }
    CloseHandle(file);
    return bitmap;
}

class Thumb : public IInitializeWithStream, public IThumbnailProvider {
    LONG refs = 1;
    IStream* source = nullptr;
    ~Thumb() { if (source) source->Release(); InterlockedDecrement(&g_refs); }
public:
    Thumb() { InterlockedIncrement(&g_refs); }
    IFACEMETHODIMP QueryInterface(REFIID riid, void** out) {
        if (riid == IID_IUnknown || riid == __uuidof(IInitializeWithStream)) *out = static_cast<IInitializeWithStream*>(this);
        else if (riid == __uuidof(IThumbnailProvider)) *out = static_cast<IThumbnailProvider*>(this);
        else { *out = nullptr; return E_NOINTERFACE; }
        AddRef();
        return S_OK;
    }
    IFACEMETHODIMP_(ULONG) AddRef() { return InterlockedIncrement(&refs); }
    IFACEMETHODIMP_(ULONG) Release() { LONG left = InterlockedDecrement(&refs); if (!left) delete this; return left; }
    IFACEMETHODIMP Initialize(IStream* stream, DWORD) {
        if (source) return HRESULT_FROM_WIN32(ERROR_ALREADY_INITIALIZED);
        if (!stream) return E_POINTER;
        source = stream;
        source->AddRef();
        return S_OK;
    }
    IFACEMETHODIMP GetThumbnail(UINT size, HBITMAP* bitmap, WTS_ALPHATYPE* alpha) {
        if (!bitmap || !alpha || !source) return E_UNEXPECTED;
        *bitmap = nullptr;
        try {
            std::wstring in = TempName(), out = TempName();
            if (!in.empty() && !out.empty() && SaveStream(source, in) && RunApp(in, out, size)) *bitmap = LoadBitmapFile(out);
            if (!in.empty()) DeleteFileW(in.c_str());
            if (!out.empty()) DeleteFileW(out.c_str());
        } catch (...) { return E_FAIL; }
        *alpha = WTSAT_RGB;
        return *bitmap ? S_OK : E_FAIL;
    }
};

class Factory : public IClassFactory {
public:
    IFACEMETHODIMP QueryInterface(REFIID riid, void** out) {
        if (riid == IID_IUnknown || riid == IID_IClassFactory) { *out = this; return S_OK; }
        *out = nullptr;
        return E_NOINTERFACE;
    }
    IFACEMETHODIMP_(ULONG) AddRef() { return 2; }
    IFACEMETHODIMP_(ULONG) Release() { return 1; }
    IFACEMETHODIMP CreateInstance(IUnknown* outer, REFIID riid, void** out) {
        if (outer) return CLASS_E_NOAGGREGATION;
        Thumb* thumb = new (std::nothrow) Thumb();
        if (!thumb) return E_OUTOFMEMORY;
        HRESULT hr = thumb->QueryInterface(riid, out);
        thumb->Release();
        return hr;
    }
    IFACEMETHODIMP LockServer(BOOL lock) { lock ? InterlockedIncrement(&g_refs) : InterlockedDecrement(&g_refs); return S_OK; }
};

extern "C" HRESULT WINAPI DllGetClassObject(REFCLSID clsid, REFIID riid, void** out) {
    static Factory factory;
    if (clsid != CLSID_Thumb) return CLASS_E_CLASSNOTAVAILABLE;
    return factory.QueryInterface(riid, out);
}
extern "C" HRESULT WINAPI DllCanUnloadNow() { return g_refs ? S_FALSE : S_OK; }
BOOL WINAPI DllMain(HINSTANCE instance, DWORD reason, LPVOID) {
    if (reason == DLL_PROCESS_ATTACH) { g_module = instance; DisableThreadLibraryCalls(instance); }
    return TRUE;
}
