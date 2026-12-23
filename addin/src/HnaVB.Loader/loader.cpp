// Bộ nạp của add-in Word «HNA Văn bản» (HnaVB.Loader32.dll / HnaVB.Loader64.dll).
// Word nạp DLL này thay cho mscoree.dll – tệp mọi add-in .NET dùng chung. Nhờ vậy add-in có tên tệp riêng (Word chặn add-in
// theo tên tệp: add-in .NET khác bị chặn không kéo theo add-in này) và vùng chạy .NET (AppDomain) riêng.
#include <windows.h>
#include <new>
#include <metahost.h>
#include <mscoree.h>
#include <comdef.h>
#import <mscorlib.tlb> raw_interfaces_only auto_rename rename("ReportEvent", "ClrReportEvent")

_COM_SMARTPTR_TYPEDEF(ICLRMetaHost, __uuidof(ICLRMetaHost));
_COM_SMARTPTR_TYPEDEF(ICLRRuntimeInfo, __uuidof(ICLRRuntimeInfo));
_COM_SMARTPTR_TYPEDEF(ICorRuntimeHost, __uuidof(ICorRuntimeHost));

static const CLSID CLSID_Addin = {0x2767BC02, 0xF68C, 0x4A6B, {0xAD, 0x04, 0xAB, 0x4E, 0x36, 0xB9, 0x42, 0x31}};
static const CLSID CLSID_Pane = {0x1B9A6C97, 0xEFCB, 0x4AED, {0x83, 0x24, 0xBD, 0x4D, 0x65, 0x08, 0x31, 0xFE}};
static const wchar_t* ASSEMBLY = L"HnaVB.Addin";

static HMODULE g_module;
static SRWLOCK g_lock = SRWLOCK_INIT;
static mscorlib::_AppDomain* g_domain;   // dùng chung cho add-in và bảng điều khiển, sống tới khi Word thoát

// Nạp hỏng (DLL bị trình diệt virus cách ly, AppLocker chặn, thiếu tệp, .NET không khởi động...) thì Word chỉ lặng lẽ tắt add-in:
// ghi một dòng vào %APPDATA%\HnaVB\loader.log (UTF-8) cho người hỗ trợ xem – giờ, bước hỏng, mã lỗi, số bit của Word, thư mục của
// bộ nạp và (clr: lỗi do .NET báo) nội dung ngoại lệ. Nạp được thì không ghi gì. Không ném lỗi, không hiện gì; mỗi dòng là một lần
// ghi nối đuôi, không dùng biến chung nên không cần khóa. Tệp quá 64 KB thì ghi lại từ đầu. Trả về chính hr.
static HRESULT GhiLoi(const wchar_t* buoc, const wchar_t* type, HRESULT hr, bool clr = false) noexcept
{
    wchar_t tep[MAX_PATH + 32], dir[MAX_PATH * 4], dong[1024];
    char utf8[ARRAYSIZE(dong) * 3];
    BSTR moTa = NULL;
    IErrorInfo* ei = NULL;
    if (clr && GetErrorInfo(0, &ei) == S_OK && ei)
    {
        // ngoại lệ của .NET: lấy cả tên lớp và lỗi gốc bên trong (ToString), không được thì lấy lời báo; gom về một dòng
        mscorlib::_Exception* ex = NULL;
        if (SUCCEEDED(ei->QueryInterface(__uuidof(mscorlib::_Exception), (void**)&ex)) && ex) { ex->get_ToString(&moTa); ex->Release(); }
        if (!moTa) ei->GetDescription(&moTa);
        SetErrorInfo(0, ei);          // trả lại nguyên cho Word
        ei->Release();
        wchar_t* q = moTa;
        for (wchar_t* p = moTa; p && *p; p++)
        {
            wchar_t c = *p < L' ' ? L' ' : *p;
            if (c != L' ' || (q > moTa && q[-1] != L' ')) *q++ = c;
        }
        if (q) *q = 0;
    }
    DWORD n = GetModuleFileNameW(g_module, dir, ARRAYSIZE(dir));
    wchar_t* slash = n > 0 && n < ARRAYSIZE(dir) ? wcsrchr(dir, L'\\') : NULL;
    if (slash) *slash = 0; else wcscpy_s(dir, L"?");
    SYSTEMTIME t;
    GetLocalTime(&t);
    _snwprintf_s(dong, ARRAYSIZE(dong) - 2, _TRUNCATE, L"%04u-%02u-%02u %02u:%02u:%02u | %s%s%s | 0x%08lX | %u-bit | %s%s%s",
        t.wYear, t.wMonth, t.wDay, t.wHour, t.wMinute, t.wSecond, buoc, type ? L" " : L"", type ? type : L"", (unsigned long)hr,
        (unsigned)sizeof(void*) * 8, dir, moTa ? L" | " : L"", moTa ? moTa : L"");
    SysFreeString(moTa);
    wcscat_s(dong, L"\r\n");
    int k = WideCharToMultiByte(CP_UTF8, 0, dong, -1, utf8, sizeof(utf8), NULL, NULL);
    n = GetEnvironmentVariableW(L"APPDATA", tep, MAX_PATH);
    if (k <= 1 || n == 0 || n >= MAX_PATH) return hr;
    wcscat_s(tep, L"\\HnaVB");
    CreateDirectoryW(tep, NULL);
    wcscat_s(tep, L"\\loader.log");
    WIN32_FILE_ATTRIBUTE_DATA a;
    bool dai = GetFileAttributesExW(tep, GetFileExInfoStandard, &a) && (a.nFileSizeHigh || a.nFileSizeLow > 64 * 1024);
    HANDLE f = CreateFileW(tep, FILE_APPEND_DATA, FILE_SHARE_READ | FILE_SHARE_WRITE, NULL, dai ? CREATE_ALWAYS : OPEN_ALWAYS, FILE_ATTRIBUTE_NORMAL, NULL);
    if (f == INVALID_HANDLE_VALUE) return hr;
    WriteFile(f, utf8, (DWORD)(k - 1), &n, NULL);
    CloseHandle(f);
    return hr;
}

// buoc: tên bước đang làm, để ghi vào loader.log khi hỏng
static HRESULT StartDomain(mscorlib::_AppDomain** out, const wchar_t*& buoc)
{
    typedef HRESULT(STDAPICALLTYPE * CreateInstanceFn)(REFCLSID, REFIID, LPVOID*);
    buoc = L"LoadLibrary(mscoree.dll)";
    HMODULE shim = LoadLibraryExW(L"mscoree.dll", NULL, LOAD_LIBRARY_SEARCH_SYSTEM32);
    if (!shim) shim = LoadLibraryW(L"mscoree.dll");               // Windows 7 chưa có bản vá KB2533623
    if (!shim) return HRESULT_FROM_WIN32(GetLastError());
    buoc = L"GetProcAddress(CLRCreateInstance)";
    CreateInstanceFn create = (CreateInstanceFn)GetProcAddress(shim, "CLRCreateInstance");
    if (!create) return HRESULT_FROM_WIN32(ERROR_PROC_NOT_FOUND);      // máy không có .NET 4

    ICLRMetaHostPtr meta;
    ICLRRuntimeInfoPtr info;
    ICorRuntimeHostPtr host;
    IUnknownPtr unkSetup, unkDomain;
    mscorlib::IAppDomainSetupPtr setup;
    buoc = L"CLRCreateInstance";
    HRESULT hr = create(CLSID_CLRMetaHost, __uuidof(ICLRMetaHost), (void**)&meta);
    if (SUCCEEDED(hr)) hr = (buoc = L"GetRuntime(v4.0.30319)", meta->GetRuntime(L"v4.0.30319", __uuidof(ICLRRuntimeInfo), (void**)&info));
    if (SUCCEEDED(hr)) hr = (buoc = L"GetInterface(CorRuntimeHost)", info->GetInterface(CLSID_CorRuntimeHost, __uuidof(ICorRuntimeHost), (void**)&host));
    if (SUCCEEDED(hr)) hr = (buoc = L"Start", host->Start());
    if (SUCCEEDED(hr)) hr = (buoc = L"CreateDomainSetup", host->CreateDomainSetup(&unkSetup));
    if (SUCCEEDED(hr)) hr = (buoc = L"QueryInterface(IAppDomainSetup)", unkSetup->QueryInterface(__uuidof(mscorlib::IAppDomainSetup), (void**)&setup));
    if (FAILED(hr)) return hr;

    buoc = L"GetModuleFileName";
    wchar_t dir[MAX_PATH * 4];
    DWORD n = GetModuleFileNameW(g_module, dir, ARRAYSIZE(dir));
    if (n == 0 || n >= ARRAYSIZE(dir)) return E_FAIL;
    wchar_t* slash = wcsrchr(dir, L'\\');
    if (!slash) return E_FAIL;
    *slash = 0;
    // Các DLL nằm trong <thư mục cài>\Thu_vien: gốc của AppDomain là thư mục cài, .NET tìm DLL trong Thu_vien.
    slash = wcsrchr(dir, L'\\');
    if (slash && _wcsicmp(slash + 1, L"Thu_vien") == 0)
    {
        *slash = 0;
        setup->put_PrivateBinPath(_bstr_t(L"Thu_vien"));
    }
    setup->put_ApplicationBase(_bstr_t(dir));
    setup->put_ApplicationName(_bstr_t(L"HNA Van ban"));
    buoc = L"CreateDomainEx";
    hr = host->CreateDomainEx(L"HNA Van ban", setup, NULL, &unkDomain);
    if (SUCCEEDED(hr)) hr = (buoc = L"QueryInterface(_AppDomain)", unkDomain->QueryInterface(__uuidof(mscorlib::_AppDomain), (void**)out));
    return hr;
}

static HRESULT CreateManaged(const wchar_t* type, REFIID riid, void** out)
{
    const wchar_t* buoc = L"";
    AcquireSRWLockExclusive(&g_lock);
    HRESULT hr = g_domain ? S_OK : StartDomain(&g_domain, buoc);
    ReleaseSRWLockExclusive(&g_lock);
    if (FAILED(hr)) return GhiLoi(buoc, NULL, hr);
    mscorlib::_ObjectHandlePtr handle;
    hr = g_domain->CreateInstance(_bstr_t(ASSEMBLY), _bstr_t(type), &handle);
    if (FAILED(hr)) return GhiLoi(L"CreateInstance", type, hr, true);
    _variant_t obj;
    hr = handle->Unwrap(&obj);
    if (FAILED(hr)) return GhiLoi(L"Unwrap", type, hr, true);
    if ((obj.vt != VT_DISPATCH && obj.vt != VT_UNKNOWN) || !obj.punkVal) return GhiLoi(L"Unwrap", type, E_NOINTERFACE);
    hr = obj.punkVal->QueryInterface(riid, out);
    return FAILED(hr) ? GhiLoi(L"QueryInterface", type, hr) : hr;
}

class Factory : public IClassFactory
{
    LONG refs;
    const wchar_t* type;
public:
    Factory(const wchar_t* t) : refs(1), type(t) {}
    STDMETHODIMP QueryInterface(REFIID riid, void** p)
    {
        if (!p) return E_POINTER;
        *p = NULL;
        if (riid != IID_IUnknown && riid != IID_IClassFactory) return E_NOINTERFACE;
        *p = static_cast<IClassFactory*>(this);
        AddRef();
        return S_OK;
    }
    STDMETHODIMP_(ULONG) AddRef() { return InterlockedIncrement(&refs); }
    STDMETHODIMP_(ULONG) Release() { LONG r = InterlockedDecrement(&refs); if (!r) delete this; return r; }
    STDMETHODIMP CreateInstance(IUnknown* outer, REFIID riid, void** p)
    {
        if (!p) return E_POINTER;
        *p = NULL;
        if (outer) return CLASS_E_NOAGGREGATION;
        try { return CreateManaged(type, riid, p); }
        catch (const _com_error& e) { return GhiLoi(L"_com_error", type, e.Error()); }
        catch (...) { return GhiLoi(L"exception", type, E_UNEXPECTED); }
    }
    STDMETHODIMP LockServer(BOOL) { return S_OK; }
};

STDAPI DllGetClassObject(REFCLSID clsid, REFIID riid, LPVOID* p)
{
    if (!p) return E_POINTER;
    *p = NULL;
    const wchar_t* type = clsid == CLSID_Addin ? L"HnaVB.Addin.Connect" : clsid == CLSID_Pane ? L"HnaVB.Addin.TaskPaneControl" : NULL;
    if (!type) return CLASS_E_CLASSNOTAVAILABLE;
    Factory* f = new (std::nothrow) Factory(type);
    if (!f) return E_OUTOFMEMORY;
    HRESULT hr = f->QueryInterface(riid, p);
    f->Release();
    return hr;
}

STDAPI DllCanUnloadNow() { return S_FALSE; }     // .NET không gỡ khỏi tiến trình được

BOOL APIENTRY DllMain(HMODULE m, DWORD reason, LPVOID)
{
    if (reason == DLL_PROCESS_ATTACH) { g_module = m; DisableThreadLibraryCalls(m); }
    return TRUE;
}
