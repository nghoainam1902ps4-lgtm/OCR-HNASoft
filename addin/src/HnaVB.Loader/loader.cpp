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

static HRESULT StartDomain(mscorlib::_AppDomain** out)
{
    typedef HRESULT(STDAPICALLTYPE * CreateInstanceFn)(REFCLSID, REFIID, LPVOID*);
    HMODULE shim = LoadLibraryExW(L"mscoree.dll", NULL, LOAD_LIBRARY_SEARCH_SYSTEM32);
    if (!shim) shim = LoadLibraryW(L"mscoree.dll");               // Windows 7 chưa có bản vá KB2533623
    if (!shim) return HRESULT_FROM_WIN32(GetLastError());
    CreateInstanceFn create = (CreateInstanceFn)GetProcAddress(shim, "CLRCreateInstance");
    if (!create) return HRESULT_FROM_WIN32(ERROR_PROC_NOT_FOUND);      // máy không có .NET 4

    ICLRMetaHostPtr meta;
    ICLRRuntimeInfoPtr info;
    ICorRuntimeHostPtr host;
    IUnknownPtr unkSetup, unkDomain;
    mscorlib::IAppDomainSetupPtr setup;
    HRESULT hr = create(CLSID_CLRMetaHost, __uuidof(ICLRMetaHost), (void**)&meta);
    if (SUCCEEDED(hr)) hr = meta->GetRuntime(L"v4.0.30319", __uuidof(ICLRRuntimeInfo), (void**)&info);
    if (SUCCEEDED(hr)) hr = info->GetInterface(CLSID_CorRuntimeHost, __uuidof(ICorRuntimeHost), (void**)&host);
    if (SUCCEEDED(hr)) hr = host->Start();
    if (SUCCEEDED(hr)) hr = host->CreateDomainSetup(&unkSetup);
    if (SUCCEEDED(hr)) hr = unkSetup->QueryInterface(__uuidof(mscorlib::IAppDomainSetup), (void**)&setup);
    if (FAILED(hr)) return hr;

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
    hr = host->CreateDomainEx(L"HNA Van ban", setup, NULL, &unkDomain);
    if (SUCCEEDED(hr)) hr = unkDomain->QueryInterface(__uuidof(mscorlib::_AppDomain), (void**)out);
    return hr;
}

static HRESULT CreateManaged(const wchar_t* type, REFIID riid, void** out)
{
    AcquireSRWLockExclusive(&g_lock);
    HRESULT hr = g_domain ? S_OK : StartDomain(&g_domain);
    ReleaseSRWLockExclusive(&g_lock);
    if (FAILED(hr)) return hr;
    mscorlib::_ObjectHandlePtr handle;
    hr = g_domain->CreateInstance(_bstr_t(ASSEMBLY), _bstr_t(type), &handle);
    if (FAILED(hr)) return hr;
    _variant_t obj;
    hr = handle->Unwrap(&obj);
    if (FAILED(hr)) return hr;
    if ((obj.vt != VT_DISPATCH && obj.vt != VT_UNKNOWN) || !obj.punkVal) return E_NOINTERFACE;
    return obj.punkVal->QueryInterface(riid, out);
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
        catch (const _com_error& e) { return e.Error(); }
        catch (...) { return E_UNEXPECTED; }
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
