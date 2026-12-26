#include <wchar.h>
#include <windows.h>
#include <shlobj.h>
#include <shobjidl.h>
#include <shlwapi.h>
static const GUID id={0x5df75292,0xa58a,0x4844,{0x92,0xbf,0xc7,0xc4,0x41,0xda,0x9f,0x28}};
static LONG refs;
static LPWSTR selected(IShellItemArray* a,DWORD i){
 DWORD n=0; IShellItem* item=nullptr; LPWSTR p=nullptr;
 if(a && SUCCEEDED(a->GetCount(&n)) && i<n && SUCCEEDED(a->GetItemAt(i,&item))){
 item->GetDisplayName(SIGDN_FILESYSPATH,&p); item->Release();
 if(p){
 auto e=PathFindExtensionW(p);
 const wchar_t* extensions[]={L".pdf",L".doc",L".docx",L".odt",L".txt",L".rtf"};
 for(auto x:extensions)if(!lstrcmpiW(e,x))return p;
 CoTaskMemFree(p);
 }}
 return nullptr;
}
static bool location(wchar_t* buf,const wchar_t* tail){
 if(FAILED(SHGetFolderPathW(nullptr,CSIDL_LOCAL_APPDATA,nullptr,0,buf)))return false;
 return PathAppendW(buf,tail);
}
struct Menu: IExplorerCommand,IClassFactory{
 HRESULT STDMETHODCALLTYPE QueryInterface(REFIID riid,void** out) override{
 *out=nullptr;
 if(riid==IID_IUnknown||riid==IID_IExplorerCommand)*out=static_cast<IExplorerCommand*>(this);
 else if(riid==IID_IClassFactory)*out=static_cast<IClassFactory*>(this);
 else return E_NOINTERFACE;
 AddRef();return S_OK;
 }
 ULONG STDMETHODCALLTYPE AddRef() override{return InterlockedIncrement(&refs);}
 ULONG STDMETHODCALLTYPE Release() override{return InterlockedDecrement(&refs);}
 HRESULT STDMETHODCALLTYPE CreateInstance(IUnknown* outer,REFIID r,void** o) override{return outer?CLASS_E_NOAGGREGATION:QueryInterface(r,o);}
 HRESULT STDMETHODCALLTYPE LockServer(BOOL lock) override{if(lock)AddRef();else Release();return S_OK;}
 HRESULT STDMETHODCALLTYPE GetTitle(IShellItemArray* a,LPWSTR* v) override{DWORD n=0;if(a)a->GetCount(&n);return SHStrDupW(n>1?L"Merge to PDF":L"Convert",v);}
 HRESULT STDMETHODCALLTYPE GetIcon(IShellItemArray*,LPWSTR* v) override{wchar_t icon[MAX_PATH];return location(icon,LR"(OrbitDesktop\Menu\Orbit.ico)")?SHStrDupW(icon,v):E_FAIL;}
 HRESULT STDMETHODCALLTYPE GetToolTip(IShellItemArray*,LPWSTR* v) override{return SHStrDupW(L"Choose a document format",v);}
 HRESULT STDMETHODCALLTYPE GetCanonicalName(GUID* v) override{*v=id;return S_OK;}
 HRESULT STDMETHODCALLTYPE GetState(IShellItemArray* a,BOOL,EXPCMDSTATE* s) override{*s=ECS_HIDDEN; DWORD n=0;
 if(!a||FAILED(a->GetCount(&n))||!n)return S_OK;
 size_t len=512;
 for(DWORD i=0;i<n;i++){auto p=selected(a,i);if(!p)return S_OK;len+=wcslen(p)+3;CoTaskMemFree(p);if(len>=32767)return S_OK;}
 *s=ECS_ENABLED;return S_OK;}
 HRESULT STDMETHODCALLTYPE Invoke(IShellItemArray* a,IBindCtx*) override{
 DWORD n=0;if(!a||FAILED(a->GetCount(&n))||!n)return E_INVALIDARG;
 wchar_t cmd[32768];
 wchar_t app[MAX_PATH];if(!location(app,LR"(OrbitDesktop\Menu\Orbit.exe)"))return E_FAIL;
 wcscpy(cmd,L"\"");wcscat(cmd,app);wcscat(cmd,L"\"");
 for(DWORD i=0;i<n;i++){
 auto p=selected(a,i);if(!p)return E_INVALIDARG;
 if(wcslen(cmd)+wcslen(p)+3>=32767){CoTaskMemFree(p);return E_FAIL;}
 wcscat(cmd,L" \"");wcscat(cmd,p);wcscat(cmd,L"\"");CoTaskMemFree(p);}
 STARTUPINFOW si={sizeof(si)}; PROCESS_INFORMATION pi={};
 if(!CreateProcessW(app,cmd,nullptr,nullptr,FALSE,0,nullptr,nullptr,&si,&pi))return HRESULT_FROM_WIN32(GetLastError());
 CloseHandle(pi.hThread);CloseHandle(pi.hProcess);return S_OK;
 }
 HRESULT STDMETHODCALLTYPE GetFlags(EXPCMDFLAGS* f) override{*f=ECF_DEFAULT;return S_OK;}
 HRESULT STDMETHODCALLTYPE EnumSubCommands(IEnumExplorerCommand** v) override{*v=nullptr;return E_NOTIMPL;}
};
static Menu menu;
extern "C" __declspec(dllexport) HRESULT WINAPI DllGetClassObject(REFCLSID c,REFIID r,void** o){return c==id?menu.QueryInterface(r,o):CLASS_E_CLASSNOTAVAILABLE;}
extern "C" __declspec(dllexport) HRESULT WINAPI DllCanUnloadNow(){return refs?S_FALSE:S_OK;}