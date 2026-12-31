#include <Windows.h>
#include <ShlObj.h>
#include "ClassFactory.h"
#include "Resource.h"

#pragma comment(lib, "kernel32.lib")
#pragma comment(lib, "user32.lib")
#pragma comment(lib, "gdi32.lib")
#pragma comment(lib, "advapi32.lib")
#pragma comment(lib, "shell32.lib")
#pragma comment(lib, "ole32.lib")
#pragma comment(lib, "uxtheme.lib")

#ifdef _WIN64
#pragma comment(linker, "/export:DllCanUnloadNow,PRIVATE")
#pragma comment(linker, "/export:DllGetClassObject,PRIVATE")
#pragma comment(linker, "/export:DllRegisterServer,PRIVATE")
#pragma comment(linker, "/export:DllUnregisterServer,PRIVATE")
#else
#pragma comment(linker, "/export:DllCanUnloadNow=_DllCanUnloadNow@0,PRIVATE")
#pragma comment(linker, "/export:DllGetClassObject=_DllGetClassObject@12,PRIVATE")
#pragma comment(linker, "/export:DllRegisterServer=_DllRegisterServer@0,PRIVATE")
#pragma comment(linker, "/export:DllUnregisterServer=_DllUnregisterServer@0,PRIVATE")
#endif


HINSTANCE hDllInst;
LONG cDllRef;
CLSID CLSID_Start = {0x3f6953f0, 0x5359, 0x47fc, {0xbd, 0x99, 0x9f, 0x2c, 0xb9, 0x5a, 0x62, 0xff}};
TCHAR szSetupKey[] = TEXT("Software\\Start");
TCHAR szImsspKey[] = TEXT("Software\\Classes\\CLSID\\{23650F94-13B8-4F39-B2C3-817E6564A756}\\InProcServer32");
TCHAR szStartKey[] = TEXT("Software\\Classes\\CLSID\\{3F6953F0-5359-47FC-BD99-9F2CB95A62FF}\\InprocServer32");
TCHAR szThemeKey[] = TEXT("Software\\Microsoft\\Windows\\CurrentVersion\\Themes\\Personalize");


STDAPI_(BOOL) DllMain(HINSTANCE hInstance, DWORD dwReason, LPVOID lpReserved)
{
	if (dwReason == DLL_PROCESS_ATTACH)
	{
		hDllInst = hInstance;
		DisableThreadLibraryCalls(hDllInst);
	}

	return TRUE;
}

STDAPI DllCanUnloadNow()
{
	return cDllRef > 0 ? S_FALSE : S_OK;
}

STDAPI DllGetClassObject(REFCLSID rclsid, REFIID riid, LPVOID *ppv)
{
	HRESULT hr;
	CClassFactory *pcf;

	*ppv = NULL;
	hr = CLASS_E_CLASSNOTAVAILABLE;
	if (IsEqualCLSID(CLSID_Start, rclsid))
	{
		hr = E_OUTOFMEMORY;
		pcf = new CClassFactory();
		if (pcf)
		{
			hr = pcf->QueryInterface(riid, ppv);
			pcf->Release();
		}
	}

	return hr;
}

STDAPI DllRegisterServer()
{
	HRESULT hr;
	TCHAR sz[MAX_PATH];
	DWORD cb;
	LSTATUS ls;
	TCHAR *psz;
	ICatRegister *pcr;
	CATID catid;
	ITrayDeskBand *ptdb;

	hr = E_FAIL;
	pcr = NULL;
	ptdb = NULL;

	cb = LoadString(hDllInst, IDS_START, sz, MAX_PATH);
	if (!cb)
		goto end;

	cb = (cb + 1) * sizeof(TCHAR);
	szStartKey[61] = TEXT('\0');
	ls = RegSetKeyValue(HKEY_LOCAL_MACHINE, szStartKey, NULL, REG_SZ, sz, cb);
	szStartKey[61] = TEXT('\\');
	if (ls != ERROR_SUCCESS)
		goto end;
	
	cb = GetModuleFileName(hDllInst, sz, MAX_PATH);
	if (!cb)
		goto end;

	cb = (cb + 1) * sizeof(TCHAR);
	ls = RegSetKeyValue(HKEY_LOCAL_MACHINE, szStartKey, NULL, REG_SZ, sz, cb);
	if (ls != ERROR_SUCCESS)
		goto end;

	psz = TEXT("ThreadingModel");
	lstrcpy(sz, TEXT("Apartment"));
	cb = (lstrlen(sz) + 1) * sizeof(TCHAR);
	ls = RegSetKeyValue(HKEY_LOCAL_MACHINE, szStartKey, psz, REG_SZ, sz, cb);
	if (ls != ERROR_SUCCESS)
		goto end;

	hr = CoInitializeEx(NULL, COINIT_APARTMENTTHREADED);
	if (FAILED(hr))
		goto end;

	hr = CoCreateInstance(CLSID_StdComponentCategoriesMgr, NULL,
		CLSCTX_INPROC_SERVER, IID_ICatRegister, (LPVOID *)&pcr);
	if (FAILED(hr))
		goto end;

	catid = CATID_DeskBand;
	hr = pcr->RegisterClassImplCategories(CLSID_Start, 1, &catid);
	if (FAILED(hr))
		goto end;

	hr = CoCreateInstance(CLSID_TrayDeskBand, NULL,
		CLSCTX_LOCAL_SERVER, IID_ITrayDeskBand, (LPVOID *)&ptdb);
	if (FAILED(hr))
		goto end;

	hr = ptdb->DeskBandRegistrationChanged();
	if (FAILED(hr))
		goto end;

	Sleep(500);
	hr = ptdb->ShowDeskBand(CLSID_Start);

end:
	if (ptdb)
		ptdb->Release();
	if (pcr)
		pcr->Release();
	CoUninitialize();

	return hr;
}

STDAPI DllUnregisterServer()
{
	HRESULT hr;
	ITrayDeskBand *ptdb;
	ICatRegister *pcr;
	CATID catid;
	LSTATUS ls;

	ptdb = NULL;
	pcr = NULL;
	
	hr = CoInitializeEx(NULL, COINIT_APARTMENTTHREADED);
	if (FAILED(hr))
		goto end;
	
	hr = CoCreateInstance(CLSID_TrayDeskBand, NULL,
		CLSCTX_LOCAL_SERVER, IID_ITrayDeskBand, (LPVOID *)&ptdb);
	if (FAILED(hr))
		goto end;

	hr = ptdb->HideDeskBand(CLSID_Start);
	if (FAILED(hr))
		goto end;

	hr = CoCreateInstance(CLSID_StdComponentCategoriesMgr, NULL,
		CLSCTX_INPROC_SERVER, IID_ICatRegister, (LPVOID *)&pcr);
	if (FAILED(hr))
		goto end;

	catid = CATID_DeskBand;
	hr = pcr->UnRegisterClassImplCategories(CLSID_Start, 1, &catid);
	if (FAILED(hr))
		goto end;

	RegDeleteTree(HKEY_CURRENT_USER, szSetupKey);
	szImsspKey[61] = TEXT('\0');
	RegDeleteTree(HKEY_CURRENT_USER, szImsspKey);
	szStartKey[61] = TEXT('\0');
	ls = RegDeleteTree(HKEY_LOCAL_MACHINE, szStartKey);
	if (ls != ERROR_SUCCESS)
		hr = E_FAIL;

end:
	if (pcr)
		pcr->Release();
	if (ptdb)
		ptdb->Release();
	CoUninitialize();

	return hr;
}