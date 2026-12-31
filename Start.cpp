#include <Windows.h>
#include <Uxtheme.h>
#include <ShlObj.h>
#include "Start.h"
#include "Pane.h"
#include "Resource.h"


extern HINSTANCE hDllInst;
extern TCHAR szImsspKey[];
DWORD dwOSVersion;
DWORD dwThemeMode;
FLOAT fDpi;
HWND hStartWnd;
HWND hRebarWnd;
HWND hTaskbarWnd;
HWND hOrigStartWnd;
HWND hTrayNotifyWnd;
BOOL bDisableMetro;

ATOM wStartAtom;
HWND hProgmanWnd;
HWND hTrayNetworkWnd;
HWND hTrayDesktopWnd;
HMENU hWinXMenu;
HICON hStartIcon16;
HICON hStartIcon32;
INT nStartWidth;
INT nStartHeight;
INT nIconWidth16;
INT nIconWidth32;
BOOL bHoverStart;
BOOL bDisableStart;
BOOL bEnterDesktop;
WNDPROC wpOrigRebarProc;
WNDPROC wpOrigTaskbarProc;
WNDPROC wpOrigProgmanProc;
WNDPROC wpOrigTrayNetworkProc;
WNDPROC wpOrigTrayDesktopProc;


// Start
static LRESULT CALLBACK StartProc(HWND, UINT, WPARAM, LPARAM);
void OnStartPaint();
void OnStartMouseMove();
void OnStartRButtonUp();

// Rebar
static LRESULT CALLBACK RebarProc(HWND, UINT, WPARAM, LPARAM);
void OnRebarWindowPosChanging(LPARAM);
void OnRebarWindowPosChanged(LPARAM);

// Taskbar
static LRESULT CALLBACK TaskbarProc(HWND, UINT, WPARAM, LPARAM);
void OnTaskbarEnterDesktop();
void OnTaskbarSetWindowProc(UINT);
void OnTaskbarShowEdgeui(BOOL);

// Progman
static LRESULT CALLBACK ProgmanProc(HWND, UINT, WPARAM, LPARAM);

// TrayNetwork
static LRESULT CALLBACK TrayNetworkProc(HWND, UINT, WPARAM, LPARAM);

// TrayDesktop
static LRESULT CALLBACK TrayDesktopProc(HWND, UINT, WPARAM, LPARAM);


HRESULT CreateStart(HWND hWnd)
{
	PROC fn;
	HMODULE hmod;
	RTL_OSVERSIONINFOW ver;
	HDC hdc;
	DWORD cb;
	TCHAR sz[2];
	WNDCLASSEX wcex;

	if (hStartWnd)
		return S_FALSE;

	hRebarWnd = hWnd;
	hTaskbarWnd = GetParent(hWnd);
	
	hmod = GetModuleHandle(TEXT("ntdll.dll"));
	if (hmod)
	{
		fn = GetProcAddress(hmod, "RtlGetVersion");
		if (fn)
		{
			ZeroMemory(&ver, sizeof(RTL_OSVERSIONINFOW));
			ver.dwOSVersionInfoSize = sizeof(RTL_OSVERSIONINFOW);
			((NTSTATUS(WINAPI *)(PRTL_OSVERSIONINFOW))fn)(&ver);
			dwOSVersion = ver.dwMajorVersion;
		}
	}

	fDpi = 1.0f;
	hdc = GetDC(NULL);
	if (hdc)
	{
		fDpi = GetDeviceCaps(hdc, LOGPIXELSX) / 96.0f;
		ReleaseDC(NULL, hdc);
	}
	nStartWidth = (int)(48 * fDpi);
	nStartHeight = 40 * (int)fDpi;
	nIconWidth16 = 16 * (int)fDpi;
	nIconWidth32 = dwOSVersion>6 ? 24 : 32;
	nIconWidth32 = nIconWidth32 * (int)fDpi;
	
	cb = sizeof(sz);
	sz[0] = TEXT('\0');
	RegGetValue(HKEY_CURRENT_USER, szImsspKey, NULL, RRF_RT_REG_SZ, NULL, &sz, &cb);
	if (sz[0] == TEXT('\\'))
		bDisableMetro = TRUE;

	hOrigStartWnd = FindWindowEx(hTaskbarWnd, NULL, TEXT("Start"), NULL);
	if (hOrigStartWnd)
		ShowWindow(hOrigStartWnd, SW_HIDE);

	hTrayNotifyWnd = FindWindowEx(hTaskbarWnd, NULL, TEXT("TrayNotifyWnd"), NULL);
	if (hTrayNotifyWnd && dwOSVersion>6)
		hTrayDesktopWnd = FindWindowEx(hTrayNotifyWnd, NULL,
			TEXT("TrayShowDesktopButtonWClass"), NULL);
	if (hTrayDesktopWnd)
		wpOrigTrayDesktopProc = (WNDPROC)SetWindowLongPtr(hTrayDesktopWnd,
			GWLP_WNDPROC, (LONG_PTR)TrayDesktopProc);

	wpOrigRebarProc = (WNDPROC)SetWindowLongPtr(hRebarWnd, GWLP_WNDPROC,
		(LONG_PTR)RebarProc);
	if (!wpOrigRebarProc)
		return E_FAIL;
	wpOrigTaskbarProc = (WNDPROC)SetWindowLongPtr(hTaskbarWnd, GWLP_WNDPROC,
		(LONG_PTR)TaskbarProc);
	if (!wpOrigTaskbarProc)
		return E_FAIL;

	hStartIcon16 = (HICON)LoadImage(hDllInst, MAKEINTRESOURCE(IDI_START),
		IMAGE_ICON, nIconWidth16, nIconWidth16, LR_DEFAULTCOLOR);
	if (!hStartIcon16)
		return E_FAIL;
	hStartIcon32 = (HICON)LoadImage(hDllInst, MAKEINTRESOURCE(IDI_START),
		IMAGE_ICON, nIconWidth32, nIconWidth32, LR_DEFAULTCOLOR);
	if (!hStartIcon32)
		return E_FAIL;

	wcex.cbClsExtra		= 0;
	wcex.cbSize			= sizeof(WNDCLASSEX);
	wcex.cbWndExtra		= 0;
	wcex.hbrBackground	= NULL;
	wcex.hCursor		= LoadCursor(NULL, IDC_ARROW);
	wcex.hIcon			= NULL;
	wcex.hIconSm		= NULL;
	wcex.hInstance		= hDllInst;
	wcex.lpfnWndProc	= StartProc;
	wcex.lpszClassName	= TEXT("Start");
	wcex.lpszMenuName	= NULL;
	wcex.style			= CS_VREDRAW | CS_HREDRAW;
	wStartAtom = RegisterClassEx(&wcex);
	if (!wStartAtom)
		return E_FAIL;

	hStartWnd = CreateWindowEx(0, MAKEINTATOM(wStartAtom),
		NULL, WS_CHILD | WS_CLIPCHILDREN | WS_CLIPSIBLINGS,
		0, 0, 0, 0, hTaskbarWnd, NULL, hDllInst, NULL);
	if (!hStartWnd)
		return E_FAIL;
	
	return CreatePane();
}

void ShowStart(BOOL bShow, DWORD dwBandID)
{
	LRESULT index;

	if (hStartWnd)
	{
		index = SendMessage(hRebarWnd, RB_IDTOINDEX, dwBandID, 0);
		SendMessage(hRebarWnd, RB_SHOWBAND, index, FALSE); //hide this band
		SendMessage(hTaskbarWnd, WM_SIZE, 0, 0);
		ShowWindow(hStartWnd, bShow ? SW_SHOW : SW_HIDE);
	}
}

void UpdateStart()
{
	if (hStartWnd)
	{
		InvalidateRect(hStartWnd, NULL, TRUE);
		UpdateWindow(hStartWnd);
	}
}

void CloseStart()
{
	ClosePane();

	if (hStartWnd)
	{
		DestroyWindow(hStartWnd);
		hStartWnd = NULL;
	}
	if (wStartAtom)
	{
		UnregisterClass(MAKEINTATOM(wStartAtom), hDllInst);
		wStartAtom = 0;
	}

	if (hStartIcon32)
	{
		DestroyIcon(hStartIcon32);
		hStartIcon32 = NULL;
	}
	if (hStartIcon16)
	{
		DestroyIcon(hStartIcon16);
		hStartIcon16 = NULL;
	}
	if (hWinXMenu)
	{
		DestroyMenu(hWinXMenu);
		hWinXMenu = NULL;
	}
	
	if (wpOrigTrayDesktopProc)
	{
		SetWindowLongPtr(hTrayDesktopWnd, GWLP_WNDPROC,
			(LONG_PTR)wpOrigTrayDesktopProc);
		wpOrigTrayDesktopProc = NULL;
	}
	if (wpOrigTrayNetworkProc)
	{
		SetWindowLongPtr(hTrayNetworkWnd, GWLP_WNDPROC,
			(LONG_PTR)wpOrigTrayNetworkProc);
		wpOrigTrayNetworkProc = NULL;
	}
	if (wpOrigProgmanProc)
	{
		SetWindowLongPtr(hProgmanWnd, GWLP_WNDPROC,
			(LONG_PTR)wpOrigProgmanProc);
		wpOrigProgmanProc = NULL;
	}
	if (wpOrigTaskbarProc)
	{
		SetWindowLongPtr(hTaskbarWnd, GWLP_WNDPROC,
			(LONG_PTR)wpOrigTaskbarProc);
		wpOrigTaskbarProc = NULL;
	}
	if (wpOrigRebarProc)
	{
		SetWindowLongPtr(hRebarWnd, GWLP_WNDPROC,
			(LONG_PTR)wpOrigRebarProc);
		wpOrigRebarProc = NULL;
	}

	if (hOrigStartWnd)
	{
		ShowWindow(hOrigStartWnd, SW_SHOW);
		hOrigStartWnd = NULL;
	}

	OnTaskbarShowEdgeui(TRUE);
	PostMessage(hTaskbarWnd, WM_SIZE, 0, 0);
	PostMessage(hTaskbarWnd, WM_TIMER, 24, 0); //explorer release unuse dll
}

//
// Start
//
static LRESULT CALLBACK StartProc(HWND hWnd, UINT uMsg, WPARAM wParam, LPARAM lParam)
{
	switch (uMsg)
	{
	case WM_PAINT:
		OnStartPaint();
		break;
	case WM_ENABLE:
		bDisableStart = !wParam;
		InvalidateRect(hWnd, NULL, TRUE);
		break;
	case WM_MOUSEMOVE:
		OnStartMouseMove();
		break;
	case WM_MOUSELEAVE:
		bHoverStart = FALSE;
		InvalidateRect(hWnd, NULL, TRUE);
		break;
	case WM_LBUTTONDOWN:
		ShowPane();
		break;
	case WM_RBUTTONUP:
		OnStartRButtonUp();
		break;
	case WM_THEMECHANGED:
		InvalidateRect(hWnd, NULL, TRUE);
		break;
	default:
		return DefWindowProc(hWnd, uMsg, wParam, lParam);
	}

	return 0;
}

void OnStartPaint()
{
	HDC hdc;
	PAINTSTRUCT ps;
	RECT rc;
	HDC hbufdc;
	HPAINTBUFFER hbufpt;
	HICON hicon;
	int x, y, w;

	hdc = BeginPaint(hStartWnd, &ps);
	if (hdc)
	{
		GetClientRect(hStartWnd, &rc);
		hbufpt = BeginBufferedPaint(hdc, &rc, BPBF_TOPDOWNDIB, NULL, &hbufdc);
		if (hbufpt)
		{
			DrawThemeParentBackground(hRebarWnd, hbufdc, &rc);
			if (bDisableStart || bHoverStart)
				FillColor(hbufdc, &rc, TRUE, bDisableStart ? 0 : 2);
			hicon = rc.bottom < nStartHeight ? hStartIcon16 : hStartIcon32;
			w = rc.bottom < nStartHeight ? nIconWidth16 : nIconWidth32;
			x = (rc.right - w) / 2;
			y = (rc.bottom - w) / 2;
			DrawIconEx(hbufdc, x, y, hicon, w, w, 0, NULL, DI_NORMAL);
			EndBufferedPaint(hbufpt, TRUE);
		}
		EndPaint(hStartWnd, &ps);
	}
}

void OnStartMouseMove()
{
	TRACKMOUSEEVENT tme;

	if (!bHoverStart)
	{
		bHoverStart = TRUE;
		InvalidateRect(hStartWnd, NULL, TRUE);

		tme.cbSize = sizeof(TRACKMOUSEEVENT);
		tme.dwFlags = TME_LEAVE;
		tme.dwHoverTime = 100;
		tme.hwndTrack = hStartWnd;
		TrackMouseEvent(&tme);
	}
}

void OnStartRButtonUp()
{
	static TCHAR szpath[16][MAX_PATH];
	HRESULT hr;
	TCHAR *psz;
	HMODULE hmod;
	TCHAR sz[80];
	POINT pt;
	UINT u;
	int i, n;

	psz = NULL;

	if (!hWinXMenu)
	{
		hr = SHGetKnownFolderPath(FOLDERID_LocalAppData, KF_FLAG_DEFAULT, NULL, &psz);
		if (FAILED(hr))
			goto end;
		n = lstrlen(psz);
		if (n > 198)
			goto end;
		hmod = GetModuleHandle(TEXT("twinui.dll"));
		if (!hmod)
			goto end;
		hWinXMenu = CreatePopupMenu();
		if (!hWinXMenu)
			goto end;
		for (i=0; i<16; i++)
		{
			if (LoadString(hmod, i+10911, sz, 80))
			{
				AppendMenu(hWinXMenu, MF_STRING, i+1, sz);

				lstrcpy(&szpath[i][0], psz);
				lstrcpy(&szpath[i][n], TEXT("\\Microsoft\\Windows\\WinX\\Group"));
			}
			if (i==9 || i==14)
				AppendMenu(hWinXMenu, MF_SEPARATOR, 0, NULL);
		}

		n = n + 29;
		if (dwOSVersion > 6)
		{
			lstrcpy(&szpath[0][n], TEXT("3\\10 - AppsAndFeatures.lnk"));
			lstrcpy(&szpath[1][n], TEXT("3\\04-1 - NetworkStatus.lnk"));
			lstrcpy(&szpath[2][n], TEXT("3\\08 - PowerAndSleep.lnk"));
			lstrcpy(&szpath[4][n], TEXT("3\\06 - SystemAbout.lnk"));
		}
		else
		{
			lstrcpy(&szpath[0][n], TEXT("3\\10 - Programs and Features.lnk"));
			lstrcpy(&szpath[1][n], TEXT("3\\04-1 - Network Connections.lnk"));
			lstrcpy(&szpath[2][n], TEXT("3\\08 - Power Options.lnk"));
			lstrcpy(&szpath[4][n], TEXT("3\\06 - System.lnk"));
		}
		lstrcpy(&szpath[3][n], TEXT("3\\07 - Event Viewer.lnk"));
		lstrcpy(&szpath[5][n], TEXT("3\\05 - Device Manager.lnk"));
		lstrcpy(&szpath[6][n], TEXT("3\\04 - Disk Management.lnk"));
		lstrcpy(&szpath[7][n], TEXT("3\\03 - Computer Management.lnk"));
		lstrcpy(&szpath[8][n], TEXT("3\\02 - Command Prompt.lnk"));
		lstrcpy(&szpath[9][n], TEXT("3\\01 - Command Prompt.lnk"));
		lstrcpy(&szpath[10][n], TEXT("2\\5 - Task Manager.lnk"));
		lstrcpy(&szpath[11][n], TEXT("2\\4 - Control Panel.lnk"));
		lstrcpy(&szpath[12][n], TEXT("2\\3 - Windows Explorer.lnk"));
		lstrcpy(&szpath[13][n], TEXT("2\\2 - Search.lnk"));
		lstrcpy(&szpath[14][n], TEXT("2\\1 - Run.lnk"));
		lstrcpy(&szpath[15][n], TEXT("1\\1 - Desktop.lnk"));
	}

	if (hWinXMenu)
	{
		if (GetCursorPos(&pt))
		{
			SetForegroundWindow(hStartWnd);
			u = TPM_RETURNCMD | TPM_NONOTIFY | TPM_RIGHTBUTTON;
			i = TrackPopupMenu(hWinXMenu, u, pt.x, pt.y, 0, hStartWnd, NULL);
			PostMessage(hStartWnd, WM_NULL, 0, 0);
			if (i)
				ShellExecute(NULL, NULL, szpath[i-1], NULL, NULL, SW_SHOW);
		}
	}

end:
	if (psz)
		CoTaskMemFree(psz);
}

//
// Rebar
//
static LRESULT CALLBACK RebarProc(HWND hWnd, UINT uMsg, WPARAM wParam, LPARAM lParam)
{
	switch (uMsg)
	{
	case WM_WINDOWPOSCHANGING:
		OnRebarWindowPosChanging(lParam);
		break;
	case WM_WINDOWPOSCHANGED:
		OnRebarWindowPosChanged(lParam);
		break;
	default:
		break;
	}

	return CallWindowProc(wpOrigRebarProc, hWnd, uMsg, wParam, lParam);
}

void OnRebarWindowPosChanging(LPARAM lParam)
{
	WINDOWPOS *p;

	if (!lParam)
		return;

	p = (WINDOWPOS *)lParam;
	if (p->x == 0)
	{
		p->cy += p->y;
		p->y = nStartWidth;
		p->cy -= p->y;
	}
	else
	{
		p->cx += p->x;
		p->x = nStartWidth;
		p->cx -= p->x;
	}
}

void OnRebarWindowPosChanged(LPARAM lParam)
{
	WINDOWPOS *p;
	int w, h;

	if (!lParam)
		return;

	p = (WINDOWPOS *)lParam;
	if (p->x == 0)
	{
		w = p->cx;
		h = p->y;
	}
	else
	{
		w = p->x;
		h = p->cy;
	}
	MoveWindow(hStartWnd, 0, 0, w, h, TRUE);
}

//
// Taskbar
//
static LRESULT CALLBACK TaskbarProc(HWND hWnd, UINT uMsg, WPARAM wParam, LPARAM lParam)
{
	switch (uMsg)
	{
	case 0x0590: //explorer launch will receive this
		bEnterDesktop = !bDisableMetro;
	case 0x0550: //this band launch will receive this
		OnTaskbarSetWindowProc(uMsg);
		OnTaskbarShowEdgeui(FALSE);
		break;
	case 0x0579: //switch to start screen will receive this
		OnTaskbarEnterDesktop();
		break;
	case 0x05ba: //show or hide pc settings will receive this
	case 0x05bb: //show or hide start screen will receive this
		bEnterDesktop = FALSE;
		OnTaskbarSetWindowProc(uMsg);
		OnTaskbarShowEdgeui((BOOL)wParam);
		break;
	default:
		break;
	}

	return CallWindowProc(wpOrigTaskbarProc, hWnd, uMsg, wParam, lParam);
}

void OnTaskbarEnterDesktop()
{
	if (bEnterDesktop)
	{
		SetForegroundWindow(hTaskbarWnd);
		if (GetForegroundWindow() == hTaskbarWnd)
			bEnterDesktop = FALSE;
	}
}

void OnTaskbarSetWindowProc(UINT uMsg)
{
	if (!hProgmanWnd)
		hProgmanWnd = FindWindowEx(NULL, NULL, TEXT("Progman"), NULL);

	if (uMsg == 0x0590)
	{
		if (!hOrigStartWnd && hProgmanWnd)
			PostMessage(hProgmanWnd, 0x045c, 3, 7); //win8.0 pre-show desktop

		if (bDisableMetro)
			PostMessage(hTaskbarWnd, 0x0574, 2, 0); //show taskbar and desktop
	}

	if (!wpOrigProgmanProc && hProgmanWnd)
	{
		wpOrigProgmanProc = (WNDPROC)SetWindowLongPtr(hProgmanWnd,
			GWLP_WNDPROC, (LONG_PTR)ProgmanProc);
	}

	if (!wpOrigTrayNetworkProc && bDisableMetro)
	{
		if (!hTrayNetworkWnd)
			hTrayNetworkWnd = FindWindowEx(NULL, NULL, NULL, TEXT("Network Flyout"));
		if (hTrayNetworkWnd)
			wpOrigTrayNetworkProc = (WNDPROC)SetWindowLongPtr(hTrayNetworkWnd,
				GWLP_WNDPROC, (LONG_PTR)TrayNetworkProc);
	}
}

void OnTaskbarShowEdgeui(BOOL bShow)
{
	HWND hwnd;
	HWND hpar;
	TCHAR *psz;
	LONG_PTR l;

	if (!hProgmanWnd)
		return;

	hwnd = NULL;
	hpar = hProgmanWnd;
	psz = TEXT("WorkerW");
	for (;;)
	{
		hwnd = FindWindowEx(hpar, hwnd, psz, NULL);
		if (!hwnd)
			break;

		l = GetWindowLongPtr(hwnd, GWL_EXSTYLE);
		if (l)
		{
			if (bShow)
				l ^= WS_EX_TRANSPARENT;
			else
				l |= WS_EX_TRANSPARENT;
			SetWindowLongPtr(hwnd, GWL_EXSTYLE, l);
		}

		if (hpar == hProgmanWnd)
		{
			hwnd = NULL;
			hpar = NULL;
			psz = TEXT("EdgeUiInputWndClass");
		}
	}
}

//
// Progman
//
static LRESULT CALLBACK ProgmanProc(HWND hWnd, UINT uMsg, WPARAM wParam, LPARAM lParam)
{
	if (uMsg == WM_SYSCOMMAND && wParam == SC_TASKLIST) //press win key
	{
		ShowPane();
		return 0;
	}

	return CallWindowProc(wpOrigProgmanProc, hWnd, uMsg, wParam, lParam);
}

//
// TrayNetwork
//
static LRESULT CALLBACK TrayNetworkProc(HWND hWnd, UINT uMsg, WPARAM wParam, LPARAM lParam)
{
	static TCHAR *psz;
	DWORD dw;

	dw = LOWORD(lParam);
	if (dw == WM_LBUTTONDOWN)
	{
		psz = TEXT("shell:::{7007ACC7-3202-11D1-AAD2-00805FC1270E}");
		return 0;
	}
	if (dw == WM_LBUTTONUP)
	{
		if (psz)
		{
			ShellExecute(NULL, NULL, psz, NULL, NULL, SW_SHOW);
			psz = NULL;
		}
		return 0;
	}

	return CallWindowProc(wpOrigTrayNetworkProc, hWnd, uMsg, wParam, lParam);
}

//
// TrayDesktop
//
static LRESULT CALLBACK TrayDesktopProc(HWND hWnd, UINT uMsg, WPARAM wParam, LPARAM lParam)
{
	static BOOL bmouse;
	static BOOL bbutton;
	HDC hdc;
	PAINTSTRUCT ps;

	if (dwThemeMode < 2) switch (uMsg)
	{
	case WM_PAINT:
		hdc = BeginPaint(hWnd, &ps);
		if (hdc)
		{
			DrawThemeParentBackground(hWnd, hdc, &ps.rcPaint);
			if (bbutton)
				FillColor(hdc, &ps.rcPaint, TRUE, 3);
			else if (bmouse)
				FillColor(hdc, &ps.rcPaint, TRUE, 2);
			EndPaint(hWnd, &ps);
			return 0;
		}
		break;
	case WM_MOUSEMOVE:
		bmouse = TRUE;
		break;
	case WM_MOUSELEAVE:
		bmouse = FALSE;
		break;
	case WM_LBUTTONDOWN:
		bbutton = TRUE;
		break;
	case WM_LBUTTONUP:
		bbutton = FALSE;
		break;
	default:
		break;
	}

	return CallWindowProc(wpOrigTrayDesktopProc, hWnd, uMsg, wParam, lParam);
}