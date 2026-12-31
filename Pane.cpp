#include <Windows.h>
#include <windowsx.h>
#include <Uxtheme.h>
#include <ShlObj.h>
#include <commoncontrols.h>
#include <tchar.h>
#include "Pane.h"
#include "Resource.h"


extern HINSTANCE hDllInst;
extern TCHAR szSetupKey[];
extern TCHAR szImsspKey[];
extern TCHAR szThemeKey[];
extern DWORD dwOSVersion;
extern DWORD dwThemeMode;
extern FLOAT fDpi;
extern HWND hStartWnd;
extern HWND hRebarWnd;
extern HWND hTaskbarWnd;
extern HWND hOrigStartWnd;
extern HWND hTrayNotifyWnd;
extern BOOL bDisableMetro;

ATOM wPaneAtom;
HWND hPaneWnd;
HICON hPaneIcon;
IImageList *pfileImgList;
IImageList *ptileImgList;
FILELIST *pfileList[14];
FILELIST fileList;
TILELIST tileList[18];
TEXTLIST textList[26];
INT nFirstItem;
INT nCountItem;
INT nTab;
INT nMouseMove;
INT nLButtonDown;
INT nShowMenu;
POINT ptMousePos;
BOOL bDisableRibbon;
BOOL bShowTileList;
BOOL bTransparent;
BOOL bTaskbarMask;
BOOL bTaskbarBlackFont;
BOOL bTaskbarTransparent;
HWND hTaskListWnd;
HWND hTrayClockWnd;
HTHEME hFontTheme;
HTHEME hRebarTheme;
HTHEME hTaskbarTheme;
HTHEME hTaskListTheme;
HTHEME hTrayClockTheme;
BYTE byLoadLibraryExW[10];
BYTE byOpenThemeData[10];
BYTE byDrawThemeText[10];
BYTE byDrawThemeTextEx[10];
BYTE byDrawThemeBackground[10];
BYTE bySetWindowComposition[10];
PROC fnSetWindowComposition;

RECT rcPane[50] = {
	  0,   0,   0,   0,
	  0,   0, 600, 600,
	  0,   0,  48, 600,
	 48,   0, 312, 600,
	312,   0, 600, 600,
	  0,   0,   0,   0, //1-5,background

	  0,   0,  48,  48,
	  0,  48,  48,  96,
	  0,  96,  48, 144, //6-8,tab

	 48,   4, 308,  44,
	 48,  44, 308,  84,
	 48,  84, 308, 124,
	 48, 124, 308, 164,
	 48, 164, 308, 204,
	 48, 204, 308, 244,
	 48, 244, 308, 284,
	 48, 284, 308, 324,
	 48, 324, 308, 364,
	 48, 364, 308, 404,
	 48, 404, 308, 444,
	 48, 444, 308, 484,
	 48, 484, 308, 524,
	 48, 524, 308, 564, //9-22,file
	300,   4, 308,   4,
	300,   4, 308, 564,
	300, 564, 308, 564, //23-25,scrollbar
	 48, 564, 308, 600, //26,

	312,   4, 404, 100,
	408,   4, 500, 100,
	504,   4, 596, 100,
	312, 104, 404, 200,
	408, 104, 500, 200,
	504, 104, 596, 200,
	312, 204, 404, 300,
	408, 204, 500, 300,
	504, 204, 596, 300,
	312, 304, 404, 400,
	408, 304, 500, 400,
	504, 304, 596, 400,
	312, 404, 404, 500,
	408, 404, 500, 500,
	504, 404, 596, 500,
	312, 504, 404, 600,
	408, 504, 500, 600,
	504, 504, 596, 600, //27-44,tile

	  0,   0, 144,  24,
	  0,  24, 144,  48,
	  0,  48, 144,  72,
	  0,  72, 144,  96, //45-48,menu

	 16,  32,  48,  64, //49,
};


// Pane
static LRESULT CALLBACK PaneProc(HWND, UINT, WPARAM, LPARAM);
void OnPanePaint();
void OnPaneMouseWheel(WPARAM, LPARAM);
void OnPaneMouseMove(LPARAM);
void OnPaneLButtonDown(LPARAM);
void OnPaneLButtonUp(LPARAM);
void OnPaneRButtonDown(LPARAM);
void OnPaneRButtonUp(LPARAM);
void OnPaneKeyDown(WPARAM, LPARAM);
void OnPaneKeyUp(WPARAM, LPARAM);
int  HitTest(LPARAM);
void OpenFileList(FILELIST *, BOOL);
void OpenSetting(INT);
void OpenShutdown(INT);
void OpenMenu(INT);

// FileList
void GetFileList(FILELIST *);
void DrawFileList(FILELIST *, HDC *, INT *);
void FreeFileList(FILELIST *);

// TileList
void GetTileList(TILELIST *);
void AddTileList(TILELIST *, INT);
void DelTileList(TILELIST *, INT);
void SetTileList(TILELIST *);

// HookApi
void SetHook(BOOL);
void HookApi(LPVOID, LPVOID, PBYTE, BOOL);
HMODULE WINAPI NewLoadLibraryExW(LPCWSTR, HANDLE, DWORD);
HTHEME  WINAPI NewOpenThemeData(HWND, LPCWSTR);
HRESULT WINAPI NewDrawThemeText(HTHEME, HDC, int, int, LPCWSTR, int, DWORD, DWORD, LPRECT);
HRESULT WINAPI NewDrawThemeTextEx(HTHEME, HDC, int, int, LPCWSTR, int, DWORD, LPRECT, const DTTOPTS *);
HRESULT WINAPI NewDrawThemeBackground(HTHEME, HDC, int, int, LPRECT, LPRECT);
BOOL    WINAPI NewSetWindowComposition(HWND, const void *);


HRESULT CreatePane()
{
	HIGHCONTRAST hc;
	DWORD dw;
	DWORD cb;
	HRESULT hr;
	WNDCLASSEX wcex;
	int i;

	dwThemeMode = 0;
	ZeroMemory(&hc, sizeof(HIGHCONTRAST));
	hc.cbSize = sizeof(HIGHCONTRAST);
	if (SystemParametersInfo(SPI_GETHIGHCONTRAST, 0, &hc, 0))
		if (hc.dwFlags & HCF_HIGHCONTRASTON)
			dwThemeMode = 2;
	cb = sizeof(DWORD);
	if (dwThemeMode<2 && dwOSVersion>6)
		if (!RegGetValue(HKEY_CURRENT_USER, szThemeKey, TEXT("AppsUseLightTheme"),
			RRF_RT_REG_DWORD, NULL, &dw, &cb))
			dwThemeMode = !dw;

	if (fDpi > 1.0f)
	{
		for(i=0; i<_ARRAYSIZE(rcPane); i++)
		{
			rcPane[i].left = (LONG)(rcPane[i].left * fDpi);
			rcPane[i].top = (LONG)(rcPane[i].top * fDpi);
			rcPane[i].right = (LONG)(rcPane[i].right * fDpi);
			rcPane[i].bottom = (LONG)(rcPane[i].bottom * fDpi);
		}
	}

	cb = sizeof(BOOL);
	RegGetValue(HKEY_CURRENT_USER, szSetupKey, TEXT("DisableRibbon"),
		RRF_RT_REG_DWORD, NULL, &bDisableRibbon, &cb);
	cb = sizeof(BOOL);
	RegGetValue(HKEY_CURRENT_USER, szSetupKey, TEXT("ShowTileList"),
		RRF_RT_REG_DWORD, NULL, &bShowTileList, &cb);
	cb = sizeof(BOOL);
	RegGetValue(HKEY_CURRENT_USER, szSetupKey, TEXT("Transparent"),
		RRF_RT_REG_DWORD, NULL, &bTransparent, &cb);
	cb = sizeof(BOOL);
	RegGetValue(HKEY_CURRENT_USER, szSetupKey, TEXT("TaskbarMask"),
		RRF_RT_REG_DWORD, NULL, &bTaskbarMask, &cb);
	cb = sizeof(BOOL);
	RegGetValue(HKEY_CURRENT_USER, szSetupKey, TEXT("TaskbarBlackFont"),
		RRF_RT_REG_DWORD, NULL, &bTaskbarBlackFont, &cb);
	cb = sizeof(BOOL);
	RegGetValue(HKEY_CURRENT_USER, szSetupKey, TEXT("TaskbarTransparent"),
		RRF_RT_REG_DWORD, NULL, &bTaskbarTransparent, &cb);
	SetHook(TRUE);

	hr = SHGetImageList(SHIL_LARGE, IID_PPV_ARGS(&pfileImgList));
	if (FAILED(hr))
		return hr;
	hr = SHGetKnownFolderPath(FOLDERID_Programs, KF_FLAG_DEFAULT,
		NULL, &fileList.pszpath);
	if (FAILED(hr))
		return hr;
	hr = SHGetKnownFolderPath(FOLDERID_CommonPrograms, KF_FLAG_DEFAULT,
		NULL, &fileList.pszpath2);
	if (FAILED(hr))
		return hr;
	GetFileList(&fileList);
	
	hr = SHGetImageList(SHIL_EXTRALARGE, IID_PPV_ARGS(&ptileImgList));
	if (FAILED(hr))
		return hr;
	GetTileList(tileList);
	
	for (i=0; i<_ARRAYSIZE(textList); i++)
		textList[i].len = LoadString(hDllInst, i+IDS_TEXT1, textList[i].str, 40);

	hPaneIcon = (HICON)LoadImage(hDllInst, MAKEINTRESOURCE(IDI_START),
		IMAGE_ICON, 48, 144, LR_DEFAULTCOLOR);
	if (!hPaneIcon)
		return E_FAIL;

	wcex.cbClsExtra		= 0;
	wcex.cbSize			= sizeof(WNDCLASSEX);
	wcex.cbWndExtra		= 0;
	wcex.hbrBackground	= NULL;
	wcex.hCursor		= LoadCursor(NULL, IDC_ARROW);
	wcex.hIcon			= NULL;
	wcex.hIconSm		= NULL;
	wcex.hInstance		= hDllInst;
	wcex.lpfnWndProc	= PaneProc;
	wcex.lpszClassName	= TEXT("Pane");
	wcex.lpszMenuName	= NULL;
	wcex.style			= CS_VREDRAW | CS_HREDRAW;
	wPaneAtom = RegisterClassEx(&wcex);
	if (!wPaneAtom)
		return E_FAIL;

	cb = WS_EX_TOOLWINDOW | WS_EX_TOPMOST;
	hPaneWnd = CreateWindowEx(cb, MAKEINTATOM(wPaneAtom),
		NULL, WS_POPUP | WS_CLIPCHILDREN | WS_CLIPSIBLINGS,
		0, 0, 0, 0, hTaskbarWnd, NULL, hDllInst, NULL);
	if (!hPaneWnd)
		return E_FAIL;

	if (bTransparent)
		NewSetWindowComposition(hPaneWnd, NULL);
	
	return S_OK;
}

void MovePane()
{
	RECT rc;
	LONG x, y, w, h;

	if (!hPaneWnd)
		return;

	x = y = 0;
	rcPane[1].right = bShowTileList ? rcPane[4].right : rcPane[4].left;
	if (GetWindowRect(hTaskbarWnd, &rc))
	{
		if (rc.left <= 0)
		{
			if (rc.top <= 0)
			{
				if (rc.right > rc.bottom) //taskbar on top
					y = rc.bottom;
				else //left
					x = rc.right;
			}
			else //bottom
				y = rc.top - rcPane[1].bottom;
		}
		else //right
			x = rc.left - rcPane[1].right;
	}
	w = rcPane[1].right;
	h = rcPane[1].bottom;
	MoveWindow(hPaneWnd, (int)x, (int)y, (int)w, (int)h, TRUE);
}

void ShowPane()
{
	static HWND hforewnd;

	if (!hPaneWnd)
		return;

	if (IsWindowVisible(hPaneWnd))
	{
		ShowWindow(hPaneWnd, SW_HIDE);
		SetForegroundWindow(hforewnd);
	}
	else
	{
		hforewnd = GetForegroundWindow();
		hFontTheme = GetWindowTheme(hTrayClockWnd);
		SetForegroundWindow(hTaskbarWnd);
		MovePane();
		ShowWindow(hPaneWnd, SW_SHOW);
		SetForegroundWindow(hPaneWnd);
		SetTimer(hPaneWnd, 1, 200, NULL);
	}
}

void ClosePane()
{
	if (hPaneWnd)
	{
		DestroyWindow(hPaneWnd);
		hPaneWnd = NULL;
	}
	if (wPaneAtom)
	{
		UnregisterClass(MAKEINTATOM(wPaneAtom), hDllInst);
		wPaneAtom = 0;
	}

	if (hPaneIcon)
	{
		DestroyIcon(hPaneIcon);
		hPaneIcon = NULL;
	}
	
	if (ptileImgList)
	{
		ptileImgList->Release();
		ptileImgList = NULL;
	}

	if (fileList.pszpath2)
	{
		CoTaskMemFree(fileList.pszpath2);
		fileList.pszpath2 = NULL;
	}
	if (fileList.pszpath)
	{
		CoTaskMemFree(fileList.pszpath);
		fileList.pszpath = NULL;
	}
	if (pfileImgList)
	{
		pfileImgList->Release();
		pfileImgList = NULL;
	}
	FreeFileList(&fileList);

	SetHook(FALSE);

	if (bDisableMetro)
		OpenSetting(9);
}

void FillColor(HDC hdc, RECT *prc, BOOL b, INT n)
{
	COLORREF c;
	HBRUSH hbr;
	HDC hcompdc;
	HBITMAP hcompbmp;
	HGDIOBJ holdbmp;
	BLENDFUNCTION ftn;
	int x, y, w, h;
	RECT rc;

	if (!prc)
		return;

	switch (n)
	{
	case 1:
		c = b ? 0x121212 : 0xa0a0a0;
		break;
	case 2:
		c = b ? 0x242424 : 0xb4b4b4;
		break;
	case 3:
		c = b ? 0x363636 : 0xc8c8c8;
		break;
	default:
		c = b ? 0x000000 : 0x696969;
		break;
	}

	hbr = CreateSolidBrush(c);
	if (hbr)
	{
		FillRect(hdc, prc, hbr);
		if (c == 0x000000)
		{
			hcompdc = CreateCompatibleDC(hdc);
			if (hcompdc)
			{
				x = (int)prc->left;
				y = (int)prc->top;
				w = (int)(prc->right - prc->left);
				h = (int)(prc->bottom - prc->top);
				hcompbmp = CreateCompatibleBitmap(hcompdc, w, h);
				if (hcompbmp)
				{
					holdbmp = SelectObject(hcompdc, hcompbmp);

					rc.left = 0;
					rc.top = 0;
					rc.right = w;
					rc.bottom = h;
					FillRect(hcompdc, &rc, hbr);
					ftn.BlendOp = AC_SRC_OVER;
					ftn.BlendFlags = 0;
					ftn.SourceConstantAlpha = 64;
					ftn.AlphaFormat = 0;
					GdiAlphaBlend(hdc, x, y, w, h, hcompdc, 0, 0, w, h, ftn);

					SelectObject(hcompdc, holdbmp);
					DeleteObject(hcompbmp);
				}
				DeleteDC(hcompdc);
			}
		}
		DeleteObject(hbr);
	}
}

//
// Pane
//
static LRESULT CALLBACK PaneProc(HWND hWnd, UINT uMsg, WPARAM wParam, LPARAM lParam)
{
	switch (uMsg)
	{
	case WM_PAINT:
		OnPanePaint();
		break;
	case WM_KILLFOCUS:
		ShowWindow(hWnd, SW_HIDE);
		break;
	case WM_SHOWWINDOW:
		nTab = 6;
		nMouseMove = 0;
		nLButtonDown = 0;
		nShowMenu = 0;
		EnableWindow(hStartWnd, !wParam);
		break;
	case WM_MOUSEWHEEL:
		OnPaneMouseWheel(wParam, lParam);
		break;
	case WM_MOUSEMOVE:
		OnPaneMouseMove(lParam);
		break;
	case WM_MOUSELEAVE:
		nMouseMove = 0;
		nLButtonDown = 0;
		InvalidateRect(hWnd, NULL, TRUE);
		break;
	case WM_LBUTTONDOWN:
		SetCapture(hWnd);
		OnPaneLButtonDown(lParam);
		break;
	case WM_LBUTTONUP:
		ReleaseCapture();
		OnPaneLButtonUp(lParam);
		break;
	case WM_RBUTTONDOWN:
		OnPaneRButtonDown(lParam);
		break;
	case WM_RBUTTONUP:
		OnPaneRButtonUp(lParam);
		break;
	case WM_KEYDOWN:
		OnPaneKeyDown(wParam, lParam);
		break;
	case WM_KEYUP:
		OnPaneKeyUp(wParam, lParam);
		break;
	case WM_TIMER:
		KillTimer(hWnd, wParam);
		InvalidateRect(hWnd, NULL, TRUE);
		break;
	default:
		return DefWindowProc(hWnd, uMsg, wParam, lParam);
	}

	return 0;
}

void OnPanePaint()
{
	HDC hdc;
	PAINTSTRUCT ps;
	HDC hbufdc;
	HPAINTBUFFER hbufpt;
	DTTOPTS opt;
	HTHEME htm;
	HBRUSH hbr;
	RECT rc;
	UINT u;
	IMAGELISTDRAWPARAMS imldp;
	int i, n, x, y, cx, cy;
	double d;

	hdc = BeginPaint(hPaneWnd, &ps);
	if (hdc)
	{
		hbufpt = BeginBufferedPaint(hdc, &rcPane[1], BPBF_TOPDOWNDIB, NULL, &hbufdc);
		if (hbufpt)
		{
			FillColor(hbufdc, &rcPane[2], bTransparent, 0); //background
			FillColor(hbufdc, &rcPane[3], bTransparent, 1);
			if (bShowTileList)
				FillColor(hbufdc, &rcPane[4], bTransparent, 1);
			if (nMouseMove > 5)
				FillColor(hbufdc, &rcPane[nMouseMove], bTransparent, 2);
			if (nLButtonDown > 5)
				FillColor(hbufdc, &rcPane[nLButtonDown], bTransparent, 3);
			if (nShowMenu > 5)
				FillColor(hbufdc, &rcPane[nShowMenu], bTransparent, 3);

			FillColor(hbufdc, &rcPane[nTab], bTransparent, 1); //tab
			x = (int)rcPane[6].left;
			y = (int)rcPane[6].top;
			cx = (int)(rcPane[8].right - rcPane[6].left);
			cy = (int)(rcPane[8].bottom - rcPane[6].top);
			DrawIconEx(hbufdc, x, y, hPaneIcon, cx, cy, 0, NULL, DI_NORMAL);

			ZeroMemory(&opt, sizeof(DTTOPTS));
			opt.dwSize = sizeof(DTTOPTS);
			opt.dwFlags = DTT_TEXTCOLOR;
			opt.crText = 0x000000;
			htm = hFontTheme;
			hbr = (HBRUSH)GetStockObject(bTransparent ? BLACK_BRUSH : GRAY_BRUSH);
			if (nTab == 8) //shutdown
			{
				u = DT_SINGLELINE | DT_VCENTER | DT_CENTER;
				DrawThemeTextEx(htm, hbufdc, 1, 1, textList[0].str, textList[0].len, u, &rcPane[9], &opt);
				DrawThemeTextEx(htm, hbufdc, 1, 1, textList[1].str, textList[1].len, u, &rcPane[10], &opt);
				DrawThemeTextEx(htm, hbufdc, 1, 1, textList[2].str, textList[2].len, u, &rcPane[11], &opt);
				DrawThemeTextEx(htm, hbufdc, 1, 1, textList[3].str, textList[3].len, u, &rcPane[12], &opt);
				DrawThemeTextEx(htm, hbufdc, 1, 1, textList[3].str, textList[3].len, u, &rcPane[26], &opt);
			}
			else if (nTab == 7) //setting
			{
				u = DT_SINGLELINE | DT_VCENTER;
				n = bDisableMetro ? 7 : 8;
				DrawThemeTextEx(htm, hbufdc, 1, 1, textList[n].str, textList[n].len, u, &rcPane[9], &opt);
				n = bDisableRibbon ? 9 : 10;
				DrawThemeTextEx(htm, hbufdc, 1, 1, textList[n].str, textList[n].len, u, &rcPane[10], &opt);
				n = bShowTileList ? 11 : 12;
				DrawThemeTextEx(htm, hbufdc, 1, 1, textList[n].str, textList[n].len, u, &rcPane[11], &opt);
				n = bTransparent ? 13 : 14;
				DrawThemeTextEx(htm, hbufdc, 1, 1, textList[n].str, textList[n].len, u, &rcPane[12], &opt);
				n = bTaskbarMask ? 15 : 16;
				DrawThemeTextEx(htm, hbufdc, 1, 1, textList[n].str, textList[n].len, u, &rcPane[13], &opt);
				n = bTaskbarBlackFont ? 17 : 18;
				DrawThemeTextEx(htm, hbufdc, 1, 1, textList[n].str, textList[n].len, u, &rcPane[14], &opt);
				n = bTaskbarTransparent ? 19 : 20;
				DrawThemeTextEx(htm, hbufdc, 1, 1, textList[n].str, textList[n].len, u, &rcPane[15], &opt);
				u = DT_SINGLELINE | DT_VCENTER | DT_CENTER;
				DrawThemeTextEx(htm, hbufdc, 1, 1, textList[4].str, textList[4].len, u, &rcPane[26], &opt);
			}
			else //file
			{
				if (nFirstItem > nCountItem - 14)
					nFirstItem = nCountItem - 14;
				if (nFirstItem < 0)
					nFirstItem = 0;
				x = 0;
				nCountItem = 0;
				DrawFileList(&fileList, &hbufdc, &x);

				if (nCountItem > 14) //scrollbar
				{
					x = rcPane[9].bottom - rcPane[9].top;
					y = rcPane[25].bottom - rcPane[23].top;
					d = y * y;
					d = d / x;
					cx = (int)(d / nCountItem);
					d = nCountItem - 14;
					d = (y - cx) / d;
					cy = (int)(nFirstItem * d);
					rcPane[24].top = rcPane[9].top + cy;
					rcPane[24].bottom = rcPane[24].top + cx;
					FillColor(hbufdc, &rcPane[24], bTransparent, 3);
					rcPane[23].bottom = rcPane[24].top;
					FillColor(hbufdc, &rcPane[23], bTransparent, 2);
					rcPane[25].top = rcPane[24].bottom;
					FillColor(hbufdc, &rcPane[25], bTransparent, 2);
				}

				u = DT_SINGLELINE | DT_VCENTER | DT_CENTER;
				DrawThemeTextEx(htm, hbufdc, 1, 1, textList[5].str, textList[5].len, u, &rcPane[26], &opt);
			}

			if (bShowTileList) //tile
			{
				ZeroMemory(&imldp, sizeof(IMAGELISTDRAWPARAMS));
				imldp.cbSize = sizeof(IMAGELISTDRAWPARAMS);
				imldp.hdcDst = hbufdc;
				imldp.rgbBk = CLR_NONE;
				cx = (int)rcPane[49].right;
				cy = (int)rcPane[49].left;
				u = DT_SINGLELINE | DT_BOTTOM;
				for (i=27; i<=44; i++)
				{
					FrameRect(hbufdc, &rcPane[i], hbr);

					n = i - 27;
					if (!tileList[n].cchpath)
						continue;

					x = rcPane[i].right - rcPane[i].left - cx;
					x = x / 2;
					y = rcPane[i].bottom - rcPane[i].top - cx - cy;
					y = y / 2;
					imldp.x = rcPane[i].left + x;
					imldp.y = rcPane[i].top + y;
					imldp.i = tileList[n].iicon;
					ptileImgList->Draw(&imldp);

					rc.left = rcPane[i].left + rcPane[9].top;
					rc.top = rcPane[i].bottom - rcPane[9].top - cy;
					rc.right = rcPane[i].right - rcPane[9].top;
					rc.bottom = rcPane[i].bottom - rcPane[9].top;
					DrawThemeTextEx(htm, hbufdc, 1, 1, tileList[n].szname, tileList[n].cchname, u, &rc, &opt);
				}
			}

			if (nShowMenu) //menu
			{
				FillColor(hbufdc, &rcPane[5], bTransparent, 2);
				FrameRect(hbufdc, &rcPane[5], hbr);
				if (nMouseMove>=45 && nMouseMove<=48)
					FillColor(hbufdc, &rcPane[nMouseMove], bTransparent, 3);

				n = nShowMenu<27 ? 22 : 23;
				u = DT_SINGLELINE | DT_VCENTER;
				DrawThemeTextEx(htm, hbufdc, 1, 1, textList[21].str, textList[21].len, u, &rcPane[45], &opt);
				DrawThemeTextEx(htm, hbufdc, 1, 1, textList[n].str, textList[n].len, u, &rcPane[46], &opt);
				DrawThemeTextEx(htm, hbufdc, 1, 1, textList[24].str, textList[24].len, u, &rcPane[47], &opt);
				DrawThemeTextEx(htm, hbufdc, 1, 1, textList[25].str, textList[25].len, u, &rcPane[48], &opt);
			}

			EndBufferedPaint(hbufpt, TRUE);
		}
		EndPaint(hPaneWnd, &ps);
	}
}

void OnPaneMouseWheel(WPARAM wParam, LPARAM lParam)
{
	POINT pt;

	if (nTab != 6)
		return;
	if (nShowMenu)
		return;
	pt.x = GET_X_LPARAM(lParam);
	pt.y = GET_Y_LPARAM(lParam);
	if (!ScreenToClient(hPaneWnd, &pt))
		return;
	if (!PtInRect(&rcPane[3], pt))
		return;

	nFirstItem -= GET_WHEEL_DELTA_WPARAM(wParam)/WHEEL_DELTA;
	InvalidateRect(hPaneWnd, NULL, TRUE);
}

void OnPaneMouseMove(LPARAM lParam)
{
	POINT pt;
	TRACKMOUSEEVENT tme;
	int n;

	if (nLButtonDown == 24)
	{
		pt.y = GET_Y_LPARAM(lParam);
		n = (pt.y - ptMousePos.y) / 10;
		if (n)
		{
			ptMousePos.y = pt.y;
			nFirstItem += n;
			InvalidateRect(hPaneWnd, NULL, TRUE);
		}
	}
	if (nLButtonDown)
		return;

	if (nMouseMove == 0)
	{
		tme.cbSize = sizeof(TRACKMOUSEEVENT);
		tme.dwFlags = TME_LEAVE;
		tme.dwHoverTime = 100;
		tme.hwndTrack = hPaneWnd;
		TrackMouseEvent(&tme);
	}

	n = HitTest(lParam);
	if (n == nMouseMove)
		return;

	nMouseMove = n;
	InvalidateRect(hPaneWnd, NULL, TRUE);
}

void OnPaneLButtonDown(LPARAM lParam)
{
	nLButtonDown = HitTest(lParam);
	if (nLButtonDown == 1)
		nShowMenu = 0;
	else if (nLButtonDown == 6)
		nTab = 6;
	else if (nLButtonDown == 7)
		nTab = 7;
	else if (nLButtonDown == 8)
		nTab = 8;
	else if (nLButtonDown == 23)
		nFirstItem -= 14;
	else if (nLButtonDown == 24)
		ptMousePos.y = GET_Y_LPARAM(lParam);
	else if (nLButtonDown == 25)
		nFirstItem += 14;

	InvalidateRect(hPaneWnd, NULL, TRUE);
}

void OnPaneLButtonUp(LPARAM lParam)
{
	POINT pt;
	TCHAR *psz;
	int i;

	if (HitTest(lParam) == nLButtonDown)
	{
		if (nLButtonDown>=9 && nLButtonDown<=22) //file
		{
			if (nTab == 6)
				OpenFileList(pfileList[nLButtonDown - 9], FALSE);
			else if (nTab == 7)
				OpenSetting(nLButtonDown);
			else if (nTab == 8)
				OpenShutdown(nLButtonDown);
		}
		else if (nLButtonDown == 26)
		{
			if (nTab == 6)
				OpenFileList(&fileList, FALSE);
		}
		else if (nLButtonDown>=27 && nLButtonDown<=44) //tile
		{
			psz = tileList[nLButtonDown - 27].szpath;
			ShellExecute(NULL, NULL, psz, NULL, NULL, SW_SHOW);
		}
		else if (nLButtonDown>=45 && nLButtonDown<=48) //menu
		{
			OpenMenu(nLButtonDown);
			nShowMenu = 0;
		}
	}
	else
	{
		if (nLButtonDown>=27 && nLButtonDown<=44)
		{
			pt.x = GET_X_LPARAM(lParam);
			pt.y = GET_Y_LPARAM(lParam);
			for (i=27; i<=44; i++)
			{
				if (PtInRect(&rcPane[i], pt))
				{
					tileList[i - 27] = tileList[nLButtonDown - 27];
					DelTileList(tileList, nLButtonDown - 27);
					break;
				}
			}
		}
	}

	nLButtonDown = 0;
	InvalidateRect(hPaneWnd, NULL, TRUE);
}

void OnPaneRButtonDown(LPARAM lParam)
{
	nLButtonDown = HitTest(lParam);
	if (nLButtonDown == 1)
	{
		nShowMenu = 0;
		nLButtonDown = HitTest(lParam);
	}

	InvalidateRect(hPaneWnd, NULL, TRUE);
}

void OnPaneRButtonUp(LPARAM lParam)
{
	POINT pt;
	LONG cx, cy;
	int i;

	if (HitTest(lParam) == nLButtonDown)
	{
		if (nLButtonDown == 5)
		{
			nLButtonDown = 0;
			return;
		}
		else if (nLButtonDown>=9 && nLButtonDown<=22) //file
		{
			if (nTab == 6)
				OpenFileList(pfileList[nLButtonDown - 9], TRUE);
		}
		else if (nLButtonDown>=27 && nLButtonDown<=44) //tile
		{
			nShowMenu = nLButtonDown;
		}
		else if (nLButtonDown>=45 && nLButtonDown<=48) //menu
		{
			OpenMenu(nLButtonDown);
			nShowMenu = 0;
		}
		else
		{
			nShowMenu = 0;
		}

		if (nShowMenu)
		{
			pt.x = GET_X_LPARAM(lParam);
			pt.y = GET_Y_LPARAM(lParam);
			cx = rcPane[45].right - rcPane[45].left;
			cx = rcPane[1].right - cx - 2;
			cy = rcPane[48].bottom - rcPane[45].top;
			cy = rcPane[1].bottom - cy - 2;
			if (pt.x > cx) pt.x = cx;
			if (pt.y > cy) pt.y = cy;
			cx = pt.x - rcPane[45].left + 1;
			cy = pt.y - rcPane[45].top + 1;
			for (i=45; i<=48; i++)
			{
				rcPane[i].left += cx;
				rcPane[i].top += cy;
				rcPane[i].right += cx;
				rcPane[i].bottom += cy;
			}
			rcPane[5].left = rcPane[45].left - 1;
			rcPane[5].top = rcPane[45].top - 1;
			rcPane[5].right = rcPane[45].right + 1;
			rcPane[5].bottom = rcPane[48].bottom + 1;
		}
	}

	nLButtonDown = 0;
	InvalidateRect(hPaneWnd, NULL, TRUE);
}

void OnPaneKeyDown(WPARAM wParam, LPARAM lParam)
{
	POINT pt;

	if (HIWORD(lParam) & KF_REPEAT)
		return;
	if (nShowMenu)
		return;

	switch (wParam)
	{
	case 'V':
		nLButtonDown = nTab==6 ? 26 : nTab=6;
		break;
	case 'W':
		nLButtonDown = nTab==7 ? 0 : nTab=7;
		break;
	case 'U':
		nLButtonDown = nTab==8 ? 12 : nTab=8;
		break;
	case 'S':
		nLButtonDown = nTab==8 ? 9 : 0;
		break;
	case 'L':
		nLButtonDown = nTab==8 ? 10 : 0;
		break;
	case 'R':
		nLButtonDown = nTab==8 ? 11 : 0;
		break;
	default:
		nLButtonDown = 0;
		break;
	}

	if (nLButtonDown)
	{
		if (GetCursorPos(&pt))
			if (ScreenToClient(hPaneWnd, &pt))
				nMouseMove = HitTest(MAKELPARAM(pt.x, pt.y));

		InvalidateRect(hPaneWnd, NULL, TRUE);
	}
}

void OnPaneKeyUp(WPARAM wParam, LPARAM lParam)
{
	if (nShowMenu)
		return;

	switch (wParam)
	{
	case 'V':
		nLButtonDown = nLButtonDown==26 ? 26 : 0;
		break;
	case 'W':
		nLButtonDown = 0;
		break;
	case 'U':
		nLButtonDown = nLButtonDown==12 ? 12 : 0;
		break;
	case 'S':
		nLButtonDown = nLButtonDown==9 ? 9 : 0;
		break;
	case 'L':
		nLButtonDown = nLButtonDown==10 ? 10 : 0;
		break;
	case 'R':
		nLButtonDown = nLButtonDown==11 ? 11 : 0;
		break;
	default:
		nLButtonDown = 0;
		break;
	}

	if (nLButtonDown)
	{
		if (nLButtonDown == 26)
			OpenFileList(&fileList, FALSE);
		else
			OpenShutdown(nLButtonDown);

		nLButtonDown = 0;
		InvalidateRect(hPaneWnd, NULL, TRUE);
	}
}

int HitTest(LPARAM lParam)
{
	POINT pt;
	int i, n;

	pt.x = GET_X_LPARAM(lParam);
	pt.y = GET_Y_LPARAM(lParam);

	if (nShowMenu) //menu
	{
		if (PtInRect(&rcPane[5], pt))
		{
			for (i=45; i<=48; i++)
				if (PtInRect(&rcPane[i], pt))
					return i;
			return 5;
		}
		return 1;
	}

	if (PtInRect(&rcPane[2], pt)) //tab
	{
		for (i=6; i<=8; i++)
			if (PtInRect(&rcPane[i], pt))
				return i;
		return 2;
	}
	if (PtInRect(&rcPane[3], pt)) //file
	{
		if (nTab == 8)
			n = 12;
		else if (nTab == 7)
			n = 15;
		else if (PtInRect(&rcPane[26], pt))
			return 26;
		else if (nCountItem > 14)
			n = 25;
		else
			n = 8 + nCountItem;

		for (i=n; i>=9; i--)
			if (PtInRect(&rcPane[i], pt))
				return i;
		return 3;
	}
	if (PtInRect(&rcPane[4], pt)) //tile
	{
		for (i=27; i<=44; i++)
			if (tileList[i - 27].cchpath)
				if (PtInRect(&rcPane[i], pt))
					return i;
		return 4;
	}

	return 1;
}

void OpenFileList(FILELIST *pfl, BOOL fOpenMenu)
{
	if (!pfl)
		return;

	if (fOpenMenu)
	{
		if (!pfl->bfolder)
			if (pfl->pszpath)
				nShowMenu = nLButtonDown;
	}
	else if (pfl == &fileList)
	{
		FreeFileList(&fileList);
		GetFileList(&fileList);
	}
	else if (pfl->bfolder)
	{
		if (pfl->pfl)
			FreeFileList(pfl);
		else
			GetFileList(pfl);
	}
	else if (pfl->pszpath)
	{
		ShellExecute(NULL, NULL, pfl->pszpath, NULL, NULL, SW_SHOW);
	}
}

void OpenSetting(INT n)
{
	if (n == 9)
	{
		bDisableMetro = !bDisableMetro;
		if (bDisableMetro)
		{
			RegSetKeyValue(HKEY_CURRENT_USER, szImsspKey, NULL,
				REG_SZ, TEXT("\\"), sizeof(TEXT("\\")));
		}
		else
		{
			szImsspKey[61] = TEXT('\0');
			RegDeleteTree(HKEY_CURRENT_USER, szImsspKey);
			szImsspKey[61] = TEXT('\\');
		}
	}
	else if (n == 10)
	{
		bDisableRibbon = !bDisableRibbon;
		RegSetKeyValue(HKEY_CURRENT_USER, szSetupKey, TEXT("DisableRibbon"),
			REG_DWORD, &bDisableRibbon, sizeof(BOOL));
	}
	else if (n == 11)
	{
		bShowTileList = !bShowTileList;
		MovePane();
		RegSetKeyValue(HKEY_CURRENT_USER, szSetupKey, TEXT("ShowTileList"),
			REG_DWORD, &bShowTileList, sizeof(BOOL));
	}
	else if (n == 12)
	{
		bTransparent = !bTransparent;
		NewSetWindowComposition(hPaneWnd, NULL);
		RegSetKeyValue(HKEY_CURRENT_USER, szSetupKey, TEXT("Transparent"),
			REG_DWORD, &bTransparent, sizeof(BOOL));
	}
	else if (n == 13)
	{
		bTaskbarMask = !bTaskbarMask;
		RedrawWindow(hTaskbarWnd, NULL, NULL, RDW_INVALIDATE | RDW_ALLCHILDREN);
		RegSetKeyValue(HKEY_CURRENT_USER, szSetupKey, TEXT("TaskbarMask"),
			REG_DWORD, &bTaskbarMask, sizeof(BOOL));
	}
	else if (n == 14)
	{
		bTaskbarBlackFont = !bTaskbarBlackFont;
		RedrawWindow(hTaskbarWnd, NULL, NULL, RDW_INVALIDATE | RDW_ALLCHILDREN);
		RegSetKeyValue(HKEY_CURRENT_USER, szSetupKey, TEXT("TaskbarBlackFont"),
			REG_DWORD, &bTaskbarBlackFont, sizeof(BOOL));
	}
	else if (n == 15)
	{
		bTaskbarTransparent = !bTaskbarTransparent;
		RegSetKeyValue(HKEY_CURRENT_USER, szSetupKey, TEXT("TaskbarTransparent"),
			REG_DWORD, &bTaskbarTransparent, sizeof(BOOL));
	}
}

void OpenShutdown(INT n)
{
	HANDLE h;
	TOKEN_PRIVILEGES tp;

	if (n == 10)
	{
		ExitWindowsEx(EWX_LOGOFF, SHTDN_REASON_MAJOR_OTHER);
		return;
	}

	tp.PrivilegeCount = 1;
	tp.Privileges[0].Attributes = SE_PRIVILEGE_ENABLED;
	if (OpenProcessToken(GetCurrentProcess(), TOKEN_ADJUST_PRIVILEGES, &h))
	{
		if (LookupPrivilegeValue(NULL, SE_SHUTDOWN_NAME, &tp.Privileges[0].Luid))
		{
			if (AdjustTokenPrivileges(h, FALSE, &tp, sizeof(tp), NULL, NULL))
			{
				switch (n)
				{
				case 9:
					SetSystemPowerState(TRUE, FALSE);
					break;
				case 11:
					ExitWindowsEx(EWX_REBOOT, SHTDN_REASON_MAJOR_OTHER);
					break;
				case 12:
					ExitWindowsEx(EWX_POWEROFF, SHTDN_REASON_MAJOR_OTHER);
					break;
				default:
					break;
				}
			}
		}
		CloseHandle(h);
	}
}

void OpenMenu(INT n)
{
	TCHAR *pszpath;
	TCHAR sz[MAX_PATH + 8];
	
	if (nShowMenu>=9 && nShowMenu<=22)
		pszpath = pfileList[nShowMenu - 9]->pszpath;
	else if (nShowMenu>=27 && nShowMenu<=44)
		pszpath = tileList[nShowMenu - 27].szpath;
	else
		return;

	if (n == 45)
	{
		ShellExecute(NULL, NULL, pszpath, NULL, NULL, SW_SHOW);
	}
	else if (n == 46)
	{
		if (nShowMenu>=9 && nShowMenu<=22)
			AddTileList(tileList, nShowMenu - 9);
		else if (nShowMenu>=27 && nShowMenu<=44)
			DelTileList(tileList, nShowMenu - 27);
	}
	else if (n == 47)
	{
		ShellExecute(NULL, TEXT("runas"), pszpath, NULL, NULL, SW_SHOW);
	}
	else if (n == 48)
	{
		lstrcpyn(&sz[0], TEXT("/select,"), MAX_PATH + 8);
		lstrcpyn(&sz[8], pszpath, MAX_PATH);
		ShellExecute(NULL, NULL, TEXT("explorer.exe"), sz, NULL, SW_SHOW);
	}
}

//
// FileList
//
void GetFileList(FILELIST *pfl)
{
	HRESULT hr;
	TCHAR *psz;
	IShellItem *psi;
	IEnumShellItems *pesi;
	IShellItem *psisub;
	SFGAOF sfg;
	SHFILEINFO sfi;
	FILELIST fl;
	UINT u;
	int i, m, n, cmp;

	if (!pfl || pfl->pfl)
		return;

	psz = pfl->pszpath;
	psi = NULL;
	pesi = NULL;
	psisub = NULL;
	u = SHGFI_SYSICONINDEX;
	m = 0;

start:
	ZeroMemory(&fl, sizeof(FILELIST));
	hr = SHCreateItemFromParsingName(psz, NULL, IID_PPV_ARGS(&psi));
	if (FAILED(hr))
		goto end;

	hr = psi->BindToHandler(NULL, BHID_EnumItems, IID_PPV_ARGS(&pesi));
	if (FAILED(hr))
		goto end;

	for (;;)
	{
		if (pfl->nfolder+pfl->nfile >= m)
		{
			m = m + 10;
			n = m * sizeof(FILELIST);
			pfl->pfl = (FILELIST *)CoTaskMemRealloc(pfl->pfl, n);
			if (!pfl->pfl)
				break;
		}

		if (psisub)
		{
			psisub->Release();
			psisub = NULL;
		}
		hr = pesi->Next(1, &psisub, NULL);
		if (hr != S_OK)
			break;
		hr = psisub->GetAttributes(SFGAO_FOLDER | SFGAO_HIDDEN, &sfg);
		if (FAILED(hr))
			break;
		if (sfg & SFGAO_HIDDEN)
			continue;
		hr = psisub->GetDisplayName(SIGDN_NORMALDISPLAY, &fl.pszname);
		if (FAILED(hr))
			break;
		hr = psisub->GetDisplayName(SIGDN_FILESYSPATH, &fl.pszpath);
		if (FAILED(hr))
			break;
		if (!SHGetFileInfo(fl.pszpath, 0, &sfi, sizeof(SHFILEINFO), u))
			break;
		fl.iicon = sfi.iIcon;

		cmp = 1;
		if (sfg & SFGAO_FOLDER)
		{
			fl.bfolder = TRUE;
			for (i=0; i<pfl->nfolder; i++)
			{
				cmp = lstrcmp(fl.pszname, pfl->pfl[i].pszname);
				if (cmp == 0)
				{
					CoTaskMemFree(fl.pszname);
					pfl->pfl[i].pszpath2 = fl.pszpath;
					pfl->nfolder--;
					break;
				}
				if (cmp < 0)
					break;
			}
			if (cmp)
			{
				for (n=pfl->nfolder+pfl->nfile; n>i; n--)
					pfl->pfl[n] = pfl->pfl[n-1];
				pfl->pfl[i] = fl;
			}
			pfl->nfolder++;
		}
		else
		{
			fl.bfolder = FALSE;
			for (i=pfl->nfolder; i<pfl->nfolder+pfl->nfile; i++)
			{
				cmp = lstrcmp(fl.pszname, pfl->pfl[i].pszname);
				if (cmp <= 0)
				{
					for (n=pfl->nfolder+pfl->nfile; n>i; n--)
						pfl->pfl[n] = pfl->pfl[n-1];
					pfl->pfl[i] = fl;
					break;
				}
			}
			if (cmp > 0)
				pfl->pfl[i] = fl;
			pfl->nfile++;
		}
		ZeroMemory(&fl, sizeof(FILELIST));
	}

end:
	if (fl.pszname)
	{
		CoTaskMemFree(fl.pszname);
		fl.pszname = NULL;
	}
	if (fl.pszpath)
	{
		CoTaskMemFree(fl.pszpath);
		fl.pszpath = NULL;
	}
	if (psisub)
	{
		psisub->Release();
		psisub = NULL;
	}
	if (pesi)
	{
		pesi->Release();
		pesi = NULL;
	}
	if (psi)
	{
		psi->Release();
		psi = NULL;
	}
	if (psz == pfl->pszpath)
	{
		psz = pfl->pszpath2;
		if (psz)
			goto start;
	}

	if (pfl->pfl)
	{
		if (pfl->nfolder==0 && pfl->nfile==0)
		{
			n = (textList[6].len + 1) * sizeof(TCHAR);
			ZeroMemory(&pfl->pfl[0], sizeof(FILELIST));
			pfl->pfl[0].pszname = (TCHAR *)CoTaskMemAlloc(n);
			if (pfl->pfl[0].pszname)
			{
				pfl->nfile = 1;
				lstrcpy(pfl->pfl[0].pszname, textList[6].str);
			}
		}

		n = pfl->nfolder + pfl->nfile;
		if (n < m)
		{
			n *= sizeof(FILELIST);
			pfl->pfl = (FILELIST *)CoTaskMemRealloc(pfl->pfl, n);
		}
	}
}

void DrawFileList(FILELIST *pfl, HDC *phdc, INT *px)
{
	RECT rc, rt;
	IMAGELISTDRAWPARAMS imldp;
	UINT u;
	DTTOPTS opt;
	HTHEME htm;
	int i, n;

	if (!pfl || !pfl->pfl)
		return;
	
	ZeroMemory(&imldp, sizeof(IMAGELISTDRAWPARAMS));
	imldp.cbSize = sizeof(IMAGELISTDRAWPARAMS);
	imldp.hdcDst = *phdc;
	imldp.rgbBk = CLR_NONE;
	ZeroMemory(&opt, sizeof(DTTOPTS));
	opt.dwSize = sizeof(DTTOPTS);
	opt.dwFlags = DTT_TEXTCOLOR;
	opt.crText = 0x000000;
	htm = hFontTheme;
	for (i=0; i<pfl->nfolder+pfl->nfile; i++)
	{
		nCountItem++;
		if (phdc) //draw filelist
		{
			if (nCountItem > nFirstItem && nCountItem < nFirstItem+15)
			{
				n = nCountItem - nFirstItem - 1;
				pfileList[n] = &pfl->pfl[i];

				n = n + 9;
				rc.left = rcPane[n].left + rcPane[9].top + *px;
				rc.top = rcPane[n].top + rcPane[9].top;
				rc.bottom = rcPane[n].bottom - rcPane[9].top;
				rc.right = rc.left + rc.bottom - rc.top;
				FillColor(*phdc, &rc, bTransparent, 0);

				if (pfl->pfl[i].pszpath)
				{
					imldp.x = (int)rc.left;
					imldp.y = (int)rc.top;
					imldp.i = pfl->pfl[i].iicon;
					pfileImgList->Draw(&imldp);
				}

				n = lstrlen(pfl->pfl[i].pszname);
				rc.left = rc.right + rcPane[9].top;
				rc.right = rcPane[9].right - rcPane[9].top;
				rt = rc;
				u = DT_CALCRECT | DT_SINGLELINE;
				opt.dwFlags = DTT_CALCRECT;
				DrawThemeTextEx(htm, *phdc, 1, 1, pfl->pfl[i].pszname, n, u, &rt, &opt);
				u = rt.right>rc.right ? DT_WORDBREAK : DT_SINGLELINE|DT_VCENTER;
				opt.dwFlags = DTT_TEXTCOLOR;
				DrawThemeTextEx(htm, *phdc, 1, 1, pfl->pfl[i].pszname, n, u, &rc, &opt);
			}
		}

		if (pfl->pfl[i].pfl)
		{
			if (px) *px += (rcPane[3].left / 3);
			DrawFileList(&pfl->pfl[i], phdc, px);
			if (px) *px -= (rcPane[3].left / 3);
		}
	}
}

void FreeFileList(FILELIST *pfl)
{
	if (!pfl || !pfl->pfl)
		return;

	for (int i=0; i<pfl->nfolder+pfl->nfile; i++)
	{
		if (pfl->pfl[i].pszname)
		{
			CoTaskMemFree(pfl->pfl[i].pszname);
			pfl->pfl[i].pszname = NULL;
		}
		if (pfl->pfl[i].pszpath)
		{
			CoTaskMemFree(pfl->pfl[i].pszpath);
			pfl->pfl[i].pszpath = NULL;
		}
		if (pfl->pfl[i].pszpath2)
		{
			CoTaskMemFree(pfl->pfl[i].pszpath2);
			pfl->pfl[i].pszpath2 = NULL;
		}
		FreeFileList(&pfl->pfl[i]);
	}
	nCountItem -= pfl->nfolder;
	nCountItem -= pfl->nfile;
	pfl->nfolder = 0;
	pfl->nfile = 0;
	CoTaskMemFree(pfl->pfl);
	pfl->pfl = NULL;
}

//
// TileList
//
void GetTileList(TILELIST *ptl)
{
	DWORD cb;
	TCHAR sz[5437];
	SHFILEINFO sfi;
	UINT u;
	int i, n;

	cb = sizeof(sz);
	if (RegGetValue(HKEY_CURRENT_USER, szSetupKey, TEXT("TileList"),
		RRF_RT_REG_MULTI_SZ, NULL, &sz, &cb))
		return;

	u = SHGFI_SYSICONINDEX;
	for (i=0,n=0; i<18; i++)
	{
		if (-1 == _stscanf_s(&sz[n], _T("%[^,],%[^,]"),
			ptl[i].szname, 40, ptl[i].szpath, 260))
			break;
		ptl[i].cchname = lstrlen(ptl[i].szname);
		ptl[i].cchpath = lstrlen(ptl[i].szpath);
		if (ptl[i].cchpath)
			if (SHGetFileInfo(ptl[i].szpath, 0, &sfi, sizeof(SHFILEINFO), u))
				ptl[i].iicon = sfi.iIcon;
		n = n + ptl[i].cchname + ptl[i].cchpath + 2;
	}
}

void AddTileList(TILELIST *ptl, INT n)
{
	SHFILEINFO sfi;
	UINT u;
	int i;

	u = SHGFI_SYSICONINDEX;
	for (i=0; i<18; i++)
	{
		if (ptl[i].cchpath)
			continue;
		lstrcpyn(ptl[i].szname, pfileList[n]->pszname, 40);
		lstrcpyn(ptl[i].szpath, pfileList[n]->pszpath, 260);
		ptl[i].cchname = lstrlen(ptl[i].szname);
		ptl[i].cchpath = lstrlen(ptl[i].szpath);
		if (ptl[i].cchpath)
			if (SHGetFileInfo(ptl[i].szpath, 0, &sfi, sizeof(SHFILEINFO), u))
				ptl[i].iicon = sfi.iIcon;
		SetTileList(ptl);
		break;
	}
}

void DelTileList(TILELIST *ptl, INT n)
{
	ptl[n].szname[0] = TEXT('\0');
	ptl[n].szpath[0] = TEXT('\0');
	ptl[n].cchname = 0;
	ptl[n].cchpath = 0;
	ptl[n].iicon = 0;
	SetTileList(ptl);
}

void SetTileList(TILELIST *ptl)
{
	DWORD cb;
	TCHAR sz[5437];
	int i;

	cb = 0;
	for (i=0; i<18; i++)
	{
		_stprintf_s(&sz[cb], 5436-cb, _T("%s,%s"),
			ptl[i].szname, ptl[i].szpath);
		cb = cb + ptl[i].cchname + ptl[i].cchpath + 2;
	}
	sz[cb++] = TEXT('\0');
	cb = cb * sizeof(TCHAR);
	RegSetKeyValue(HKEY_CURRENT_USER, szSetupKey, TEXT("TileList"),
		REG_MULTI_SZ, &sz, cb);
}

//
// Hook
//
void SetHook(BOOL bSet)
{
	HWND hwnd;
	HMODULE hmod;
	
	if (bSet)
	{
		hRebarTheme = (HTHEME)0x3000b;
		hTaskbarTheme = (HTHEME)0x2000a;
		hTaskListTheme = (HTHEME)0x4000d;
		hTrayClockTheme = (HTHEME)0x1000f;
		hwnd = FindWindowEx(hRebarWnd, NULL, TEXT("MSTaskSwWClass"), NULL);
		if (hwnd)
			hTaskListWnd = FindWindowEx(hwnd, NULL, TEXT("MSTaskListWClass"), NULL);
		if (hTrayNotifyWnd)
			hTrayClockWnd = FindWindowEx(hTrayNotifyWnd, NULL, TEXT("TrayClockWClass"), NULL);
		hmod = GetModuleHandle(TEXT("user32.dll"));
		if (hmod)
			fnSetWindowComposition = GetProcAddress(hmod, "SetWindowCompositionAttribute");

		HookApi(LoadLibraryExW, NewLoadLibraryExW, byLoadLibraryExW, TRUE);
		HookApi(OpenThemeData, NewOpenThemeData, byOpenThemeData, TRUE);
		HookApi(DrawThemeText, NewDrawThemeText, byDrawThemeText, TRUE);
		HookApi(DrawThemeTextEx, NewDrawThemeTextEx, byDrawThemeTextEx, TRUE);
		HookApi(DrawThemeBackground, NewDrawThemeBackground, byDrawThemeBackground, 2);
		HookApi(fnSetWindowComposition, NewSetWindowComposition, bySetWindowComposition, TRUE);
	}
	else
	{
		HookApi(LoadLibraryExW, NewLoadLibraryExW, byLoadLibraryExW, FALSE);
		HookApi(OpenThemeData, NewOpenThemeData, byOpenThemeData, FALSE);
		HookApi(DrawThemeText, NewDrawThemeText, byDrawThemeText, FALSE);
		HookApi(DrawThemeTextEx, NewDrawThemeTextEx, byDrawThemeTextEx, FALSE);
		HookApi(DrawThemeBackground, NewDrawThemeBackground, byDrawThemeBackground, -2);
		HookApi(fnSetWindowComposition, NewSetWindowComposition, bySetWindowComposition, FALSE);
	}

	RedrawWindow(hTaskbarWnd, NULL, NULL, RDW_INVALIDATE | RDW_ALLCHILDREN);
}

void HookApi(LPVOID lpOldFunc, LPVOID lpNewFunc, PBYTE pbyFunc, BOOL fHook)
{
	DWORD dw, dw2;

	if (VirtualProtect(lpOldFunc, 5, PAGE_EXECUTE_READWRITE, &dw))
	{
		if (fHook > 0)
		{
			if (pbyFunc[5] != 0xe9)
			{
				CopyMemory(pbyFunc, lpOldFunc, 5);
				pbyFunc[5] = 0xe9;
				*(UINT32 *)&pbyFunc[6] = (UINT32)((PBYTE)lpNewFunc - (PBYTE)lpOldFunc - 5);
			}
			CopyMemory(lpOldFunc, &pbyFunc[5], 5);
			if (fHook == 2)
			{
				*(UINT32 *)&pbyFunc[6] = (UINT32)((PBYTE)lpOldFunc - pbyFunc - 5);
				VirtualProtect(pbyFunc, 10, PAGE_EXECUTE_READWRITE, &dw2);
			}
		}
		else
		{
			if (pbyFunc[5] == 0xe9)
				CopyMemory(lpOldFunc, pbyFunc, 5);
			if (fHook == -2)
				VirtualProtect(pbyFunc, 10, PAGE_READWRITE, &dw2);
		}
		VirtualProtect(lpOldFunc, 5, dw, &dw2);
	}
}

HMODULE WINAPI NewLoadLibraryExW(LPCWSTR lpLibFileName, HANDLE hFile, DWORD dwFlags)
{
	HMODULE hmod;

	if (bDisableRibbon && wcsstr(lpLibFileName, L"UIRibbonRes.dll"))
	{
		SetLastError(2);
		return NULL;
	}

	HookApi(LoadLibraryExW, NewLoadLibraryExW, byLoadLibraryExW, FALSE);
	hmod = LoadLibraryExW(lpLibFileName, hFile, dwFlags);
	HookApi(LoadLibraryExW, NewLoadLibraryExW, byLoadLibraryExW, TRUE);

	return hmod;
}

HTHEME WINAPI NewOpenThemeData(HWND hWnd, LPCWSTR pszClassList)
{
	HTHEME htm;

	HookApi(OpenThemeData, NewOpenThemeData, byOpenThemeData, FALSE);
	htm = OpenThemeData(hWnd, pszClassList);
	HookApi(OpenThemeData, NewOpenThemeData, byOpenThemeData, TRUE);

	if (hWnd)
	{
		if (hWnd == hRebarWnd)
			hRebarTheme = htm;
		else if (hWnd == hTaskbarWnd)
			hTaskbarTheme = htm;
		else if (hWnd == hTaskListWnd)
			hTaskListTheme = htm;
		else if (hWnd == hTrayClockWnd)
			hTrayClockTheme = htm;
	}

	return htm;
}

HRESULT WINAPI NewDrawThemeText(HTHEME hTheme, HDC hdc, int iPartId, int iStateId, LPCWSTR pszText,
								int cchText, DWORD dwTextFlags, DWORD dwTextFlags2, LPRECT pRect)
{
	HRESULT hr;
	DTTOPTS opt;

	if (hTheme==hRebarTheme || hTheme==hTrayClockTheme) //rebar_toolbars and clock text color
	{
		if (dwThemeMode<2 && bTaskbarBlackFont)
		{
			ZeroMemory(&opt, sizeof(DTTOPTS));
			opt.dwSize = sizeof(DTTOPTS);
			opt.dwFlags = DTT_TEXTCOLOR;
			opt.crText = 0x000000;
			return DrawThemeTextEx(hTheme, hdc, iPartId, iStateId, pszText, cchText, dwTextFlags, pRect, &opt);
		}
	}

	HookApi(DrawThemeText, NewDrawThemeText, byDrawThemeText, FALSE);
	hr = DrawThemeText(hTheme, hdc, iPartId, iStateId, pszText, cchText, dwTextFlags, dwTextFlags2, pRect);
	HookApi(DrawThemeText, NewDrawThemeText, byDrawThemeText, TRUE);

	return hr;
}

HRESULT WINAPI NewDrawThemeTextEx(HTHEME hTheme, HDC hdc, int iPartId, int iStateId, LPCWSTR pszText,
								  int cchText, DWORD dwTextFlags, LPRECT pRect, const DTTOPTS *pOptions)
{
	HRESULT hr;
	const DTTOPTS *popt;
	DTTOPTS opt;

	popt = pOptions;
	if (hTheme==hTaskListTheme || hTheme==hTrayClockTheme) //tasklist and input_indicator text color
	{
		if (dwThemeMode<2 && bTaskbarBlackFont && popt)
		{
			CopyMemory(&opt, popt, popt->dwSize<sizeof(DTTOPTS) ? popt->dwSize : sizeof(DTTOPTS));
			opt.dwFlags |= DTT_TEXTCOLOR;
			opt.crText = 0x000000;
			popt = &opt;
		}
	}

	HookApi(DrawThemeTextEx, NewDrawThemeTextEx, byDrawThemeTextEx, FALSE);
	hr = DrawThemeTextEx(hTheme, hdc, iPartId, iStateId, pszText, cchText, dwTextFlags, pRect, popt);
	HookApi(DrawThemeTextEx, NewDrawThemeTextEx, byDrawThemeTextEx, TRUE);

	return hr;
}

HRESULT WINAPI NewDrawThemeBackground(HTHEME hTheme, HDC hdc, int iPartId, int iStateId,
									  LPRECT pRect, LPRECT pClipRect)
{
	HRESULT hr;
	HBRUSH hbr;
	
	if (dwThemeMode<1 && bTaskbarMask && hTheme==hTaskbarTheme) //taskbar mask background
		return S_OK;

	if (dwThemeMode<1 && bTaskbarMask && hTheme==hTaskListTheme) //taskbar tasklist background
	{
		switch (iPartId)
		{
		case 5://RP_CHEVRONVERT
		case 6://RP_BACKGROUND
		case 7://RP_SPLITTER
		case 8://RP_SPLITTERVERT
			if (iStateId == 1 || iStateId == 2)
				return S_OK;
			break;
		default:
			break;
		}
	}

	if (dwThemeMode<1 && bDisableRibbon && iPartId==6 && iStateId==0) //explorer rebar background
	{
		if (GetCurrentThreadId() != GetWindowThreadProcessId(hRebarWnd, NULL))
		{
			hbr = CreateSolidBrush(0xf7f6f5);
			if (hbr)
			{
				FillRect(hdc, pRect, hbr);
				DeleteObject(hbr);
				return S_OK;
			}
		}
	}

	typedef HRESULT (WINAPI *FN)(HTHEME, HDC, int, int, LPRECT, LPRECT);
	hr = ((FN)&byDrawThemeBackground)(hTheme, hdc, iPartId, iStateId, pRect, pClipRect);

	return hr;
}

BOOL WINAPI NewSetWindowComposition(HWND hWnd, const void *pWcad)
{
	BOOL br;
	struct WINDOWCOMPOSITIONATTRIBDATA {DWORD dwAttrib; void *pvData; UINT cbData;};
	struct ACCENT_POLICY {DWORD dwState; DWORD dwFlags; DWORD dwColor; DWORD dwAniId;};
	typedef BOOL (WINAPI *FN)(HWND, const void *);
	const WINDOWCOMPOSITIONATTRIBDATA *pwcad;
	WINDOWCOMPOSITIONATTRIBDATA wcad;
	ACCENT_POLICY ap;

	pwcad = (const WINDOWCOMPOSITIONATTRIBDATA *)pWcad;
	if (dwThemeMode<2 && bTaskbarTransparent && hWnd==hTaskbarWnd)
	{
		if (pwcad && pwcad->dwAttrib==19)
		{
			if (dwOSVersion > 6)
				ap.dwState = 4; //Win10
			else if (hOrigStartWnd)
				ap.dwState = 3; //Win81
			else
				ap.dwState = 5; //Win80
			ap.dwFlags = 19;
			ap.dwColor = 0;
			ap.dwAniId = 0;
			wcad.dwAttrib = 19;
			wcad.pvData = &ap;
			wcad.cbData = sizeof(ACCENT_POLICY);
			pwcad = &wcad;
		}
	}
	if (hWnd && hWnd==hPaneWnd)
	{
		if (!pwcad)
		{
			if (!bTransparent)
				ap.dwState = 0;
			else if (dwOSVersion > 6)
				ap.dwState = 4; //Win10
			else if (hOrigStartWnd)
				ap.dwState = 2; //Win81
			else
				ap.dwState = 4; //Win80
			ap.dwFlags = 19;
			ap.dwColor = 0x00ffffff;
			ap.dwAniId = 0;
			wcad.dwAttrib = 19;
			wcad.pvData = &ap;
			wcad.cbData = sizeof(ACCENT_POLICY);
			pwcad = &wcad;
		}
	}

	HookApi(fnSetWindowComposition, NewSetWindowComposition, bySetWindowComposition, FALSE);
	br = ((FN)fnSetWindowComposition)(hWnd, pwcad);
	HookApi(fnSetWindowComposition, NewSetWindowComposition, bySetWindowComposition, TRUE);

	return br;
}