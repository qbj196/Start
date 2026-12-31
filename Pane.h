#pragma once


struct FILELIST {
	TCHAR *pszname;
	TCHAR *pszpath;
	TCHAR *pszpath2;
	BOOL bfolder;
	INT nfolder;
	INT nfile;
	INT iicon;

	FILELIST *pfl;
};

struct TILELIST {
	TCHAR szname[40];
	TCHAR szpath[MAX_PATH];
	INT cchname;
	INT cchpath;
	INT iicon;
};

struct TEXTLIST {
	TCHAR str[40];
	INT len;
};

HRESULT CreatePane();
void MovePane();
void ShowPane();
void ClosePane();
void FillColor(HDC, RECT *, BOOL, INT);