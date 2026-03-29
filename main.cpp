// Legacy Drag-and-Drop Application (TYMED_HGLOBAL only for CFSTR_FILECONTENTS)
// This simulates older applications like legacy Outlook that only support
// global memory (TYMED_HGLOBAL) instead of streams (TYMED_ISTREAM)

#include <windows.h>
#include <ole2.h>
#include <shlobj.h>
#include <gdiplus.h>
#include <stdio.h>
#include <vector>
#include <string>

#pragma comment(lib, "gdiplus.lib")

using namespace Gdiplus;

// Control identifiers
#define ID_DROP_TARGET_LABEL 101
#define ID_DROP_RESULT_TEXTBOX 102
#define ID_IMAGE_VIEWER 103

// Global logging function
void Log(const wchar_t* format, ...)
{
    wchar_t buffer[512];
    va_list args;
    va_start(args, format);
    vswprintf_s(buffer, 512, format, args);
    va_end(args);
    OutputDebugString(buffer);
}

// Forward declaration
class DropTarget;

// Global variables
HWND g_hDropTargetLabel = NULL;
HWND g_hDropResultTextBox = NULL;
HWND g_hImageViewer = NULL;
HBITMAP g_hCurrentBitmap = NULL;
DropTarget* g_pDropTarget = NULL;

// LegacyDropTarget: Implements IDropTarget that ONLY accepts TYMED_HGLOBAL for file contents
// This simulates legacy applications (like old Outlook) that don't support IStream
class DropTarget : public IDropTarget
{
private:
    LONG m_refCount;
    HWND m_hwnd;

public:
    DropTarget(HWND hwnd) : m_refCount(1), m_hwnd(hwnd) {}

    STDMETHODIMP QueryInterface(REFIID riid, void** ppv)
    {
        if (riid == IID_IUnknown || riid == IID_IDropTarget)
        {
            *ppv = this;
            AddRef();
            return S_OK;
        }
        *ppv = NULL;
        return E_NOINTERFACE;
    }

    STDMETHODIMP_(ULONG) AddRef()
    {
        return InterlockedIncrement(&m_refCount);
    }

    STDMETHODIMP_(ULONG) Release()
    {
        LONG count = InterlockedDecrement(&m_refCount);
        if (count == 0)
        {
            delete this;
            return 0;
        }
        return count;
    }

    STDMETHODIMP DragEnter(IDataObject* pDataObject, DWORD grfKeyState, POINTL pt, DWORD* pdwEffect)
    {
        Log(L"\n=== LEGACY DROP TARGET: DragEnter ===\n");
        
        // Check for CFSTR_FILEDESCRIPTOR (we only accept virtual files with HGLOBAL)
        CLIPFORMAT cfFileDescriptor = (CLIPFORMAT)RegisterClipboardFormat(CFSTR_FILEDESCRIPTOR);
        FORMATETC fmtFileDesc = { cfFileDescriptor, NULL, DVASPECT_CONTENT, -1, TYMED_HGLOBAL };
        HRESULT hrFile = pDataObject->QueryGetData(&fmtFileDesc);
        
        Log(L"QueryGetData(CFSTR_FILEDESCRIPTOR) returned: 0x%08X\n", hrFile);
        
        if (hrFile == S_OK)
        {
            // Now check if CFSTR_FILECONTENTS with HGLOBAL is available
            CLIPFORMAT cfFileContents = (CLIPFORMAT)RegisterClipboardFormat(CFSTR_FILECONTENTS);
            FORMATETC fmtContentsHGlobal = { cfFileContents, NULL, DVASPECT_CONTENT, 0, TYMED_HGLOBAL };
            HRESULT hrContents = pDataObject->QueryGetData(&fmtContentsHGlobal);
            
            Log(L"QueryGetData(CFSTR_FILECONTENTS, TYMED_HGLOBAL) returned: 0x%08X\n", hrContents);
            
            if (hrContents == S_OK)
            {
                *pdwEffect = DROPEFFECT_COPY;
                Log(L"LEGACY: Accepting drop (TYMED_HGLOBAL supported)\n");
                return S_OK;
            }
            else
            {
                Log(L"LEGACY: Rejecting - TYMED_HGLOBAL not supported!\n");
            }
        }
        
        // Also check for CF_HDROP
        FORMATETC fmtHDrop = { CF_HDROP, NULL, DVASPECT_CONTENT, -1, TYMED_HGLOBAL };
        if (pDataObject->QueryGetData(&fmtHDrop) == S_OK)
        {
            *pdwEffect = DROPEFFECT_COPY;
            Log(L"LEGACY: Accepting CF_HDROP\n");
            return S_OK;
        }
        
        *pdwEffect = DROPEFFECT_NONE;
        Log(L"LEGACY: No supported format\n");
        return S_OK;
    }

    STDMETHODIMP DragOver(DWORD grfKeyState, POINTL pt, DWORD* pdwEffect)
    {
        *pdwEffect = DROPEFFECT_COPY;
        return S_OK;
    }

    STDMETHODIMP DragLeave()
    {
        Log(L"LEGACY: DragLeave\n");
        return S_OK;
    }

    STDMETHODIMP Drop(IDataObject* pDataObject, DWORD grfKeyState, POINTL pt, DWORD* pdwEffect)
    {
        Log(L"\n=== LEGACY DROP TARGET: Drop Started ===\n");
        
        *pdwEffect = DROPEFFECT_COPY;
        
        // Try CFSTR_FILECONTENTS with TYMED_HGLOBAL ONLY (legacy mode)
        CLIPFORMAT cfFileDescriptor = (CLIPFORMAT)RegisterClipboardFormat(CFSTR_FILEDESCRIPTOR);
        CLIPFORMAT cfFileContents = (CLIPFORMAT)RegisterClipboardFormat(CFSTR_FILECONTENTS);
        
        FORMATETC fmtFileDesc = { cfFileDescriptor, NULL, DVASPECT_CONTENT, -1, TYMED_HGLOBAL };
        STGMEDIUM stgFileDesc = {};
        
        if (pDataObject->GetData(&fmtFileDesc, &stgFileDesc) == S_OK)
        {
            Log(L"LEGACY: GetData(CFSTR_FILEDESCRIPTOR) succeeded\n");
            
            FILEGROUPDESCRIPTOR* pFGD = (FILEGROUPDESCRIPTOR*)GlobalLock(stgFileDesc.hGlobal);
            if (pFGD && pFGD->cItems > 0)
            {
                std::wstring fileName = pFGD->fgd[0].cFileName;
                DWORD fileSize = pFGD->fgd[0].nFileSizeLow;
                
                Log(L"LEGACY: File: %s, Size: %d bytes\n", fileName.c_str(), fileSize);
                
                GlobalUnlock(stgFileDesc.hGlobal);
                ReleaseStgMedium(&stgFileDesc);
                
                // *** LEGACY MODE: Request TYMED_HGLOBAL ONLY (no IStream support) ***
                FORMATETC fmtFileContents = { cfFileContents, NULL, DVASPECT_CONTENT, 0, TYMED_HGLOBAL };
                STGMEDIUM stgFileContents = {};
                
                Log(L"LEGACY: Requesting CFSTR_FILECONTENTS with TYMED_HGLOBAL (no IStream!)\n");
                
                HRESULT hr = pDataObject->GetData(&fmtFileContents, &stgFileContents);
                
                if (hr == S_OK)
                {
                    Log(L"LEGACY: GetData(CFSTR_FILECONTENTS, TYMED_HGLOBAL) succeeded!\n");
                    
                    // Read data from HGLOBAL
                    HGLOBAL hGlobal = stgFileContents.hGlobal;
                    SIZE_T dataSize = GlobalSize(hGlobal);
                    
                    void* pData = GlobalLock(hGlobal);
                    if (pData && dataSize > 0)
                    {
                        std::vector<BYTE> imageData((BYTE*)pData, (BYTE*)pData + dataSize);
                        GlobalUnlock(hGlobal);
                        
                        Log(L"LEGACY: Read %zu bytes from HGLOBAL\n", imageData.size());
                        
                        // Display in text box
                        if (g_hDropResultTextBox)
                        {
                            wchar_t info[256];
                            swprintf_s(info, L"LEGACY: Received file via HGLOBAL: %s (%d bytes)", 
                                fileName.c_str(), (int)imageData.size());
                            SetWindowText(g_hDropResultTextBox, info);
                        }
                        
                        // Try to load as bitmap (legacy mode: write to temp file first)
                        if (g_hImageViewer && !imageData.empty())
                        {
                            wchar_t tempPath[MAX_PATH];
                            wchar_t tempFile[MAX_PATH];
                            
                            GetTempPath(MAX_PATH, tempPath);
                            GetTempFileName(tempPath, L"IMG", 0, tempFile);
                            
                            Log(L"LEGACY: Writing data to temp file: %s\n", tempFile);
                            
                            HANDLE hFile = CreateFile(tempFile, GENERIC_WRITE, 0, NULL, 
                                CREATE_ALWAYS, FILE_ATTRIBUTE_TEMPORARY, NULL);
                            
                            if (hFile != INVALID_HANDLE_VALUE)
                            {
                                DWORD bytesWritten;
                                WriteFile(hFile, imageData.data(), (DWORD)imageData.size(), &bytesWritten, NULL);
                                CloseHandle(hFile);
                                
                                Log(L"LEGACY: Wrote %d bytes to temp file\n", bytesWritten);
                                
                                Bitmap* pBitmap = Bitmap::FromFile(tempFile);
                                
                                if (pBitmap && pBitmap->GetLastStatus() == Ok)
                                {
                                    UINT width = pBitmap->GetWidth();
                                    UINT height = pBitmap->GetHeight();
                                    
                                    Log(L"LEGACY: Image loaded successfully: %dx%d\n", width, height);
                                    
                                    // Get viewer dimensions
                                    RECT viewerRect;
                                    GetClientRect(g_hImageViewer, &viewerRect);
                                    UINT viewerWidth = viewerRect.right - viewerRect.left;
                                    UINT viewerHeight = viewerRect.bottom - viewerRect.top;
                                    
                                    Log(L"LEGACY: Viewer dimensions: %dx%d\n", viewerWidth, viewerHeight);
                                    
                                    // Calculate scale factor to fit image in viewer while maintaining aspect ratio
                                    float scaleX = (float)viewerWidth / width;
                                    float scaleY = (float)viewerHeight / height;
                                    float scale = (scaleX < scaleY) ? scaleX : scaleY;
                                    
                                    UINT displayWidth = (UINT)(width * scale);
                                    UINT displayHeight = (UINT)(height * scale);
                                    
                                    Log(L"LEGACY: Scaling image to %dx%d (scale factor: %.2f)\n", 
                                        displayWidth, displayHeight, scale);
                                    
                                    // Create a white background bitmap using GDI+ with scaled dimensions
                                    Bitmap* pResultBitmap = new Bitmap(displayWidth, displayHeight, PixelFormat24bppRGB);
                                    Graphics* pGraphics = Graphics::FromImage(pResultBitmap);
                                    
                                    HBITMAP hBitmap = nullptr;
                                    
                                    if (pGraphics)
                                    {
                                        // Set high quality rendering
                                        pGraphics->SetInterpolationMode(InterpolationModeHighQualityBicubic);
                                        pGraphics->SetPixelOffsetMode(PixelOffsetModeHighQuality);
                                        pGraphics->SetCompositingMode(CompositingModeSourceOver);
                                        pGraphics->SetCompositingQuality(CompositingQualityHighQuality);
                                        
                                        // Fill with white background
                                        SolidBrush whiteBrush(Color(255, 255, 255));
                                        pGraphics->FillRectangle(&whiteBrush, 0, 0, displayWidth, displayHeight);
                                        
                                        // Draw the scaled image on top
                                        pGraphics->DrawImage(pBitmap, 0, 0, displayWidth, displayHeight);
                                        
                                        delete pGraphics;
                                    }
                                    
                                    pResultBitmap->GetHBITMAP(Color(255, 255, 255), &hBitmap);
                                    delete pResultBitmap;
                                    
                                    if (hBitmap)
                                    {
                                        if (g_hCurrentBitmap)
                                        {
                                            DeleteObject(g_hCurrentBitmap);
                                        }
                                        
                                        g_hCurrentBitmap = hBitmap;
                                        SendMessage(g_hImageViewer, STM_SETIMAGE, IMAGE_BITMAP, (LPARAM)g_hCurrentBitmap);
                                        
                                        InvalidateRect(g_hImageViewer, NULL, TRUE);
                                        UpdateWindow(g_hImageViewer);
                                        
                                        Log(L"LEGACY: Image displayed successfully\n");
                                    }
                                    
                                    delete pBitmap;
                                }
                                else
                                {
                                    Log(L"LEGACY: Failed to load image from temp file\n");
                                    if (pBitmap) delete pBitmap;
                                }
                                
                                DeleteFile(tempFile);
                            }
                        }
                    }
                    
                    ReleaseStgMedium(&stgFileContents);
                    
                    Log(L"=== LEGACY Drop Completed ===\n\n");
                    return S_OK;
                }
                else
                {
                    Log(L"LEGACY: GetData(CFSTR_FILECONTENTS, TYMED_HGLOBAL) FAILED: 0x%08X\n", hr);
                    Log(L"LEGACY: This app does NOT support TYMED_ISTREAM!\n");
                    
                    if (g_hDropResultTextBox)
                    {
                        SetWindowText(g_hDropResultTextBox, 
                            L"ERROR: Source doesn't support TYMED_HGLOBAL");
                    }
                }
            }
            else
            {
                GlobalUnlock(stgFileDesc.hGlobal);
            }
            
            ReleaseStgMedium(&stgFileDesc);
        }
        
        // Try CF_HDROP as fallback
        FORMATETC fmtHDrop = { CF_HDROP, NULL, DVASPECT_CONTENT, -1, TYMED_HGLOBAL };
        STGMEDIUM stgHDrop = {};
        
        if (pDataObject->GetData(&fmtHDrop, &stgHDrop) == S_OK)
        {
            Log(L"LEGACY: GetData(CF_HDROP) succeeded\n");
            
            DROPFILES* pDropFiles = (DROPFILES*)GlobalLock(stgHDrop.hGlobal);
            if (pDropFiles)
            {
                wchar_t* pFiles = (wchar_t*)((BYTE*)pDropFiles + pDropFiles->pFiles);
                std::wstring filePath = pFiles;
                
                Log(L"LEGACY: Received CF_HDROP file: %s\n", filePath.c_str());
                
                if (g_hDropResultTextBox)
                {
                    wchar_t info[512];
                    swprintf_s(info, L"LEGACY: Received CF_HDROP: %s", filePath.c_str());
                    SetWindowText(g_hDropResultTextBox, info);
                }
                
                GlobalUnlock(stgHDrop.hGlobal);
                
                // Load and display image
                if (g_hImageViewer && !filePath.empty())
                {
                    Bitmap* pBitmap = Bitmap::FromFile(filePath.c_str());
                    
                    if (pBitmap && pBitmap->GetLastStatus() == Ok)
                    {
                        UINT width = pBitmap->GetWidth();
                        UINT height = pBitmap->GetHeight();
                        
                        Log(L"LEGACY: CF_HDROP: Image loaded successfully: %dx%d\n", width, height);
                        
                        // Get viewer dimensions
                        RECT viewerRect;
                        GetClientRect(g_hImageViewer, &viewerRect);
                        UINT viewerWidth = viewerRect.right - viewerRect.left;
                        UINT viewerHeight = viewerRect.bottom - viewerRect.top;
                        
                        Log(L"LEGACY: CF_HDROP: Viewer dimensions: %dx%d\n", viewerWidth, viewerHeight);
                        
                        // Calculate scale factor to fit image in viewer while maintaining aspect ratio
                        float scaleX = (float)viewerWidth / width;
                        float scaleY = (float)viewerHeight / height;
                        float scale = (scaleX < scaleY) ? scaleX : scaleY;
                        
                        UINT displayWidth = (UINT)(width * scale);
                        UINT displayHeight = (UINT)(height * scale);
                        
                        Log(L"LEGACY: CF_HDROP: Scaling image to %dx%d (scale factor: %.2f)\n", 
                            displayWidth, displayHeight, scale);
                        
                        // Create a white background bitmap using GDI+ with scaled dimensions
                        Bitmap* pResultBitmap = new Bitmap(displayWidth, displayHeight, PixelFormat24bppRGB);
                        Graphics* pGraphics = Graphics::FromImage(pResultBitmap);
                        
                        HBITMAP hBitmap = nullptr;
                        
                        if (pGraphics)
                        {
                            // Set high quality rendering
                            pGraphics->SetInterpolationMode(InterpolationModeHighQualityBicubic);
                            pGraphics->SetPixelOffsetMode(PixelOffsetModeHighQuality);
                            pGraphics->SetCompositingMode(CompositingModeSourceOver);
                            pGraphics->SetCompositingQuality(CompositingQualityHighQuality);
                            
                            // Fill with white background
                            SolidBrush whiteBrush(Color(255, 255, 255));
                            pGraphics->FillRectangle(&whiteBrush, 0, 0, displayWidth, displayHeight);
                            
                            // Draw the scaled image on top
                            pGraphics->DrawImage(pBitmap, 0, 0, displayWidth, displayHeight);
                            
                            delete pGraphics;
                        }
                        
                        pResultBitmap->GetHBITMAP(Color(255, 255, 255), &hBitmap);
                        delete pResultBitmap;
                        
                        if (hBitmap)
                        {
                            if (g_hCurrentBitmap)
                            {
                                DeleteObject(g_hCurrentBitmap);
                            }
                            
                            g_hCurrentBitmap = hBitmap;
                            SendMessage(g_hImageViewer, STM_SETIMAGE, IMAGE_BITMAP, (LPARAM)g_hCurrentBitmap);
                            
                            InvalidateRect(g_hImageViewer, NULL, TRUE);
                            UpdateWindow(g_hImageViewer);
                        }
                        
                        delete pBitmap;
                    }
                }
            }
            
            ReleaseStgMedium(&stgHDrop);
            
            Log(L"=== LEGACY Drop Completed ===\n\n");
            return S_OK;
        }
        
        Log(L"LEGACY: No supported format found\n");
        *pdwEffect = DROPEFFECT_NONE;
        return E_FAIL;
    }
};

LRESULT CALLBACK WindowProc(HWND hwnd, UINT uMsg, WPARAM wParam, LPARAM lParam)
{
    switch (uMsg)
    {
    case WM_CREATE:
        {
            // Create info label
            CreateWindowEx(
                0,
                L"STATIC",
                L"Legacy Drop Target (TYMED_HGLOBAL ONLY)",
                WS_CHILD | WS_VISIBLE | SS_CENTER,
                50, 30, 300, 20,
                hwnd,
                NULL,
                ((LPCREATESTRUCT)lParam)->hInstance,
                NULL
            );
            
            CreateWindowEx(
                0,
                L"STATIC",
                L"Simulates legacy apps like old Outlook",
                WS_CHILD | WS_VISIBLE | SS_CENTER,
                50, 50, 300, 20,
                hwnd,
                NULL,
                ((LPCREATESTRUCT)lParam)->hInstance,
                NULL
            );

            // Create drop target
            g_hDropTargetLabel = CreateWindowEx(
                WS_EX_CLIENTEDGE,
                L"EDIT",
                L"Drop Target (HGLOBAL only)",
                WS_CHILD | WS_VISIBLE | ES_CENTER | ES_READONLY | WS_BORDER,
                50, 80, 300, 30,
                hwnd,
                (HMENU)ID_DROP_TARGET_LABEL,
                ((LPCREATESTRUCT)lParam)->hInstance,
                NULL
            );

            // Register drop target
            if (g_hDropTargetLabel)
            {
                g_pDropTarget = new DropTarget(g_hDropTargetLabel);
                RegisterDragDrop(g_hDropTargetLabel, g_pDropTarget);
            }

            // Create result label
            CreateWindowEx(
                0,
                L"STATIC",
                L"Drop Result:",
                WS_CHILD | WS_VISIBLE | SS_LEFT,
                50, 120, 300, 15,
                hwnd,
                NULL,
                ((LPCREATESTRUCT)lParam)->hInstance,
                NULL
            );
            
            // Create result textbox
            g_hDropResultTextBox = CreateWindowEx(
                WS_EX_CLIENTEDGE,
                L"EDIT",
                L"",
                WS_CHILD | WS_VISIBLE | WS_BORDER | ES_LEFT | ES_AUTOHSCROLL | ES_READONLY,
                50, 135, 300, 25,
                hwnd,
                (HMENU)ID_DROP_RESULT_TEXTBOX,
                ((LPCREATESTRUCT)lParam)->hInstance,
                NULL
            );
            
            // Create image viewer label
            CreateWindowEx(
                0,
                L"STATIC",
                L"Image Viewer:",
                WS_CHILD | WS_VISIBLE | SS_LEFT,
                50, 170, 300, 15,
                hwnd,
                NULL,
                ((LPCREATESTRUCT)lParam)->hInstance,
                NULL
            );
            
            // Create image viewer
            g_hImageViewer = CreateWindowEx(
                WS_EX_CLIENTEDGE,
                L"STATIC",
                L"",
                WS_CHILD | WS_VISIBLE | WS_BORDER | SS_BITMAP | SS_CENTERIMAGE,
                50, 185, 300, 200,
                hwnd,
                (HMENU)ID_IMAGE_VIEWER,
                ((LPCREATESTRUCT)lParam)->hInstance,
                NULL
            );
        }
        return 0;

    case WM_DESTROY:
        if (g_hCurrentBitmap)
        {
            DeleteObject(g_hCurrentBitmap);
            g_hCurrentBitmap = NULL;
        }
        
        if (g_hDropTargetLabel)
        {
            RevokeDragDrop(g_hDropTargetLabel);
        }
        
        if (g_pDropTarget)
        {
            g_pDropTarget->Release();
            g_pDropTarget = NULL;
        }
        
        PostQuitMessage(0);
        return 0;

    case WM_PAINT:
        {
            PAINTSTRUCT ps;
            HDC hdc = BeginPaint(hwnd, &ps);

            RECT rect;
            GetClientRect(hwnd, &rect);
            rect.top = 5;
            rect.bottom = 25;
            DrawText(hdc, L"Legacy Drop Target Test", -1, &rect, DT_CENTER | DT_SINGLELINE);

            EndPaint(hwnd, &ps);
        }
        return 0;
    }

    return DefWindowProc(hwnd, uMsg, wParam, lParam);
}

int WINAPI WinMain(HINSTANCE hInstance, HINSTANCE hPrevInstance, LPSTR lpCmdLine, int nCmdShow)
{
    // Initialize GDI+
    GdiplusStartupInput gdiplusStartupInput;
    ULONG_PTR gdiplusToken;
    GdiplusStartup(&gdiplusToken, &gdiplusStartupInput, NULL);
    
    // Initialize COM
    OleInitialize(NULL);

    // Register window class
    const wchar_t CLASS_NAME[] = L"LegacyDropTargetClass";

    WNDCLASS wc = {};
    wc.lpfnWndProc = WindowProc;
    wc.hInstance = hInstance;
    wc.lpszClassName = CLASS_NAME;
    wc.hCursor = LoadCursor(NULL, IDC_ARROW);
    wc.hbrBackground = (HBRUSH)(COLOR_WINDOW + 1);

    RegisterClass(&wc);

    // Create window
    HWND hwnd = CreateWindowEx(
        0,
        CLASS_NAME,
        L"Legacy Drop Target (HGLOBAL only)",
        WS_OVERLAPPEDWINDOW,
        CW_USEDEFAULT, CW_USEDEFAULT,
        400, 450,
        NULL,
        NULL,
        hInstance,
        NULL
    );

    if (hwnd == NULL)
    {
        OleUninitialize();
        GdiplusShutdown(gdiplusToken);
        return 0;
    }

    ShowWindow(hwnd, nCmdShow);

    // Message loop
    MSG msg = {};
    while (GetMessage(&msg, NULL, 0, 0))
    {
        TranslateMessage(&msg);
        DispatchMessage(&msg);
    }

    OleUninitialize();
    GdiplusShutdown(gdiplusToken);
    
    return 0;
}
