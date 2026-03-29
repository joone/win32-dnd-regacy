# Legacy Drag-and-Drop Target Application

This application **simulates legacy drop targets** (like old Outlook) that only support `TYMED_HGLOBAL` for `CFSTR_FILECONTENTS`.

## Purpose

This app demonstrates the behavior of **legacy applications** that:
- ✓ Accept `CFSTR_FILEDESCRIPTOR` (file metadata)
- ✓ Accept `CFSTR_FILECONTENTS` with **TYMED_HGLOBAL only**
- ✗ **Do NOT support** `TYMED_ISTREAM` for file contents

## How to Use

1. **Build this project** (`win32-dnd-legacy.vcxproj`)
2. **Run the application**: `win32-dnd-legacy.exe`
3. **Open Chromium browser** (or any Chromium-based browser like Chrome, Edge, etc.)

4. **Test drag operations**:
   - Drag an image from a web page in Chromium
   - Drop it onto the legacy drop target window
   - Check the debug output to see format negotiation
   - The image will be displayed in the viewer if successfully dropped

## Expected Behavior

### ✓ When source supports TYMED_HGLOBAL:
```
LEGACY: QueryGetData(CFSTR_FILECONTENTS, TYMED_HGLOBAL) returned: 0x00000000 (S_OK)
LEGACY: Accepting drop (TYMED_HGLOBAL supported)
LEGACY: GetData(CFSTR_FILECONTENTS, TYMED_HGLOBAL) succeeded!
LEGACY: Read 79 bytes from HGLOBAL
LEGACY: Image loaded successfully: 16x16
```

### ✗ When source only supports TYMED_ISTREAM:
```
LEGACY: QueryGetData(CFSTR_FILECONTENTS, TYMED_HGLOBAL) returned: 0x80040064 (DV_E_TYMED)
LEGACY: Rejecting - TYMED_HGLOBAL not supported!
ERROR: Source doesn't support TYMED_HGLOBAL
```

## Key Code

The drop target specifically requests `TYMED_HGLOBAL`:

```cpp
// Legacy mode - only accept HGLOBAL
FORMATETC fmtFileContents = { 
    cfFileContents, 
    NULL, 
    DVASPECT_CONTENT, 
    0, 
    TYMED_HGLOBAL  // ⚠ Legacy: No IStream support!
};
```

## Testing with Chromium

When dragging images from Chromium browser to this legacy app:

- **Web images** ✓ Works! (Chromium provides TYMED_HGLOBAL support)
- **Real files** ✓ Works! (via CF_HDROP)

Chromium is a good test source because it supports multiple TYMED formats for compatibility with legacy applications.

## Real-World Applications

This simulates:
- Legacy Outlook (pre-2010)
- Older email clients
- Legacy document management systems
- Custom enterprise apps built before IStream became standard
