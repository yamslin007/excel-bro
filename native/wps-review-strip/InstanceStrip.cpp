// WPS-only instance-loaded UI. No worksheet, script, file, registry or network API.
#define WIN32_LEAN_AND_MEAN
#define NOMINMAX
#include <windows.h>
#include <commctrl.h>
#include <stdint.h>
#include <algorithm>
#pragma comment(lib,"user32.lib")
#pragma comment(lib,"gdi32.lib")
#pragma comment(lib,"comctl32.lib")

static const wchar_t* ReceiverClass=L"ExcelBro.WpsStrip.InstanceUi.v6";
static const wchar_t* BarClass=L"ExcelBro.WpsStrip.Bar.v6";
static const wchar_t* OwnerProperty=L"ExcelBro.WpsStrip.Owner.{5505A843-D689-41E6-8074-5305C28703CB}";
static const ULONG_PTR Magic=0x45425753;
static const UINT VersionMessage=WM_APP+0x51;
static const DWORD ImplementationVersion=0x10006;
enum State { Unavailable=0, Ready=1, ExitRequested=2, Closed=3, Expired=4, OwnerChanged=5, Busy=6, Unsupported=7, Clipped=8 };
#pragma pack(push,1)
struct Command { uint32_t magic,protocol,operation,heightPoints,leaseSeconds,reserved; uint64_t beforeView,afterView; unsigned char nonce[16]; };
struct SheetConfiguration { uint32_t magic,protocol,operation,count,selected,reserved; unsigned char nonce[16]; wchar_t names[8][32]; };
#pragma pack(pop)
static_assert(sizeof(Command)==56,"Fixed UI command must have exact wire size");
static_assert(sizeof(SheetConfiguration)==552,"Fixed navigation metadata size");
static HMODULE moduleHandle;
static HWND receiver,parentHost,beforeView,afterView,beforeBar,afterBar,exitButton;
static HWND sheetList,previousButton,nextButton,positionLabel;
static HWND sheetPopup;
static SheetConfiguration sheets={};
static int requestedSheet=-1;
static HFONT font;
static State state=Closed;
static Command active={};
static ULONG_PTR cookie;
static ULONGLONG expiresAt;
static bool arranging=false,owned=false;
static LRESULT CALLBACK BarProc(HWND,UINT,WPARAM,LPARAM);
static LRESULT CALLBACK Hook(HWND,UINT,WPARAM,LPARAM,UINT_PTR,DWORD_PTR);
static void RequestSheet(int);
static void ToggleSheetPopup();

struct DpiScope { DPI_AWARENESS_CONTEXT old; explicit DpiScope(HWND h):old(SetThreadDpiAwarenessContext(GetWindowDpiAwarenessContext(h))){} ~DpiScope(){if(old)SetThreadDpiAwarenessContext(old);} };
static bool SameClass(HWND h,const wchar_t* expected){wchar_t name[128];return GetClassNameW(h,name,128)>0&&lstrcmpW(name,expected)==0;}
static bool OurWindow(HWND h){DWORD pid=0;return IsWindow(h)&&GetWindowThreadProcessId(h,&pid)==GetCurrentThreadId()&&pid==GetCurrentProcessId();}
static RECT ChildBounds(HWND h,HWND p){RECT r={};GetWindowRect(h,&r);MapWindowPoints(NULL,p,reinterpret_cast<POINT*>(&r),2);return r;}
static bool RectEqual(const RECT&a,const RECT&b){return EqualRect(&a,&b)!=FALSE;}
struct Children { HWND a,b;int count;bool extra; };
static BOOL CALLBACK CountViews(HWND h,LPARAM raw){Children*c=reinterpret_cast<Children*>(raw);if(GetParent(h)==parentHost&&SameClass(h,L"EXCEL7")&&IsWindowVisible(h)){c->count++;if(h!=c->a&&h!=c->b)c->extra=true;}return TRUE;}
static bool PairTopology(){
 if(!OurWindow(parentHost)||!OurWindow(beforeView)||!OurWindow(afterView)||beforeView==afterView||
    !SameClass(parentHost,L"XLDESK")||!SameClass(beforeView,L"EXCEL7")||!SameClass(afterView,L"EXCEL7")||
    GetParent(beforeView)!=parentHost||GetParent(afterView)!=parentHost)return false;
 Children children={beforeView,afterView,0,false};EnumChildWindows(parentHost,CountViews,reinterpret_cast<LPARAM>(&children));
 return children.count==2&&!children.extra;
}
static bool Tagged(){return owned&&PairTopology()&&GetPropW(parentHost,OwnerProperty)==reinterpret_cast<HANDLE>(cookie)&&
 GetPropW(beforeView,OwnerProperty)==reinterpret_cast<HANDLE>(cookie)&&GetPropW(afterView,OwnerProperty)==reinterpret_cast<HANDLE>(cookie);}
static bool InitialPartition(){
 RECT client={};if(!GetClientRect(parentHost,&client)||client.left||client.top||client.right<2||client.bottom<1)return false;
 RECT a=ChildBounds(beforeView,parentHost),b=ChildBounds(afterView,parentHost);
 if(a.left>b.left)std::swap(a,b);
 // ET tiles both windows to floor(width/2); an odd container leaves one
 // unoccupied trailing pixel. Accept only that exact rounding, never a gap,
 // overlap, partially tiled view or an unrelated third view.
 bool complete=b.right==client.right;
 bool etOddRounding=(client.right%2)==1&&a.right==client.right/2&&
                    b.right-b.left==client.right/2&&b.right==client.right-1;
 return a.left==0&&a.top==0&&a.bottom==client.bottom&&b.top==0&&b.bottom==client.bottom&&
        a.right==b.left&&(complete||etOddRounding)&&a.right>0&&b.right>b.left;
}
static bool Place(HWND h,const RECT&r,UINT flags){return SetWindowPos(h,HWND_TOP,r.left,r.top,r.right-r.left,r.bottom-r.top,flags)!=FALSE;}
static bool PlaceChanged(HWND h,const RECT&r,UINT flags){
 return RectEqual(ChildBounds(h,GetParent(h)),r)||Place(h,r,flags);
}
static const wchar_t* Label(bool after){return after?L"修改后 · 原工作簿":L"修改前 · 执行前副本";}
static bool Fits(int width,int height,UINT dpi,bool after){
 HDC dc=GetDC(parentHost);if(!dc)return false;HGDIOBJ old=SelectObject(dc,font);SIZE size={};
 const wchar_t*text=Label(after);bool ok=GetTextExtentPoint32W(dc,text,lstrlenW(text),&size)!=FALSE;
 SelectObject(dc,old);ReleaseDC(parentHost,dc);
 int margin=MulDiv(6,static_cast<int>(dpi),96),button=MulDiv(152,static_cast<int>(dpi),96);
 if(after&&sheets.count)button+=MulDiv(90+58+42+58+24,static_cast<int>(dpi),96);
 return ok&&size.cy<=height&&width>=size.cx+2*margin+(after?button+margin:0)&&height>=MulDiv(32,static_cast<int>(dpi),96);
}
static bool Layout(){
 if(arranging)return true;if(!Tagged())return false;
 DpiScope dpiScope(parentHost);if(!dpiScope.old)return false;
 RECT client={};if(!GetClientRect(parentHost,&client))return false;
 UINT dpi=GetDpiForWindow(parentHost);if(!dpi)return false;
 int height=MulDiv(static_cast<int>(active.heightPoints),static_cast<int>(dpi),72),split=client.right/2;
 if(height<=0||client.bottom<=height||!Fits(split,height,dpi,false)||!Fits(client.right-split,height,dpi,true))return false;
 RECT bars[2]={{0,0,split,height},{split,0,client.right,height}};
 RECT views[2]={{0,height,split,client.bottom},{split,height,client.right,client.bottom}};
 bool changed=!RectEqual(ChildBounds(beforeView,parentHost),views[0])||
              !RectEqual(ChildBounds(afterView,parentHost),views[1]);
 arranging=true;
 bool ok=PlaceChanged(beforeBar,bars[0],SWP_NOACTIVATE)&&PlaceChanged(afterBar,bars[1],SWP_NOACTIVATE)&&
         PlaceChanged(beforeView,views[0],SWP_NOACTIVATE|SWP_NOZORDER|SWP_NOCOPYBITS)&&
         PlaceChanged(afterView,views[1],SWP_NOACTIVATE|SWP_NOZORDER|SWP_NOCOPYBITS);
 int margin=MulDiv(6,static_cast<int>(dpi),96),buttonWidth=MulDiv(152,static_cast<int>(dpi),96);
 RECT buttonRect={bars[1].right-bars[1].left-buttonWidth-margin,margin/2,bars[1].right-bars[1].left-margin,height-margin+margin/2};
 if(ok)ok=PlaceChanged(exitButton,buttonRect,SWP_NOACTIVATE|SWP_NOZORDER);
 if(ok&&sheets.count){int x=bars[1].right-bars[1].left-buttonWidth-margin;
  HWND controls[]={nextButton,positionLabel,previousButton,sheetList};int widths[]={58,42,58,90};
  for(int i=0;i<4&&ok;i++){int width=MulDiv(widths[i],static_cast<int>(dpi),96);x-=width+margin;
   RECT r={x,margin/2,x+width,margin/2+(controls[i]==sheetList?height*9:height-margin)};
   ok=PlaceChanged(controls[i],r,SWP_NOACTIVATE|SWP_NOZORDER);}
 }
 if(ok&&sheetPopup&&IsWindowVisible(sheetPopup)){
  RECT anchor=ChildBounds(sheetList,parentHost);int width=MulDiv(240,static_cast<int>(dpi),96);
  RECT r={anchor.left,height,anchor.left+width,height+MulDiv(26*static_cast<int>(sheets.count)+4,static_cast<int>(dpi),96)};
  ok=PlaceChanged(sheetPopup,r,SWP_NOACTIVATE);
 }
 if(ok)ok=RectEqual(ChildBounds(beforeView,parentHost),views[0])&&RectEqual(ChildBounds(afterView,parentHost),views[1])&&
          RectEqual(ChildBounds(beforeBar,parentHost),bars[0])&&RectEqual(ChildBounds(afterBar,parentHost),bars[1]);
 // ET's MDI surface retains copied pixels after a raw view move. Repaint the
 // owned shared container and both children after geometry changes only.
 // Polling an unchanged pair must not repeatedly erase or steal activation.
 if(ok&&changed)RedrawWindow(parentHost,NULL,NULL,RDW_INVALIDATE|RDW_ERASE|RDW_FRAME|RDW_ALLCHILDREN|RDW_UPDATENOW);
 arranging=false;if(changed){InvalidateRect(beforeBar,NULL,TRUE);InvalidateRect(afterBar,NULL,TRUE);}return ok;
}
static void RemoveTag(HWND h){if(IsWindow(h)&&GetPropW(h,OwnerProperty)==reinterpret_cast<HANDLE>(cookie))RemovePropW(h,OwnerProperty);}
static void Detach(State finalState){
 bool restore=Tagged();arranging=true;
 if(parentHost)RemoveWindowSubclass(parentHost,Hook,1);
 if(beforeView)RemoveWindowSubclass(beforeView,Hook,2);
 if(afterView)RemoveWindowSubclass(afterView,Hook,3);
 if(sheetPopup)DestroyWindow(sheetPopup);sheetPopup=NULL;
 if(beforeBar)DestroyWindow(beforeBar);if(afterBar)DestroyWindow(afterBar);
 beforeBar=afterBar=exitButton=NULL;
 sheetList=previousButton=nextButton=positionLabel=NULL;ZeroMemory(&sheets,sizeof(sheets));requestedSheet=-1;
 if(restore){DpiScope dpi(parentHost);RECT c={};if(dpi.old&&GetClientRect(parentHost,&c)){
   RECT a={0,0,c.right/2,c.bottom},b={c.right/2,0,c.right,c.bottom};
   Place(beforeView,a,SWP_NOACTIVATE|SWP_NOZORDER);Place(afterView,b,SWP_NOACTIVATE|SWP_NOZORDER);
 }}
 RemoveTag(beforeView);RemoveTag(afterView);RemoveTag(parentHost);
 owned=false;arranging=false;if(font){DeleteObject(font);font=NULL;}
 state=finalState;
}
static LRESULT CALLBACK Hook(HWND h,UINT m,WPARAM w,LPARAM l,UINT_PTR,DWORD_PTR){
 if(m==WM_MOUSEACTIVATE)return MA_ACTIVATE; // Activation never consumes the click.
 // ET is embedded in another process's top-level WPS window. A system combo
 // popup is not reliably placed above that owner. Keep the bounded list in
 // the same owned XLDESK, above the two retained views, with no new dialog.
 if(h==sheetList){
  if(m==WM_LBUTTONDOWN){SetFocus(h);ToggleSheetPopup();return 0;}
  if(m==WM_LBUTTONUP)return 0;
  if((m==WM_KEYDOWN&&(w==VK_SPACE||w==VK_RETURN||w==VK_F4))||(m==WM_SYSKEYDOWN&&w==VK_DOWN)){ToggleSheetPopup();return 0;}
 }
 if(h==sheetPopup&&m==WM_KILLFOCUS)ShowWindow(sheetPopup,SW_HIDE);
 if(h==parentHost&&m==WM_COMMAND&&reinterpret_cast<HWND>(l)==sheetPopup&&HIWORD(w)==LBN_SELCHANGE){
  int index=static_cast<int>(SendMessageW(sheetPopup,LB_GETCURSEL,0,0));ShowWindow(sheetPopup,SW_HIDE);RequestSheet(index);return 0;
 }
 LRESULT result=DefSubclassProc(h,m,w,l);
 if(!arranging&&(state==Ready||state==ExitRequested)&&(m==WM_SIZE||m==WM_WINDOWPOSCHANGED||m==WM_DPICHANGED)){
  if(!Layout())state=OwnerChanged;
 }
 return result;
}
static void PaintButton(const DRAWITEMSTRUCT*d){
 bool enabled=IsWindowEnabled(d->hwndItem)!=FALSE;HBRUSH brush=CreateSolidBrush(enabled?RGB(33,100,65):RGB(100,125,110));
 FillRect(d->hDC,&d->rcItem,brush);DeleteObject(brush);SetBkMode(d->hDC,TRANSPARENT);SetTextColor(d->hDC,RGB(255,255,255));
 HGDIOBJ old=SelectObject(d->hDC,font);RECT r=d->rcItem;
 DrawTextW(d->hDC,L"← 退出双视图",-1,&r,DT_CENTER|DT_VCENTER|DT_SINGLELINE);SelectObject(d->hDC,old);
 if(d->itemState&ODS_FOCUS)DrawFocusRect(d->hDC,&r);
}
static void UpdateNavigation(){
 SendMessageW(sheetList,CB_SETCURSEL,sheets.selected,0);
 wchar_t text[32];wsprintfW(text,L"%u / %u",sheets.selected+1,sheets.count);SetWindowTextW(positionLabel,text);
 bool enabled=state==Ready&&requestedSheet<0;
 EnableWindow(sheetList,enabled);EnableWindow(previousButton,enabled&&sheets.selected>0);
 EnableWindow(nextButton,enabled&&sheets.selected+1<sheets.count);EnableWindow(exitButton,enabled);
}
static void RequestSheet(int index){
 if(state!=Ready||requestedSheet>=0||index<0||index>=static_cast<int>(sheets.count))return;
 if(index!=static_cast<int>(sheets.selected))requestedSheet=index;
 UpdateNavigation(); // Keep the last verified selection until the owner acknowledges both views.
}
static void ToggleSheetPopup(){
 if(state!=Ready||requestedSheet>=0||!sheets.count)return;
 if(sheetPopup&&IsWindowVisible(sheetPopup)){ShowWindow(sheetPopup,SW_HIDE);return;}
 if(!sheetPopup){
  sheetPopup=CreateWindowExW(WS_EX_CLIENTEDGE,L"LISTBOX",L"本次待审阅工作表",WS_CHILD|WS_BORDER|WS_VSCROLL|LBS_NOTIFY|LBS_NOINTEGRALHEIGHT,0,0,1,1,parentHost,NULL,moduleHandle,NULL);
  if(!sheetPopup||!SetWindowSubclass(sheetPopup,Hook,9,0))return;
  SendMessageW(sheetPopup,WM_SETFONT,reinterpret_cast<WPARAM>(font),TRUE);
  for(unsigned i=0;i<sheets.count;i++)SendMessageW(sheetPopup,LB_ADDSTRING,0,reinterpret_cast<LPARAM>(sheets.names[i]));
 }
 SendMessageW(sheetPopup,LB_SETCURSEL,sheets.selected,0);ShowWindow(sheetPopup,SW_SHOW);
 if(!Layout()){ShowWindow(sheetPopup,SW_HIDE);return;}SetFocus(sheetPopup);
}
static LRESULT CALLBACK BarProc(HWND h,UINT m,WPARAM w,LPARAM l){
 if(m==WM_MOUSEACTIVATE)return MA_ACTIVATE;
 if(m==WM_ERASEBKGND){RECT r={};GetClientRect(h,&r);FillRect(reinterpret_cast<HDC>(w),&r,reinterpret_cast<HBRUSH>(GetStockObject(WHITE_BRUSH)));return 1;}
 if(m==WM_PAINT){PAINTSTRUCT ps;HDC dc=BeginPaint(h,&ps);RECT r={};GetClientRect(h,&r);FillRect(dc,&r,reinterpret_cast<HBRUSH>(GetStockObject(WHITE_BRUSH)));
  HGDIOBJ old=SelectObject(dc,font);SetBkMode(dc,TRANSPARENT);SetTextColor(dc,RGB(35,45,38));
  r.left+=MulDiv(6,static_cast<int>(GetDpiForWindow(h)),96);DrawTextW(dc,Label(h==afterBar),-1,&r,DT_LEFT|DT_VCENTER|DT_SINGLELINE);
  SelectObject(dc,old);EndPaint(h,&ps);return 0;}
 if(m==WM_DRAWITEM&&h==afterBar){PaintButton(reinterpret_cast<DRAWITEMSTRUCT*>(l));return TRUE;}
 if(m==WM_COMMAND&&h==afterBar&&sheets.count){HWND control=reinterpret_cast<HWND>(l);
  if(control==sheetList&&HIWORD(w)==CBN_SELCHANGE){RequestSheet(static_cast<int>(SendMessageW(sheetList,CB_GETCURSEL,0,0)));return 0;}
  if(HIWORD(w)==BN_CLICKED&&(control==previousButton||control==nextButton)){
   RequestSheet(static_cast<int>(sheets.selected)+(control==previousButton?-1:1));return 0;}
 }
 if(m==WM_COMMAND&&h==afterBar&&reinterpret_cast<HWND>(l)==exitButton&&HIWORD(w)==BN_CLICKED&&state==Ready){
  state=ExitRequested;EnableWindow(exitButton,FALSE);return 0;}
 return DefWindowProcW(h,m,w,l);
}
static State Open(const Command&c){
 if(state==Ready||state==ExitRequested||owned)return Busy;
 if(c.heightPoints<24||c.heightPoints>80||c.leaseSeconds<10||c.leaseSeconds>300||!c.beforeView||!c.afterView)return Unsupported;
 beforeView=reinterpret_cast<HWND>(static_cast<ULONG_PTR>(c.beforeView));afterView=reinterpret_cast<HWND>(static_cast<ULONG_PTR>(c.afterView));
 parentHost=GetParent(beforeView);if(!PairTopology())return Unsupported;
 DpiScope dpiScope(parentHost);if(!dpiScope.old||!InitialPartition())return Unsupported;
 if(GetPropW(parentHost,OwnerProperty)||GetPropW(beforeView,OwnerProperty)||GetPropW(afterView,OwnerProperty))return Busy;
 active=c;cookie=reinterpret_cast<ULONG_PTR>(&active);
 UINT dpi=GetDpiForWindow(parentHost);RECT client={};GetClientRect(parentHost,&client);
 font=CreateFontW(-MulDiv(10,static_cast<int>(dpi),72),0,0,0,FW_BOLD,FALSE,FALSE,FALSE,DEFAULT_CHARSET,OUT_DEFAULT_PRECIS,CLIP_DEFAULT_PRECIS,CLEARTYPE_QUALITY,DEFAULT_PITCH,L"Microsoft YaHei UI");
 int height=MulDiv(static_cast<int>(c.heightPoints),static_cast<int>(dpi),72);
 if(!font||!Fits(client.right/2,height,dpi,false)||!Fits(client.right-client.right/2,height,dpi,true)){if(font){DeleteObject(font);font=NULL;}return Clipped;}
 owned=true;
 if(!SetPropW(parentHost,OwnerProperty,reinterpret_cast<HANDLE>(cookie))||!SetPropW(beforeView,OwnerProperty,reinterpret_cast<HANDLE>(cookie))||!SetPropW(afterView,OwnerProperty,reinterpret_cast<HANDLE>(cookie))){Detach(Unavailable);return Unavailable;}
 beforeBar=CreateWindowExW(0,BarClass,L"修改前",WS_CHILD|WS_VISIBLE,0,0,1,1,parentHost,NULL,moduleHandle,NULL);
 afterBar=CreateWindowExW(0,BarClass,L"修改后",WS_CHILD|WS_VISIBLE,0,0,1,1,parentHost,NULL,moduleHandle,NULL);
 exitButton=CreateWindowExW(0,L"BUTTON",L"← 退出双视图",WS_CHILD|WS_VISIBLE|WS_TABSTOP|BS_OWNERDRAW,0,0,1,1,afterBar,reinterpret_cast<HMENU>(1),moduleHandle,NULL);
 if(!beforeBar||!afterBar||!exitButton||!SetWindowSubclass(exitButton,Hook,4,0)||
    !SetWindowSubclass(parentHost,Hook,1,0)||!SetWindowSubclass(beforeView,Hook,2,0)||!SetWindowSubclass(afterView,Hook,3,0)||!Layout()){
  Detach(Unavailable);return Unavailable;
 }
 state=Ready;expiresAt=GetTickCount64()+static_cast<ULONGLONG>(c.leaseSeconds)*1000;return state;
}
static State Configure(const SheetConfiguration&c){
 if(c.magic!=Magic||c.protocol!=1||c.operation!=4||c.reserved||c.count<1||c.count>8||c.selected>=c.count||
    memcmp(c.nonce,active.nonce,16)||state!=Ready||!Tagged())return Unavailable;
 for(unsigned i=0;i<8;i++){
  size_t n=0;while(n<32&&c.names[i][n])n++;
  if(i<c.count&&(n==0||n>=32))return Unavailable;
  for(size_t j=n;j<32;j++)if(c.names[i][j])return Unavailable;
  if(i>=c.count&&n)return Unavailable;
  for(unsigned j=0;j<i;j++)if(i<c.count&&lstrcmpW(c.names[i],c.names[j])==0)return Unavailable;
 }
 if(sheets.count&&(sheets.count!=c.count||memcmp(sheets.names,c.names,sizeof(c.names))))return Unavailable;
 if(requestedSheet>=0&&c.selected!=static_cast<unsigned>(requestedSheet))return Unavailable;
 SheetConfiguration old=sheets;sheets=c;
 UINT dpi=GetDpiForWindow(parentHost);RECT area={};GetClientRect(afterBar,&area);
 if(!Fits(area.right,area.bottom,dpi,true)){sheets=old;return Clipped;}
 if(!sheetList){
  sheetList=CreateWindowExW(0,L"COMBOBOX",L"本次待审阅工作表",WS_CHILD|WS_VISIBLE|WS_TABSTOP|CBS_DROPDOWNLIST|WS_VSCROLL,0,0,1,1,afterBar,reinterpret_cast<HMENU>(2),moduleHandle,NULL);
  previousButton=CreateWindowExW(0,L"BUTTON",L"上一张",WS_CHILD|WS_VISIBLE|WS_TABSTOP,0,0,1,1,afterBar,reinterpret_cast<HMENU>(3),moduleHandle,NULL);
  positionLabel=CreateWindowExW(0,L"STATIC",L"",WS_CHILD|WS_VISIBLE|SS_CENTER|SS_CENTERIMAGE,0,0,1,1,afterBar,reinterpret_cast<HMENU>(4),moduleHandle,NULL);
  nextButton=CreateWindowExW(0,L"BUTTON",L"下一张",WS_CHILD|WS_VISIBLE|WS_TABSTOP,0,0,1,1,afterBar,reinterpret_cast<HMENU>(5),moduleHandle,NULL);
  HWND controls[]={sheetList,previousButton,positionLabel,nextButton};
  for(unsigned i=0;i<4;i++){if(!controls[i])return Unavailable;SendMessageW(controls[i],WM_SETFONT,reinterpret_cast<WPARAM>(font),TRUE);
   if(!SetWindowSubclass(controls[i],Hook,5+i,0))return Unavailable;}
  SendMessageW(sheetList,CB_SETDROPPEDWIDTH,MulDiv(240,static_cast<int>(dpi),96),0);
  for(unsigned i=0;i<c.count;i++)SendMessageW(sheetList,CB_ADDSTRING,0,reinterpret_cast<LPARAM>(c.names[i]));
 }
 requestedSheet=-1;UpdateNavigation();return Layout()?Ready:Clipped;
}
static LRESULT CALLBACK ReceiverProc(HWND h,UINT m,WPARAM w,LPARAM l){
 if(m==VersionMessage&&w==0&&l==0)return ImplementationVersion;
 if(m==WM_TIMER&&w==1){if(owned&&GetTickCount64()>expiresAt)Detach(Expired);return 0;}
 if(m==WM_COPYDATA){const COPYDATASTRUCT*data=reinterpret_cast<const COPYDATASTRUCT*>(l);
  if(!data||data->dwData!=Magic||!data->lpData)return Unavailable;
  if(data->cbData==sizeof(SheetConfiguration)){SheetConfiguration c;CopyMemory(&c,data->lpData,sizeof(c));return Configure(c);}
  if(data->cbData!=sizeof(Command))return Unavailable;
  Command c;CopyMemory(&c,data->lpData,sizeof(c));
  unsigned char nonzero=0;for(size_t i=0;i<16;i++)nonzero|=c.nonce[i];
  if(c.magic!=Magic||c.protocol!=1||c.reserved||!nonzero)return Unavailable;
  if(c.operation==1)return Open(c);
  if(c.operation<2||c.operation>3||c.beforeView||c.afterView||c.heightPoints||c.leaseSeconds||memcmp(c.nonce,active.nonce,16))return Unavailable;
  if(c.operation==3){Detach(Closed);return Closed;}
  if(owned&&GetTickCount64()>expiresAt){Detach(Expired);return Expired;}
  if((state==Ready||state==ExitRequested)&&!Layout()){Detach(OwnerChanged);return OwnerChanged;}
  if(state==Ready||state==ExitRequested)expiresAt=GetTickCount64()+static_cast<ULONGLONG>(active.leaseSeconds)*1000;
  return state==Ready&&requestedSheet>=0?100+requestedSheet:state;
 }
 return DefWindowProcW(h,m,w,l);
}
static bool Start(){
 if(receiver)return true;
 WNDCLASSW c={};c.hInstance=moduleHandle;c.lpfnWndProc=ReceiverProc;c.lpszClassName=ReceiverClass;
 if(!RegisterClassW(&c)&&GetLastError()!=ERROR_CLASS_ALREADY_EXISTS)return false;
 c.lpfnWndProc=BarProc;c.lpszClassName=BarClass;if(!RegisterClassW(&c)&&GetLastError()!=ERROR_CLASS_ALREADY_EXISTS)return false;
 receiver=CreateWindowExW(0,ReceiverClass,L"Excel Bro WPS instance strip 1.0.0.6",0,0,0,0,0,HWND_MESSAGE,NULL,moduleHandle,NULL);
 return receiver&&SetTimer(receiver,1,1000,NULL)!=0;
}
extern "C" __declspec(dllexport) int WINAPI xlAutoOpen(){
 wchar_t path[32768];DWORD n=GetModuleFileNameW(NULL,path,32768);if(!n||n>=32768)return 0;
 const wchar_t*name=path;for(const wchar_t*p=path;*p;p++)if(*p==L'\\'||*p==L'/')name=p+1;
 return lstrcmpiW(name,L"et.exe")==0&&Start()?1:0;
}
extern "C" __declspec(dllexport) int WINAPI xlAutoClose(){Detach(Closed);if(receiver){DestroyWindow(receiver);receiver=NULL;}return 1;}
#ifndef EB_STRIP_TEST
BOOL WINAPI DllMain(HINSTANCE instance,DWORD reason,LPVOID){if(reason==DLL_PROCESS_ATTACH){moduleHandle=instance;DisableThreadLibraryCalls(instance);}return TRUE;}
#endif
