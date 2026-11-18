#define EB_STRIP_TEST
#include "InstanceStrip.cpp"
#include <stdio.h>
static void Check(bool ok,const char*message){if(!ok){fprintf(stderr,"FAIL: %s\n",message);ExitProcess(1);}}
static LRESULT Send(Command c){COPYDATASTRUCT data={Magic,sizeof(c),&c};return SendMessageW(receiver,WM_COPYDATA,0,reinterpret_cast<LPARAM>(&data));}
static int positionMessages=0;
static LRESULT CALLBACK Default(HWND h,UINT m,WPARAM w,LPARAM l){if(m==WM_WINDOWPOSCHANGING)positionMessages++;return DefWindowProcW(h,m,w,l);}
static void Full(HWND host,HWND before,HWND after){RECT c={};GetClientRect(host,&c);RECT a={0,0,c.right/2,c.bottom},b={c.right/2,0,c.right,c.bottom};Place(before,a,SWP_NOACTIVATE|SWP_NOZORDER);Place(after,b,SWP_NOACTIVATE|SWP_NOZORDER);}
int wmain(){
 moduleHandle=GetModuleHandleW(NULL);Check(xlAutoOpen()==0,"Non-ET process must not auto-load UI");Check(Start(),"Receiver initialization");
 WNDCLASSW cls={};cls.hInstance=moduleHandle;cls.lpfnWndProc=Default;cls.lpszClassName=L"XLDESK";Check(RegisterClassW(&cls)!=0,"Fake host class");
 cls.lpszClassName=L"EXCEL7";Check(RegisterClassW(&cls)!=0,"Fake view class");
 HWND top=CreateWindowExW(0,L"STATIC",L"Isolated native test",WS_OVERLAPPEDWINDOW|WS_VISIBLE,-20000,-20000,1200,600,NULL,NULL,moduleHandle,NULL);
 HWND host=CreateWindowExW(0,L"XLDESK",L"",WS_CHILD|WS_VISIBLE,0,0,1000,400,top,NULL,moduleHandle,NULL);
 HWND before=CreateWindowExW(0,L"EXCEL7",L"before",WS_CHILD|WS_VISIBLE,500,0,500,400,host,NULL,moduleHandle,NULL);
 HWND after=CreateWindowExW(0,L"EXCEL7",L"after",WS_CHILD|WS_VISIBLE,0,0,500,400,host,NULL,moduleHandle,NULL);
 Check(top&&host&&before&&after,"Fake shared container creation");
 Command command={};command.magic=static_cast<uint32_t>(Magic);command.protocol=1;command.operation=1;command.heightPoints=24;command.leaseSeconds=30;
 command.beforeView=reinterpret_cast<uint64_t>(before);command.afterView=reinterpret_cast<uint64_t>(after);for(int i=0;i<16;i++)command.nonce[i]=static_cast<unsigned char>(i+1);
 Check(Send(command)==Ready,"Open accepts shared XLDESK and reverses default order");
 RECT a=ChildBounds(before,host),b=ChildBounds(after,host);Check(a.left==0&&a.right==b.left&&b.right==1000&&a.top>0&&a.top==b.top,"Before left, after right, one row reserved");
 Check(GetParent(beforeBar)==host&&GetParent(afterBar)==host&&GetParent(exitButton)==afterBar,"Bars and unique exit belong to correct slots");
 Check(FindWindowExW(beforeBar,NULL,L"BUTTON",NULL)==NULL,"Left strip has no exit button");
 Check(SendMessageW(exitButton,WM_MOUSEACTIVATE,0,0)==MA_ACTIVATE,"Activating click not consumed");
 SetWindowPos(host,NULL,0,0,1001,500,SWP_NOACTIVATE|SWP_NOZORDER);
 a=ChildBounds(before,host);b=ChildBounds(after,host);Check(a.right==500&&b.left==500&&b.right==1001&&a.bottom==500,"Odd-width resize follows container");
 SetWindowPos(before,NULL,0,0,1001,500,SWP_NOACTIVATE|SWP_NOZORDER);a=ChildBounds(before,host);Check(a.right==500&&a.top>0,"Host relayout cannot cover reserved row");
 Command read=command;read.operation=2;read.beforeView=read.afterView=0;read.heightPoints=read.leaseSeconds=0;
 int unchangedPositions=positionMessages;
 for(int i=0;i<20;i++)Check(Send(read)==Ready,"Unchanged pair remains live");
 Check(positionMessages==unchangedPositions,"Idle polling never repositions or repaints unchanged views");
 Command wrong=read;wrong.nonce[0]^=0x80;Check(Send(wrong)==Unavailable&&Send(read)==Ready,"Wrong nonce has no authority");
 wrong=read;wrong.reserved=1;Check(Send(wrong)==Unavailable&&Send(read)==Ready,"Extra fields rejected");
 SetWindowPos(host,NULL,0,0,1800,500,SWP_NOACTIVATE|SWP_NOZORDER);
 SheetConfiguration navigation={};navigation.magic=static_cast<uint32_t>(Magic);navigation.protocol=1;navigation.operation=4;navigation.count=3;
 CopyMemory(navigation.nonce,command.nonce,16);lstrcpyW(navigation.names[0],L"结果1");lstrcpyW(navigation.names[1],L"结果2");lstrcpyW(navigation.names[2],L"结果3");
 COPYDATASTRUCT configData={Magic,sizeof(navigation),&navigation};
 Check(SendMessageW(receiver,WM_COPYDATA,0,reinterpret_cast<LPARAM>(&configData))==Ready,"Immutable target list configured");
 Check(!IsWindowEnabled(previousButton)&&IsWindowEnabled(nextButton),"Navigation edge state");
 SendMessageW(sheetList,CB_SHOWDROPDOWN,TRUE,0);Check(SendMessageW(sheetList,CB_GETDROPPEDSTATE,0,0)!=0,"Dropdown opens");
 Check(Send(read)==Ready&&SendMessageW(sheetList,CB_GETDROPPEDSTATE,0,0)!=0,"Read-only polling must preserve the open dropdown");
 SendMessageW(sheetList,CB_SHOWDROPDOWN,FALSE,0);
 ToggleSheetPopup();Check(IsWindowVisible(sheetPopup)&&GetParent(sheetPopup)==host,"ET-compatible dropdown belongs to shared container");
 Check(SendMessageW(sheetPopup,LB_GETCOUNT,0,0)==3&&Send(read)==Ready&&IsWindowVisible(sheetPopup),"Only task sheets; polling keeps bounded child list visible");
 ShowWindow(sheetPopup,SW_HIDE);
 SendMessageW(sheetList,CB_SETCURSEL,2,0);SendMessageW(afterBar,WM_COMMAND,MAKEWPARAM(2,CBN_SELCHANGE),reinterpret_cast<LPARAM>(sheetList));
 Check(Send(read)==102&&sheets.selected==0&&SendMessageW(sheetList,CB_GETCURSEL,0,0)==0&&!IsWindowEnabled(nextButton),"Requested jump keeps old label until paired acknowledgement");
 navigation.selected=1;Check(SendMessageW(receiver,WM_COPYDATA,0,reinterpret_cast<LPARAM>(&configData))==Unavailable&&sheets.selected==0,"Wrong acknowledgement rejected");
 navigation.selected=2;Check(SendMessageW(receiver,WM_COPYDATA,0,reinterpret_cast<LPARAM>(&configData))==Ready&&sheets.selected==2,"Both-view acknowledgement advances selection");
 Check(!IsWindowEnabled(nextButton)&&IsWindowEnabled(previousButton),"Last target disables next");
 SendMessageW(afterBar,WM_COMMAND,MAKEWPARAM(3,BN_CLICKED),reinterpret_cast<LPARAM>(previousButton));Check(Send(read)==101&&sheets.selected==2,"Previous requests retained ordinal");
 navigation.selected=1;Check(SendMessageW(receiver,WM_COPYDATA,0,reinterpret_cast<LPARAM>(&configData))==Ready,"Previous confirmed after pair proof");
 lstrcpyW(navigation.names[0],L"未授权");Check(SendMessageW(receiver,WM_COPYDATA,0,reinterpret_cast<LPARAM>(&configData))==Unavailable,"Cannot replace allowed list in current nonce");
 SendMessageW(afterBar,WM_COMMAND,MAKEWPARAM(1,BN_CLICKED),reinterpret_cast<LPARAM>(exitButton));
 Check(Send(read)==ExitRequested&&!IsWindowEnabled(exitButton),"One click requests exit once");
 Command close=read;close.operation=3;Check(Send(close)==Closed&&Send(close)==Closed,"Close is idempotent");
 Check(ChildBounds(before,host).top==0&&ChildBounds(after,host).top==0&&!GetPropW(host,OwnerProperty),"Close restores viewports and removes ownership");
 SetWindowPos(host,NULL,0,0,1001,500,SWP_NOACTIVATE|SWP_NOZORDER);
 SetWindowPos(before,NULL,0,0,500,500,SWP_NOACTIVATE|SWP_NOZORDER);
 SetWindowPos(after,NULL,500,0,500,500,SWP_NOACTIVATE|SWP_NOZORDER);
 Check(Send(command)==Ready,"ET odd-width trailing pixel accepted without weakening topology");
 Check(ChildBounds(after,host).right==1001,"Native layout claims full odd-width viewport");
 Check(Send(close)==Closed,"Close odd-width pair");
 SetWindowPos(after,NULL,500,0,499,500,SWP_NOACTIVATE|SWP_NOZORDER);
 Check(Send(command)==Unsupported,"More than exact odd rounding refused");
 SetWindowPos(after,NULL,501,0,500,500,SWP_NOACTIVATE|SWP_NOZORDER);
 Check(Send(command)==Unsupported,"Gap between views refused");
 Full(host,before,after);
 HWND third=CreateWindowExW(0,L"EXCEL7",L"unrelated",WS_CHILD|WS_VISIBLE,5,5,30,30,host,NULL,moduleHandle,NULL);
 RECT original=ChildBounds(third,host);Check(Send(command)==Unsupported&&RectEqual(original,ChildBounds(third,host)),"Third view rejected without moving it");DestroyWindow(third);
 Full(host,before,after);Check(Send(command)==Ready,"Reopen same pair");expiresAt=GetTickCount64()-1;
 Check(Send(read)==Expired&&ChildBounds(before,host).top==0&&ChildBounds(after,host).top==0,"Expiry restores exact owned viewports");
 Full(host,before,after);Check(Send(command)==Ready,"Pair before ownership change");RemovePropW(before,OwnerProperty);
 Check(Send(read)==OwnerChanged,"Lost window ownership refuses UI continuation");
 Check(!beforeBar&&!afterBar,"Failed lease removes exit controls");
 xlAutoClose();DestroyWindow(top);printf("PASS: shared container, ordering, unique exit, click activation, resize, nonce, third-view rejection, expiry and ownership loss\n");return 0;
}
