const {app,BrowserWindow}=require('electron');
app.whenReady().then(()=>new BrowserWindow({width:1280,height:850,autoHideMenuBar:true}).loadFile('index.html'));
app.on('window-all-closed',()=>app.quit());
