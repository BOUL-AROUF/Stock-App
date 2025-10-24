const { app, BrowserWindow, ipcMain } = require('electron');
const path = require('path');
const express = require('express');
require('./express');

let mainWindow;
let bonWindow;
let invWindow;
let supplierWindow;

function createWindow() {
    mainWindow = new BrowserWindow({
        width: 2000,
        height: 1200,
        webPreferences: {
            preload: path.join(__dirname, 'preload.js'),
            nodeIntegration: false,
            contextIsolation: true,
            webSecurity: false,
            cache: false,
        }
    });

    mainWindow.loadFile(path.join(__dirname, 'src', 'index.html'));
}

// Bon de Livraison window
ipcMain.on('open-bon-window', (event, store) => {
    if (bonWindow) {
        bonWindow.focus();
        return;
    }
    bonWindow = new BrowserWindow({
        width: 950,
        height: 800,
        parent: mainWindow,
        modal: true,
        webPreferences: {
            preload: path.join(__dirname, 'preload.js'),
            nodeIntegration: false,
            contextIsolation: true
        }
    });
    bonWindow.loadFile(path.join(__dirname, 'src', 'bon.html'));
    bonWindow.webContents.once('did-finish-load', () => {
        bonWindow.webContents.send('store-data', store);
    });
    bonWindow.on('closed', () => { bonWindow = null; });
});

// Invoice window
ipcMain.on('open-inv-window', (event, store) => {
    if (invWindow) {
        invWindow.focus();
        return;
    }
    invWindow = new BrowserWindow({
        width: 890,
        height: 980,
        parent: bonWindow || mainWindow,
        modal: true,
        webPreferences: {
            preload: path.join(__dirname, 'preload.js'),
            nodeIntegration: false,
            contextIsolation: true
        }
    });
    invWindow.loadFile(path.join(__dirname, 'src', 'invoice.html'));
    invWindow.on('closed', () => { invWindow = null; });
});

// Supplier window
ipcMain.on('open-supplier-window', (event, data) => {
    if (supplierWindow) {
        supplierWindow.focus();
        return;
    }
    supplierWindow = new BrowserWindow({
        width: 800,
        height: 1000,
        parent: mainWindow,
        modal: true,
        webPreferences: {
            preload: path.join(__dirname, 'preload.js'),
            nodeIntegration: false,
            contextIsolation: true
        }
    });
    supplierWindow.loadFile(path.join(__dirname, 'src', 'supplier.html'));
    supplierWindow.webContents.once('did-finish-load', () => {
        supplierWindow.webContents.send('supplier-data', data);
    });
    supplierWindow.on('closed', () => { supplierWindow = null; });
});

// Document window
ipcMain.on('open-document-window', (event, documentData) => {
    const docWindow = new BrowserWindow({
        width: 800,
        height: 1000,
        webPreferences: {
            preload: path.join(__dirname, 'preload.js'),
            nodeIntegration: false,
            contextIsolation: true
        }
    });
    docWindow.loadFile(path.join(__dirname, 'src', 'doc.html'));
    docWindow.webContents.once('did-finish-load', () => {
        docWindow.webContents.send('document-data', documentData);
    });
});

// handle logout 
ipcMain.on('logout', () => {
    const mainWindow = BrowserWindow.getAllWindows()[0];
    
    if (mainWindow) {
        // Navigate to the login page (index.html)
        mainWindow.loadFile('src/index.html');
        
        // Optional: Clear any session data
        mainWindow.webContents.session.clearStorageData();
    }
});

ipcMain.handle('export-excel', async (event, data) => {
    // You can use Node.js modules here to save files, etc.
});

app.whenReady().then(() => {
    createWindow();
    console.log("Electron app is running, and Express is running on http://localhost:3000");

    app.on('activate', () => {
        if (BrowserWindow.getAllWindows().length === 0) {
            createWindow();
        }
    });
});

app.on('window-all-closed', () => {
    if (process.platform !== 'darwin') app.quit();
});
