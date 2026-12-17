#!/usr/bin/env node
/**
 * Patches the generated Capacitor Android project so the APK:
 *  1. Locks screen orientation to sensorLandscape (horizontal)
 *  2. Uses fullscreen immersive mode (hides Android status/navigation bars)
 *  3. Keeps screen awake while studying
 */

import fs from 'node:fs';
import path from 'node:path';

const root = process.cwd();
const manifestPath = path.join(root, 'android', 'app', 'src', 'main', 'AndroidManifest.xml');
const mainActivityPath = path.join(
  root,
  'android',
  'app',
  'src',
  'main',
  'java',
  'com',
  'ferroediego',
  'excelcozy3d',
  'MainActivity.java'
);

if (!fs.existsSync(manifestPath)) {
  throw new Error('AndroidManifest.xml not found. Run `npx cap add android` first.');
}

// 1) Patch AndroidManifest.xml -> sensorLandscape + hardwareAccelerated="true"
let manifest = fs.readFileSync(manifestPath, 'utf8');
let manifestChanged = false;
if (!manifest.includes('android:screenOrientation=')) {
  manifest = manifest.replace(
    /<activity\s+([^>]*android:name="\.MainActivity")/,
    '<activity android:screenOrientation="sensorLandscape" $1'
  );
  manifestChanged = true;
  console.log('✅ Patched AndroidManifest.xml with android:screenOrientation="sensorLandscape"');
}
if (!manifest.includes('android:hardwareAccelerated=')) {
  manifest = manifest.replace(
    /<application\s+/,
    '<application android:hardwareAccelerated="true" '
  );
  manifestChanged = true;
  console.log('✅ Patched AndroidManifest.xml with android:hardwareAccelerated="true"');
}
if (manifestChanged) {
  fs.writeFileSync(manifestPath, manifest, 'utf8');
}

// 2) Patch MainActivity.java -> Immersive fullscreen + keep screen on
const mainActivityCode = `package com.ferroediego.excelcozy3d;

import android.os.Bundle;
import android.view.View;
import android.view.WindowManager;
import androidx.core.view.WindowCompat;
import androidx.core.view.WindowInsetsCompat;
import androidx.core.view.WindowInsetsControllerCompat;
import com.getcapacitor.BridgeActivity;

public class MainActivity extends BridgeActivity {
    @Override
    protected void onCreate(Bundle savedInstanceState) {
        super.onCreate(savedInstanceState);
        getWindow().addFlags(WindowManager.LayoutParams.FLAG_KEEP_SCREEN_ON);
        hideSystemBars();
    }

    @Override
    public void onWindowFocusChanged(boolean hasFocus) {
        super.onWindowFocusChanged(hasFocus);
        if (hasFocus) {
            hideSystemBars();
        }
    }

    private void hideSystemBars() {
        WindowCompat.setDecorFitsSystemWindows(getWindow(), false);
        WindowInsetsControllerCompat controller = WindowCompat.getInsetsController(
            getWindow(),
            getWindow().getDecorView()
        );
        if (controller != null) {
            controller.hide(WindowInsetsCompat.Type.systemBars());
            controller.setSystemBarsBehavior(
                WindowInsetsControllerCompat.BEHAVIOR_SHOW_TRANSIENT_BARS_BY_SWIPE
            );
        }
    }
}
`;

fs.mkdirSync(path.dirname(mainActivityPath), { recursive: true });
fs.writeFileSync(mainActivityPath, mainActivityCode, 'utf8');
console.log('✅ Patched MainActivity.java with fullscreen immersive mode + keep screen on');
