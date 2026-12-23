# ms-Offlix for Android

The Android app bundles the same workspace and editors as the Windows app. It opens files through Android’s document picker. The first save asks where to write a copy. Save writes subsequent edits to that copy, and Save As picks a new destination.

The APK supports Android 8.0 and later with an up-to-date Android System WebView. It opens and saves files up to 64 MB. Office compatibility limits are described in the [project README](../../README.md).

## Build from source

Use JDK 17 and install Android SDK Platform 36 and Build Tools 36.0.0. Set `ANDROID_HOME` to the SDK directory. From the repository root:

```sh
npm ci
npm run fonts
npm run build
cd apps/android
./gradlew :app:assembleDebug
```

On Windows, use `gradlew.bat :app:assembleDebug`. The debug APK is written to `app/build/outputs/apk/debug/`. Use `:app:assembleRelease` for an unsigned release build and sign it with the Android SDK’s `apksigner` before distribution. Keep the same signing key for app updates.

The app includes the [GNU AGPL v3.0](../../LICENSE) and [MR Office notices](../../NOTICE.md).
