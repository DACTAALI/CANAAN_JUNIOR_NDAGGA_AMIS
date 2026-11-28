package com.canaan.primary.ndagga.amis;

import android.app.Activity;
import android.app.DownloadManager;
import android.content.Intent;
import android.content.res.Configuration;
import android.graphics.Color;
import android.net.Uri;
import android.os.Bundle;
import android.os.Environment;
import android.view.Gravity;
import android.view.MotionEvent;
import android.view.View;
import android.widget.FrameLayout;
import android.widget.ProgressBar;
import android.widget.LinearLayout;
import android.widget.TextView;
import android.widget.PopupMenu;
import android.widget.Toast;
import android.webkit.*;

public class MainActivity extends Activity {
    // Native APK updates are independent of normal report downloads.
    private static final String UPDATE_HOST = BuildConfig.UPDATE_URL;
    private static final String UPDATE_MIME = "application/vnd.android.package-archive";
    private final android.os.Handler updateHandler = new android.os.Handler(android.os.Looper.getMainLooper());
    private boolean updateChecking, updatePolling, updateForeground, updateDialog;
    private long lastInstallOfferId = -1, lastInstallOfferAt;
    private LinearLayout appUpdatePanel;
    private TextView appUpdateStatus;
    private ProgressBar appUpdateProgress;
    private void showAppUpdateProgress(String message, int percent, boolean indeterminate) {
        if (appUpdatePanel == null || isDestroyed()) return;
        appUpdateStatus.setText(message);
        appUpdateProgress.setIndeterminate(indeterminate);
        if (!indeterminate) appUpdateProgress.setProgress(Math.max(0, Math.min(100, percent)));
        appUpdatePanel.setVisibility(View.VISIBLE);
    }
    private void hideAppUpdateProgress() {
        if (appUpdatePanel != null) appUpdatePanel.setVisibility(View.GONE);
    }
    private void createAppUpdatePanel(LinearLayout root) {
        appUpdatePanel = new LinearLayout(this);
        appUpdatePanel.setOrientation(LinearLayout.VERTICAL);
        appUpdatePanel.setBackgroundColor(Color.WHITE);
        appUpdatePanel.setPadding(dp(14), dp(7), dp(14), dp(7));
        appUpdateStatus = new TextView(this);
        appUpdateStatus.setTextColor(Color.parseColor("#B00000"));
        appUpdateStatus.setTextSize(13);
        appUpdateStatus.setTypeface(null, android.graphics.Typeface.BOLD);
        appUpdatePanel.addView(appUpdateStatus, new LinearLayout.LayoutParams(-1, -2));
        appUpdateProgress = new ProgressBar(this, null, android.R.attr.progressBarStyleHorizontal);
        appUpdateProgress.setMax(100);
        appUpdateProgress.setProgressTintList(android.content.res.ColorStateList.valueOf(Color.parseColor("#B00000")));
        appUpdateProgress.setIndeterminateTintList(android.content.res.ColorStateList.valueOf(Color.parseColor("#B00000")));
        appUpdateProgress.setContentDescription("CANAAN PRIMARY SCHOOL NDAGGA AMIS app update progress");
        appUpdatePanel.addView(appUpdateProgress, new LinearLayout.LayoutParams(-1, dp(6)));
        appUpdatePanel.setVisibility(View.GONE);
        root.addView(appUpdatePanel, new LinearLayout.LayoutParams(-1, -2));
    }
    private final Runnable updatePoll = () -> pollAppUpdate(false);
    private android.content.SharedPreferences updatePrefs() { return getSharedPreferences("canaan_primary_ndagga_native_update", MODE_PRIVATE); }
    private long installedVersion() throws Exception {
        android.content.pm.PackageInfo p = getPackageManager().getPackageInfo(getPackageName(),0);
        return android.os.Build.VERSION.SDK_INT >= 28 ? p.getLongVersionCode() : p.versionCode;
    }
    @Override protected void onResume() {
        super.onResume(); updateForeground=true;
        if(updatePrefs().getLong("id",-1)>=0) {
            boolean retry=updatePrefs().getBoolean("permissionRequested",false);
            updatePrefs().edit().remove("permissionRequested").apply();
            long id=updatePrefs().getLong("id",-1);
            // Retry an installer offer on a fresh launch, but never immediately loop
            // back into the installer after the user has dismissed it.
            boolean freshOffer=lastInstallOfferId!=id || android.os.SystemClock.elapsedRealtime()-lastInstallOfferAt>60000L;
            if (freshOffer || (retry && android.os.Build.VERSION.SDK_INT>=26 && getPackageManager().canRequestPackageInstalls())) {
                updatePrefs().edit().putBoolean("offered",false).apply();
            }
            pollAppUpdate(false);
        } else checkAppUpdate(false);
    }
    @Override protected void onPause() {
        updateForeground=false; updateHandler.removeCallbacks(updatePoll); super.onPause();
    }
    private void checkAppUpdate(boolean manual) {
        if(updateChecking || updateDialog) return;
        if(updatePrefs().getLong("id",-1)>=0){pollAppUpdate(manual);return;}
        updateChecking=true;
        if(manual) Toast.makeText(this,"Checking for updates…",Toast.LENGTH_SHORT).show();
        new Thread(()->{
            try {
                java.net.URL url=new java.net.URL(UPDATE_HOST+"/android-update.json");
                javax.net.ssl.HttpsURLConnection c=(javax.net.ssl.HttpsURLConnection)url.openConnection();
                c.setInstanceFollowRedirects(false); c.setConnectTimeout(12000); c.setReadTimeout(12000);
                c.setRequestProperty("Cache-Control","no-cache"); c.setUseCaches(false);
                org.json.JSONObject info;
                try {
                    if(c.getResponseCode()!=200)throw new java.io.IOException("Update information unavailable");
                    try(java.io.InputStream in=c.getInputStream();java.io.ByteArrayOutputStream out=new java.io.ByteArrayOutputStream()){
                        byte[] b=new byte[2048];int n;while((n=in.read(b))!=-1){if(out.size()+n>16384)throw new java.io.IOException("Invalid update information");out.write(b,0,n);}
                        info=new org.json.JSONObject(out.toString("UTF-8"));
                    }
                } finally { c.disconnect(); }
                long code=info.optLong("versionCode",0);
                String hash=info.optString("sha256","").toLowerCase(java.util.Locale.ROOT);
                long current=installedVersion();
                boolean available=info.optBoolean("enabled",false) && code>current;
                if(available && (code>Integer.MAX_VALUE || !hash.matches("[a-f0-9]{64}")))throw new java.io.IOException("Invalid update metadata");
                runOnUiThread(()->{
                    updateChecking=false;if(!updateForeground||isFinishing()||isDestroyed())return;
                    if(!available){if(manual)Toast.makeText(this,"CANAAN PRIMARY SCHOOL NDAGGA AMIS is up to date.",Toast.LENGTH_LONG).show();return;}
                    // Start the verified release download automatically; Android's
                    // own installation permission/confirmation remains in place.
                    beginAppUpdate(code,hash);
                });
            } catch(Exception e){runOnUiThread(()->{updateChecking=false;if(manual&&updateForeground&&!isDestroyed())Toast.makeText(this,"Unable to check for updates. Try again later.",Toast.LENGTH_LONG).show();});}
        },"canaan-update-check").start();
    }
    private void beginAppUpdate(long code,String hash) {
        if(updatePrefs().getLong("id",-1)>=0 || !updateForeground || isDestroyed())return;
        try {
            java.io.File dir=getExternalFilesDir(Environment.DIRECTORY_DOWNLOADS);
            if(dir==null)throw new java.io.IOException("Storage unavailable");
            String name="CANAAN_PRIMARY_NDAGGA_AMIS-update-"+code+"-"+java.util.UUID.randomUUID()+".apk";
            java.io.File file=new java.io.File(dir,name);
            DownloadManager.Request r=new DownloadManager.Request(Uri.parse(UPDATE_HOST+"/android/CANAAN_PRIMARY_NDAGGA_AMIS-"+code+".apk"));
            r.setTitle("CANAAN PRIMARY SCHOOL NDAGGA AMIS update");r.setDescription("Downloading Android application update");r.setMimeType(UPDATE_MIME);
            r.setNotificationVisibility(DownloadManager.Request.VISIBILITY_VISIBLE_NOTIFY_COMPLETED);
            r.setDestinationInExternalFilesDir(this,Environment.DIRECTORY_DOWNLOADS,name);
            long id=((DownloadManager)getSystemService(DOWNLOAD_SERVICE)).enqueue(r);
            updatePrefs().edit().putLong("id",id).putLong("code",code).putString("hash",hash).putString("path",file.getAbsolutePath()).putBoolean("offered",false).commit();
            showAppUpdateProgress("Downloading CANAAN PRIMARY SCHOOL NDAGGA AMIS update…",0,true);
            pollAppUpdate(false);
        }catch(Exception e){hideAppUpdateProgress();Toast.makeText(this,"Could not start update download. Reopen CANAAN PRIMARY SCHOOL NDAGGA AMIS to retry.",Toast.LENGTH_LONG).show();}
    }
    private void clearAppUpdate(long id) {
        updatePrefs().edit().clear().apply();
        hideAppUpdateProgress();
        try{((DownloadManager)getSystemService(DOWNLOAD_SERVICE)).remove(id);}catch(Exception ignored){}
    }
    private boolean verifyAppUpdate(java.io.File file,long code,String hash) throws Exception {
        if(!file.isFile()||file.length()==0)return false;
        java.security.MessageDigest digest=java.security.MessageDigest.getInstance("SHA-256");
        try(java.io.InputStream in=new java.io.FileInputStream(file)){byte[] b=new byte[65536];int n;while((n=in.read(b))!=-1)digest.update(b,0,n);}
        StringBuilder hex=new StringBuilder();for(byte b:digest.digest())hex.append(String.format(java.util.Locale.ROOT,"%02x",b&255));
        if(!hash.equals(hex.toString()))return false;
        android.content.pm.PackageManager pm=getPackageManager();
        android.content.pm.PackageInfo apk=pm.getPackageArchiveInfo(file.getAbsolutePath(),android.content.pm.PackageManager.GET_SIGNATURES);
        android.content.pm.PackageInfo old=pm.getPackageInfo(getPackageName(),android.content.pm.PackageManager.GET_SIGNATURES);
        if(apk==null||!getPackageName().equals(apk.packageName)||apk.signatures==null||old.signatures==null)return false;
        long actual=android.os.Build.VERSION.SDK_INT>=28?apk.getLongVersionCode():apk.versionCode;
        return actual==code && actual>installedVersion() && new java.util.HashSet<>(java.util.Arrays.asList(apk.signatures)).equals(new java.util.HashSet<>(java.util.Arrays.asList(old.signatures)));
    }
    private void pollAppUpdate(boolean manual) {
        if(updatePolling || !updateForeground || isDestroyed())return;
        android.content.SharedPreferences p=updatePrefs();long id=p.getLong("id",-1),code=p.getLong("code",0);
        if(id<0)return;
        updateHandler.removeCallbacks(updatePoll);updatePolling=true;
        String path=p.getString("path",""),hash=p.getString("hash","");boolean offered=p.getBoolean("offered",false);
        new Thread(()->{
            int status=-1; long received=0,total=-1; boolean verified=false,already=false; Uri uri=null;
            try {
                already=installedVersion()>=code;
                if(!already){DownloadManager dm=(DownloadManager)getSystemService(DOWNLOAD_SERVICE);
                    try(android.database.Cursor c=dm.query(new DownloadManager.Query().setFilterById(id))){
                        if(c!=null&&c.moveToFirst()){
                            status=c.getInt(c.getColumnIndexOrThrow(DownloadManager.COLUMN_STATUS));
                            received=c.getLong(c.getColumnIndexOrThrow(DownloadManager.COLUMN_BYTES_DOWNLOADED_SO_FAR));
                            total=c.getLong(c.getColumnIndexOrThrow(DownloadManager.COLUMN_TOTAL_SIZE_BYTES));
                        }
                    }
                    if(status==DownloadManager.STATUS_SUCCESSFUL&&(!offered||manual)){
                        runOnUiThread(()->{if(updateForeground&&!isDestroyed())showAppUpdateProgress("Verifying CANAAN PRIMARY SCHOOL NDAGGA AMIS update…",100,true);});
                        verified=verifyAppUpdate(new java.io.File(path),code,hash);uri=dm.getUriForDownloadedFile(id);
                    }
                }
            }catch(Exception ignored){status=-1;}
            final int result=status;final boolean valid=verified,done=already;final Uri file=uri;
            final long bytes=received, size=total;
            runOnUiThread(()->{
                updatePolling=false;if(isDestroyed()||updatePrefs().getLong("id",-1)!=id)return;
                if(done){clearAppUpdate(id);if(updateForeground)checkAppUpdate(false);return;}
                if(result==-1||result==DownloadManager.STATUS_FAILED){clearAppUpdate(id);if(updateForeground)Toast.makeText(this,"Update download failed. Reopen CANAAN PRIMARY SCHOOL NDAGGA AMIS to retry.",Toast.LENGTH_LONG).show();return;}
                if(result==DownloadManager.STATUS_SUCCESSFUL){
                    if(offered&&!manual){hideAppUpdateProgress();return;}
                    if(!valid||file==null){clearAppUpdate(id);if(updateForeground)Toast.makeText(this,"Update rejected: file, version or signing certificate did not match.",Toast.LENGTH_LONG).show();return;}
                    if(updateForeground&&!isFinishing())offerAppInstall(file,id);
                }else if(updateForeground){
                    int percent=size>0?Math.min(99,(int)(100.0*bytes/size)):0;
                    String message=result==DownloadManager.STATUS_PAUSED?"Update waiting for connection…":"Downloading CANAAN PRIMARY SCHOOL NDAGGA AMIS update…";
                    if(size>0)message+=" "+percent+"%";
                    showAppUpdateProgress(message,percent,size<=0);
                    updateHandler.postDelayed(updatePoll,1000);
                }
            });
        },"canaan-update-poll").start();
    }
    private void offerAppInstall(Uri file,long id) {
        hideAppUpdateProgress();
        lastInstallOfferId=id;
        lastInstallOfferAt=android.os.SystemClock.elapsedRealtime();
        updatePrefs().edit().putBoolean("offered",true).apply();
        if(android.os.Build.VERSION.SDK_INT>=26&&!getPackageManager().canRequestPackageInstalls()){
            updateDialog=true;
            new android.app.AlertDialog.Builder(this).setTitle("Update downloaded and verified")
                .setMessage("Android requires permission for CANAAN PRIMARY SCHOOL NDAGGA AMIS to request installation. Only allow it if you trust your school's signed app. Return to CANAAN PRIMARY SCHOOL NDAGGA AMIS to finish the update.")
                .setPositiveButton("Android settings",(d,w)->{try{updatePrefs().edit().putBoolean("permissionRequested",true).apply();startActivity(new Intent(android.provider.Settings.ACTION_MANAGE_UNKNOWN_APP_SOURCES,Uri.parse("package:"+getPackageName())));}catch(Exception e){Toast.makeText(this,"Android installation settings unavailable.",Toast.LENGTH_LONG).show();}})
                .setNegativeButton("Later",null).setOnDismissListener(d->updateDialog=false).show();return;
        }
        try{
            Intent i=new Intent(Intent.ACTION_VIEW).setDataAndType(file,UPDATE_MIME).addFlags(Intent.FLAG_GRANT_READ_URI_PERMISSION);
            i.setClipData(android.content.ClipData.newRawUri("CANAAN PRIMARY SCHOOL NDAGGA AMIS update",file));startActivityForResult(i,UPDATE_INSTALL_REQUEST);
        }catch(Exception e){Toast.makeText(this,"Unable to open Android installer. Use Check for updates to retry.",Toast.LENGTH_LONG).show();}
    }

    private WebView webView;
    private ProgressBar refreshIndicator;
    private TextView refreshStatus;
    private LinearLayout refreshPanel;
    private boolean refreshing, refreshStarted, gestureTracking, gestureArmed;
    private float gestureX, gestureY;
    private long refreshBegin;
    private final Runnable refreshHide = () -> finishPullRefresh();
    private final Runnable refreshTimeout = () -> {
        if (refreshing) Toast.makeText(this, "Refresh timed out. Try again.", Toast.LENGTH_SHORT).show();
        finishPullRefresh();
    };

    private void finishPullRefresh() {
        refreshing = false;
        refreshStarted = false;
        if (refreshPanel != null) {
            refreshPanel.removeCallbacks(refreshTimeout);
            refreshPanel.removeCallbacks(refreshHide);
            refreshPanel.setVisibility(View.GONE);
        }
    }

    private void showRefreshProgress(String status, int progress) {
        if (refreshPanel == null) return;
        if (!status.contentEquals(refreshStatus.getText())) refreshStatus.setText(status);
        int value=Math.max(0, Math.min(100, progress));
        if (refreshIndicator.getProgress()!=value) refreshIndicator.setProgress(value);
        if (refreshPanel.getVisibility()!=View.VISIBLE) refreshPanel.setVisibility(View.VISIBLE);
    }

    private void refreshCurrentPage() {
        if (refreshing || webView == null || webView.getUrl() == null) return;
        refreshing = true;
        refreshStarted = false;
        refreshBegin = android.os.SystemClock.uptimeMillis();
        showRefreshProgress("Refreshing… 0%", 0);
        refreshPanel.removeCallbacks(refreshHide);
        refreshPanel.postDelayed(refreshTimeout, 60000);
        // Post the reload after the gesture has finished dispatching.
        webView.post(() -> { if (refreshing) webView.reload(); });
    }

    private void refreshCompleted() {
        if (!refreshing || !refreshStarted) return;
        showRefreshProgress("Refreshing… 100%", 100);
        refreshPanel.removeCallbacks(refreshTimeout);
        refreshPanel.removeCallbacks(refreshHide);
        refreshPanel.postDelayed(refreshHide, Math.max(250L,
                650L - (android.os.SystemClock.uptimeMillis() - refreshBegin)));
    }

    private boolean atPageTop() {
        return webView != null && (webView.getScrollY() <= dp(2) || !webView.canScrollVertically(-1));
    }

    private boolean insideWebView(float x, float y) {
        if (webView == null || !webView.isShown()) return false;
        int[] xy = new int[2];
        webView.getLocationOnScreen(xy);
        return x >= xy[0] && x < xy[0] + webView.getWidth()
                && y >= xy[1] && y < xy[1] + webView.getHeight();
    }

    private void resetRefreshGesture() {
        gestureTracking = false;
        gestureArmed = false;
        if (!refreshing && refreshPanel != null) refreshPanel.setVisibility(View.GONE);
    }

    // Observe gestures before WebView consumes them. Do not interrupt normal
    // scrolling, pinch zoom, taps or horizontal gestures. Only cancel a completed pull.
    @Override public boolean dispatchTouchEvent(MotionEvent event) {
        if (webView == null || refreshPanel == null) return super.dispatchTouchEvent(event);
        float x = event.getRawX(), y = event.getRawY();
        int action = event.getActionMasked();
        if (action == MotionEvent.ACTION_DOWN) {
            resetRefreshGesture();
            gestureTracking = !refreshing && insideWebView(x,y);
            gestureArmed = gestureTracking && atPageTop();
            gestureX = x; gestureY = y;
        } else if (action == MotionEvent.ACTION_POINTER_DOWN || action == MotionEvent.ACTION_CANCEL) {
            resetRefreshGesture();
        } else if (gestureTracking && action == MotionEvent.ACTION_MOVE) {
            float dx = x - gestureX, dy = y - gestureY;
            if (!gestureArmed) {
                // Also allow a continued downward swipe after reaching the top.
                if (atPageTop() && dy > 0 && dy > Math.abs(dx)) {
                    gestureArmed = true; gestureX = x; gestureY = y;
                }
            } else if (dy < -dp(12) || (Math.abs(dx) > dp(20) && Math.abs(dx) > dy)) {
                resetRefreshGesture();
            } else if (dy >= dp(12) && dy > Math.abs(dx) * 1.2f) {
                int progress = Math.min(100, Math.round(100f * dy / dp(56)));
                showRefreshProgress(progress >= 100 ? "Release to refresh" : "Pull down to refresh", progress);
            } else if (!refreshing) {
                refreshPanel.setVisibility(View.GONE);
            }
        } else if (action == MotionEvent.ACTION_UP) {
            float dx = x - gestureX, dy = y - gestureY;
            boolean trigger = gestureTracking && gestureArmed && !refreshing
                    && dy >= dp(56) && dy > Math.abs(dx) * 1.2f;
            resetRefreshGesture();
            if (trigger) {
                MotionEvent cancel = MotionEvent.obtain(event);
                cancel.setAction(MotionEvent.ACTION_CANCEL);
                super.dispatchTouchEvent(cancel);
                cancel.recycle();
                refreshCurrentPage();
                return true;
            }
        }
        return super.dispatchTouchEvent(event);
    }

    private String pendingUser, pendingPassword, pendingNonce;
    private boolean loginOffered;
    private static final String KEY_ALIAS = "canaan_login_v1";
    private android.content.SharedPreferences vault() { return getSharedPreferences("canaan_login_vault", MODE_PRIVATE); }
    private javax.crypto.SecretKey key() throws Exception {
        java.security.KeyStore ks = java.security.KeyStore.getInstance("AndroidKeyStore"); ks.load(null);
        if (!ks.containsAlias(KEY_ALIAS)) {
            javax.crypto.KeyGenerator kg = javax.crypto.KeyGenerator.getInstance("AES", "AndroidKeyStore");
            kg.init(new android.security.keystore.KeyGenParameterSpec.Builder(KEY_ALIAS, android.security.keystore.KeyProperties.PURPOSE_ENCRYPT | android.security.keystore.KeyProperties.PURPOSE_DECRYPT).setBlockModes("GCM").setEncryptionPaddings("NoPadding").build()); kg.generateKey();
        }
        return (javax.crypto.SecretKey) ks.getKey(KEY_ALIAS, null);
    }
    private void saveCredential(String user, String password) throws Exception {
        javax.crypto.Cipher c = javax.crypto.Cipher.getInstance("AES/GCM/NoPadding"); c.init(javax.crypto.Cipher.ENCRYPT_MODE, key());
        c.updateAAD(user.getBytes(java.nio.charset.StandardCharsets.UTF_8));
        String value = android.util.Base64.encodeToString(c.getIV(), 2) + ":" + android.util.Base64.encodeToString(c.doFinal(password.getBytes(java.nio.charset.StandardCharsets.UTF_8)), 2);
        vault().edit().putString(user, value).apply();
    }
    private String readCredential(String user) throws Exception {
        String[] v = vault().getString(user, "").split(":");
        javax.crypto.Cipher c = javax.crypto.Cipher.getInstance("AES/GCM/NoPadding"); c.init(javax.crypto.Cipher.DECRYPT_MODE, key(), new javax.crypto.spec.GCMParameterSpec(128, android.util.Base64.decode(v[0], 2)));
        c.updateAAD(user.getBytes(java.nio.charset.StandardCharsets.UTF_8));
        return new String(c.doFinal(android.util.Base64.decode(v[1], 2)), java.nio.charset.StandardCharsets.UTF_8);
    }
    private boolean loginPage() { String u = webView.getUrl(); return u != null && trusted(Uri.parse(u)) && "/login".equals(Uri.parse(u).getPath()); }
    private void accountDialog() {
        if (!loginPage()) { Toast.makeText(this,"Open the login page first",Toast.LENGTH_SHORT).show(); return; }
        if (android.os.Build.VERSION.SDK_INT < 23) return;
        java.util.ArrayList<String> names = new java.util.ArrayList<>(vault().getAll().keySet()); java.util.Collections.sort(names);
        names.add("Sign in and remember a new account");
        new android.app.AlertDialog.Builder(this).setTitle("Saved accounts").setItems(names.toArray(new String[0]), (d,i) -> {
            if (i == names.size()-1) newAccount();
            else try { fillLogin(names.get(i),readCredential(names.get(i)),false); } catch(Exception e) { Toast.makeText(this,"Saved password unavailable; sign in again",Toast.LENGTH_LONG).show(); }
        }).setNegativeButton("Use normal login",null).show();
    }
    private void newAccount() {
        LinearLayout box = new LinearLayout(this); box.setOrientation(1); box.setPadding(dp(20),dp(8),dp(20),0);
        android.widget.EditText user = new android.widget.EditText(this); user.setHint("Username"); box.addView(user);
        android.widget.EditText pass = new android.widget.EditText(this); pass.setHint("Password"); pass.setInputType(129); box.addView(pass);
        new android.app.AlertDialog.Builder(this).setTitle("Sign in and remember").setMessage("Only save accounts on your private device.").setView(box).setNegativeButton("Cancel",null).setPositiveButton("Sign in",(d,w)->fillLogin(user.getText().toString(),pass.getText().toString(),true)).show();
    }
    private void fillLogin(String user,String pass,boolean remember) {
        if (!loginPage()) return;
        String nonce = java.util.UUID.randomUUID().toString();
        if (remember) { pendingUser=user; pendingPassword=pass; pendingNonce=nonce; }
        String js = "(function(){var u=document.querySelector('input[name=username]'),p=document.querySelector('input[name=password]');if(location.protocol!=='https:'||!['"+Uri.parse(APP_URL).getHost()+"','"+Uri.parse(BuildConfig.BACKEND_URL).getHost()+"'].includes(location.hostname)||location.pathname!=='/login'||!u||!p||!u.form||new URL(u.form.action).origin!==location.origin)return;u.value="+org.json.JSONObject.quote(user)+";p.value="+org.json.JSONObject.quote(pass)+";";
        if (remember) js += "var n=document.createElement('input');n.type='hidden';n.name='saved_login_nonce';n.value="+org.json.JSONObject.quote(nonce)+";u.form.appendChild(n);u.form.requestSubmit();";
        webView.evaluateJavascript(js+"})();",null);
    }
    private void credentialPage(String url) {
        Uri uri=Uri.parse(url); if (!trusted(uri) || !url.equals(webView.getUrl())) return;
        if (pendingNonce != null && "/".equals(uri.getPath()) && pendingNonce.equals(uri.getQueryParameter("saved_login_nonce"))) {
            final String u=pendingUser,p=pendingPassword; pendingUser=pendingPassword=pendingNonce=null;
            new android.app.AlertDialog.Builder(this).setTitle("Save login credentials?").setMessage("Remember this account on this device?").setNegativeButton("Not now",null).setPositiveButton("Save",(d,w)->{try {saveCredential(u,p);Toast.makeText(this,"Account saved",Toast.LENGTH_SHORT).show();}catch(Exception e){Toast.makeText(this,"Unable to save account",Toast.LENGTH_LONG).show();}}).show();
        }
        if ("/login".equals(uri.getPath())) {
            pendingUser=pendingPassword=pendingNonce=null;
            if (!loginOffered && android.os.Build.VERSION.SDK_INT >= 23) {loginOffered=true; accountDialog();}
        } else loginOffered=false;
    }
    private void removeAccounts() {
        String[] names=vault().getAll().keySet().toArray(new String[0]); java.util.Arrays.sort(names);
        new android.app.AlertDialog.Builder(this).setTitle("Remove saved account").setItems(names,(d,i)->vault().edit().remove(names[i]).apply()).setNegativeButton("Cancel",null).show();
    }
    private TextView menuButton;
    private ValueCallback<Uri[]> fileCallback;
    private String originalUserAgent;
    private String displayMode = "desktop";
    private static final int FILE_REQUEST = 100;
    private static final int UPDATE_INSTALL_REQUEST = 101;
    private static final String APP_URL = BuildConfig.PORTAL_URL;
    private static final String DESKTOP_AGENT = "Mozilla/5.0 (X11; Linux x86_64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36";

    private boolean trusted(Uri uri) {
        return uri != null && "https".equalsIgnoreCase(uri.getScheme()) && (uri.getPort() == -1 || uri.getPort() == 443) &&
            (Uri.parse(APP_URL).getHost().equalsIgnoreCase(uri.getHost()) ||
             Uri.parse(BuildConfig.BACKEND_URL).getHost().equalsIgnoreCase(uri.getHost()));
    }

    @Override
    protected void onCreate(Bundle state) {
        super.onCreate(state);
        if (state != null) displayMode = state.getString("display_mode", "desktop");
        LinearLayout root = new LinearLayout(this);
        root.setOrientation(LinearLayout.VERTICAL);
        LinearLayout toolbar = new LinearLayout(this);
        toolbar.setGravity(Gravity.CENTER_VERTICAL);
        toolbar.setBackgroundColor(Color.parseColor("#B00000"));
        toolbar.setPadding(dp(12), 0, dp(4), 0);
        TextView title = new TextView(this);
        title.setText("CANAAN PRIMARY SCHOOL NDAGGA AMIS");
        title.setTextColor(Color.WHITE);
        title.setTextSize(18);
        title.setTypeface(null, android.graphics.Typeface.BOLD);
        toolbar.addView(title, new LinearLayout.LayoutParams(0, -2, 1));
        menuButton = new TextView(this);
        menuButton.setText("\u22EE");
        menuButton.setTextSize(28);
        menuButton.setTextColor(Color.WHITE);
        menuButton.setGravity(Gravity.CENTER);
        menuButton.setContentDescription("Display settings");
        toolbar.addView(menuButton, new LinearLayout.LayoutParams(dp(48), dp(48)));
        menuButton.setOnClickListener(v -> showDisplayMenu());
        root.addView(toolbar, new LinearLayout.LayoutParams(-1, dp(48)));
        createAppUpdatePanel(root);
        webView = new WebView(this);
        // Allow the configured Android password manager to offer autofill.
        if (android.os.Build.VERSION.SDK_INT >= 26) {
            webView.setImportantForAutofill(
                android.view.View.IMPORTANT_FOR_AUTOFILL_YES
            );
        }
        FrameLayout page = new FrameLayout(this);
        page.addView(webView, new FrameLayout.LayoutParams(-1, -1));
        refreshPanel = new LinearLayout(this);
        refreshPanel.setOrientation(LinearLayout.VERTICAL);
        refreshPanel.setBackgroundColor(Color.WHITE);
        refreshPanel.setElevation(dp(4));
        refreshPanel.setPadding(dp(14), dp(6), dp(14), dp(6));
        refreshPanel.setClickable(false);
        refreshStatus = new TextView(this);
        refreshStatus.setTextColor(Color.parseColor("#B00000"));
        refreshStatus.setTextSize(13);
        refreshStatus.setGravity(Gravity.CENTER);
        refreshStatus.setTypeface(null, android.graphics.Typeface.BOLD);
        refreshPanel.addView(refreshStatus, new LinearLayout.LayoutParams(-1, -2));
        refreshIndicator = new ProgressBar(this, null, android.R.attr.progressBarStyleHorizontal);
        refreshIndicator.setIndeterminate(false);
        refreshIndicator.setMax(100);
        refreshIndicator.setProgressTintList(android.content.res.ColorStateList.valueOf(Color.parseColor("#B00000")));
        refreshIndicator.setContentDescription("Page refresh progress");
        refreshPanel.addView(refreshIndicator, new LinearLayout.LayoutParams(-1, dp(5)));
        refreshPanel.setVisibility(View.GONE);
        page.addView(refreshPanel, new FrameLayout.LayoutParams(-1, -2, Gravity.TOP));
        createDownloadPanel(page);
        root.addView(page, new LinearLayout.LayoutParams(-1, 0, 1));
        setContentView(root);
        WebSettings settings = webView.getSettings();
        originalUserAgent = settings.getUserAgentString();
        settings.setJavaScriptEnabled(true);
        settings.setSupportMultipleWindows(true);
        settings.setJavaScriptCanOpenWindowsAutomatically(true);
        settings.setDomStorageEnabled(true);
        // Use the normal HTTP cache, respecting server cache headers; never force stale results.
        settings.setCacheMode(WebSettings.LOAD_DEFAULT);
        settings.setAllowFileAccess(false);
        settings.setMixedContentMode(WebSettings.MIXED_CONTENT_NEVER_ALLOW);
        CookieManager.getInstance().setAcceptCookie(true);
        webView.addJavascriptInterface(new ReportBridge(), "CanaanReports");
        webView.setWebViewClient(new WebViewClient() {
            @Override public void onPageStarted(WebView view, String url, android.graphics.Bitmap icon) {
                if (refreshing) {
                    refreshStarted = true;
                    refreshPanel.removeCallbacks(refreshHide);
                    showRefreshProgress("Refreshing… 0%", 0);
                }
                super.onPageStarted(view, url, icon);
            }
            @Override public void onReceivedError(WebView view, WebResourceRequest request, WebResourceError error) {
                if (request.isForMainFrame() && refreshing) {
                    finishPullRefresh();
                    Toast.makeText(MainActivity.this, "Unable to refresh. Check your connection.", Toast.LENGTH_SHORT).show();
                }
                if (request.isForMainFrame() && preparingDownload) { preparingDownload=false; downloadHandler.removeCallbacks(preparationTimeout); if(pendingDownloads.isEmpty())showDownloadStatus("Download failed. Check your connection.",0,false,true); }
                super.onReceivedError(view, request, error);
            }
            @Override public boolean shouldOverrideUrlLoading(WebView view, WebResourceRequest request) {
                return handleReport(request.getUrl()) || !trusted(request.getUrl());
            }
            @Override public boolean shouldOverrideUrlLoading(WebView view, String url) {
                return handleReport(Uri.parse(url)) || !trusted(Uri.parse(url));
            }
            @Override public void onPageFinished(WebView view, String url) {
                if (refreshing && refreshStarted && view.getProgress() >= 100) refreshCompleted();
                credentialPage(url);
                if (trusted(Uri.parse(url))) installPrint(view);
                if (trusted(Uri.parse(url)) && isDesktop()) {
                    view.evaluateJavascript("(function(){var m=document.querySelector('meta[name=viewport]');if(!m){m=document.createElement('meta');m.name='viewport';document.head.appendChild(m);}m.content='width=980';})();", null);
                }
            }
        });
        webView.setWebChromeClient(new WebChromeClient() {
            @Override public void onProgressChanged(WebView view, int progress) {
                if (refreshing && refreshStarted) {
                    showRefreshProgress("Refreshing… " + progress + "%", progress);
                    if (progress >= 100) refreshCompleted();
                }
                super.onProgressChanged(view, progress);
            }
            @Override public boolean onCreateWindow(WebView view, boolean dialog, boolean gesture, android.os.Message result) {
                if (!trusted(Uri.parse(view.getUrl()))) return false;
                WebView popup = new WebView(MainActivity.this);
                popup.setWebViewClient(new WebViewClient() {
                    @Override public boolean shouldOverrideUrlLoading(WebView v, WebResourceRequest r) {
                        String url = r.getUrl().toString();
                        if (trusted(r.getUrl())) { if (!handleReport(r.getUrl())) webView.loadUrl(url); }
                        v.post(v::destroy); return true;
                    }
                });
                ((WebView.WebViewTransport)result.obj).setWebView(popup);
                result.sendToTarget(); return true;
            }
            @Override public boolean onShowFileChooser(WebView view, ValueCallback<Uri[]> callback, FileChooserParams params) {
                if (fileCallback != null) fileCallback.onReceiveValue(null);
                fileCallback = callback;
                try { startActivityForResult(params.createIntent(), FILE_REQUEST); }
                catch (Exception e) { fileCallback.onReceiveValue(null); fileCallback = null; }
                return true;
            }
        });
        webView.setDownloadListener((url, agent, disposition, mime, length) -> {
            Uri u = Uri.parse(url);
            if ("application/pdf".equalsIgnoreCase(mime) && !isDownload(u) && (disposition == null || !disposition.toLowerCase(java.util.Locale.ROOT).contains("attachment"))) openPreview(url);
            else download(url, agent, disposition, mime, false);
        });
        android.content.IntentFilter filter = new android.content.IntentFilter(DownloadManager.ACTION_DOWNLOAD_COMPLETE);
        if (android.os.Build.VERSION.SDK_INT >= 33) registerReceiver(completed, filter, android.content.Context.RECEIVER_EXPORTED);
        else registerReceiver(completed, filter);
        if(state!=null){long[] ids=state.getLongArray("download_ids");boolean[] prints=state.getBooleanArray("download_prints");String[] names=state.getStringArray("download_names");if(ids!=null&&prints!=null&&names!=null){for(int i=0;i<ids.length&&i<prints.length&&i<names.length;i++){pendingDownloads.put(ids[i],prints[i]);downloadNames.put(ids[i],names[i]);usedDownloadNames.add(names[i]);}if(!pendingDownloads.isEmpty())downloadHandler.post(pollDownloads);}}
        applyDisplayMode(false);
        if (state == null || webView.restoreState(state) == null) webView.loadUrl(APP_URL);
    }
    private boolean isDownload(Uri u) {
        if (u == null || u.getPath() == null) return false;
        if (u.getQueryParameter("preview") != null || "preview".equals(u.getQueryParameter("mode"))) return false;
        String path=u.getPath();
        return "1".equals(u.getQueryParameter("canaan_download")) || "1".equals(u.getQueryParameter("download")) || "pdf".equals(u.getQueryParameter("download")) || "download".equals(u.getQueryParameter("mode"))
                || path.matches("/reports?/\\d+/(?:\\d+|all)\\.pdf") || java.util.Arrays.asList("/backup","/users/import-template","/users/credentials-cards-pdf","/users/export-pdf","/marks/import-template.csv","/learner-progress/class-download","/class-learner-performance","/graphical-performance/pdf","/performance-trend/pdf","/performance-trend/download").contains(path);
    }
    private boolean handleReport(Uri u) {
        if (!trusted(u)) return false;
        if (isDownload(u) && android.os.Build.VERSION.SDK_INT >= 29) {
            download(u.toString(), webView.getSettings().getUserAgentString(), null, null, false); return true;
        }
        if (u.getPath() != null && !isDownload(u) && (u.getPath().endsWith(".pdf") || "preview".equals(u.getQueryParameter("mode")))) {
            openPreview(u.toString()); return true;
        }
        return false;
    }
    private class ReportBridge {
        @JavascriptInterface public void prepareDownload(String url) {
            runOnUiThread(() -> {String current=webView.getUrl();if(current!=null && trusted(Uri.parse(current)) && url!=null && trusted(Uri.parse(url)) && isDownload(Uri.parse(url)))prepareDownloadUi();});
        }
        @JavascriptInterface public void startDownload(String url) {
            runOnUiThread(() -> {
                String current=webView.getUrl();
                if(current==null || url==null || !trusted(Uri.parse(current)) || !trusted(Uri.parse(url)) || !Uri.parse(current).getHost().equalsIgnoreCase(Uri.parse(url).getHost()) || !isDownload(Uri.parse(url))) return;
                if(android.os.Build.VERSION.SDK_INT >= 29) download(url,webView.getSettings().getUserAgentString(),null,null,false);
                else { prepareDownloadUi(); webView.loadUrl(url); }
            });
        }
        @JavascriptInterface public void printPage() {
            runOnUiThread(() -> { if (trusted(Uri.parse(webView.getUrl()))) {
                android.print.PrintManager pm = (android.print.PrintManager)getSystemService(PRINT_SERVICE);
                pm.print("CANAAN PRIMARY SCHOOL NDAGGA AMIS Report", webView.createPrintDocumentAdapter("CANAAN PRIMARY SCHOOL NDAGGA AMIS Report"), new android.print.PrintAttributes.Builder().build());
            }});
        }
        @JavascriptInterface public void report(String url, boolean print) {
            runOnUiThread(() -> { if (trusted(Uri.parse(webView.getUrl())) && trusted(Uri.parse(url))) fetchReport(url, print); });
        }
    }
    private void installPrint(WebView view) {
        view.evaluateJavascript("(function(){if(window.__canaanReports)return;window.__canaanReports=true;var abs=function(u){return new URL(u,location.href).href;};window.print=function(){CanaanReports.printPage();};window.printMarksheetPdf=function(id){CanaanReports.report(abs('/marksheet/'+encodeURIComponent(id)+'.pdf'),true);};var dl=function(u){var a=new URL(u,location.href),p=a.pathname,q=a.searchParams;return !q.has('preview')&&q.get('mode')!=='preview'&&(q.has('canaan_download')||q.has('download')||q.get('mode')==='download'||/^\\/reports?\\/\\d+\\/(?:\\d+|all)\\.pdf$/.test(p)||['/users/credentials-cards-pdf','/users/export-pdf','/graphical-performance/pdf','/performance-trend/pdf','/performance-trend/download'].indexOf(p)>=0);};var old=window.open;window.open=function(u){if(u&&!dl(u)&&(/\\.pdf(?:[?#]|$)|[?&]mode=preview/.test(u))){CanaanReports.report(abs(u),false);return null;}return old.apply(window,arguments);};document.addEventListener('click',function(e){var a=e.target.closest('a');if(!a)return;var u=new URL(a.href,location.href);if(u.origin===location.origin&&!dl(u)&&(/\\.pdf$/.test(u.pathname)||u.searchParams.get('mode')==='preview')){e.preventDefault();e.stopImmediatePropagation();CanaanReports.report(u.href,false);}},true);})();", null);
    }
    private void openPreview(String url) { fetchReport(url, false); }
    private void fetchReport(String url, boolean print) {
        if (!trusted(Uri.parse(url))) return;
        String agent = webView.getSettings().getUserAgentString();
        Toast.makeText(this,"Loading report…",Toast.LENGTH_SHORT).show();
        new Thread(() -> {
            java.io.File file = null;
            try {
                java.net.URL current = new java.net.URL(url);
                for (int i=0;i<6;i++) {
                    if (!trusted(Uri.parse(current.toString()))) throw new java.io.IOException("Untrusted redirect");
                    javax.net.ssl.HttpsURLConnection c = (javax.net.ssl.HttpsURLConnection)current.openConnection();
                    try {
                        c.setInstanceFollowRedirects(false); c.setConnectTimeout(30000); c.setReadTimeout(60000);
                        String cookie = CookieManager.getInstance().getCookie(current.toString());
                        if(cookie!=null)c.setRequestProperty("Cookie",cookie);
                        c.setRequestProperty("User-Agent",agent);
                        int status=c.getResponseCode();
                        if(status>=300&&status<400){current=new java.net.URL(current,c.getHeaderField("Location"));continue;}
                        if(status!=200)throw new java.io.IOException("HTTP "+status);
                        file=java.io.File.createTempFile("canaan-report-",".pdf",getCacheDir());
                        try(java.io.InputStream in=c.getInputStream();java.io.FileOutputStream out=new java.io.FileOutputStream(file)){
                            byte[] buf=new byte[16384];int n;long total=0;while((n=in.read(buf))!=-1){total+=n;if(total>100L*1024*1024)throw new java.io.IOException("Report too large");out.write(buf,0,n);}
                        }
                        try(java.io.RandomAccessFile check=new java.io.RandomAccessFile(file,"r")){byte[] magic=new byte[5];check.readFully(magic);if(!"%PDF-".equals(new String(magic,java.nio.charset.StandardCharsets.US_ASCII)))throw new java.io.IOException("Server did not return a PDF. Sign in again or check permissions.");}
                        final java.io.File ready=file;
                        runOnUiThread(() -> {if(isFinishing()){ready.delete();return;}if(print)printPdf(Uri.fromFile(ready));else showPdf(ready);});return;
                    } finally {c.disconnect();}
                }
                throw new java.io.IOException("Too many redirects");
            } catch(Exception e){if(file!=null)file.delete();runOnUiThread(() -> Toast.makeText(this,"Cannot open report: "+e.getMessage(),Toast.LENGTH_LONG).show());}
        }).start();
    }
    private void showPdf(java.io.File file) {
        try {
            android.graphics.pdf.PdfRenderer renderer=new android.graphics.pdf.PdfRenderer(android.os.ParcelFileDescriptor.open(file,android.os.ParcelFileDescriptor.MODE_READ_ONLY));
            android.app.Dialog dialog=new android.app.Dialog(this);
            LinearLayout layout=new LinearLayout(this);layout.setOrientation(LinearLayout.VERTICAL);
            LinearLayout bar=new LinearLayout(this);
            android.widget.Button prev=new android.widget.Button(this),next=new android.widget.Button(this),print=new android.widget.Button(this),close=new android.widget.Button(this);
            prev.setText("‹");next.setText("›");print.setText("PRINT");close.setText("CLOSE");
            TextView count=new TextView(this);count.setGravity(Gravity.CENTER);
            bar.addView(prev);bar.addView(count,new LinearLayout.LayoutParams(0,-1,1));bar.addView(next);bar.addView(print);bar.addView(close);layout.addView(bar);
            android.widget.ScrollView scroll=new android.widget.ScrollView(this);android.widget.HorizontalScrollView horizontal=new android.widget.HorizontalScrollView(this);
            android.widget.ImageView pageView=new android.widget.ImageView(this);horizontal.addView(pageView);scroll.addView(horizontal);layout.addView(scroll,new LinearLayout.LayoutParams(-1,0,1));
            int[] index={0};android.graphics.Bitmap[] bitmap={null};
            final int pages=renderer.getPageCount();
            final int renderWidth=Math.min(2000,Math.max(1000,getResources().getDisplayMetrics().widthPixels*2));
            final java.util.concurrent.ExecutorService pdfWorker=java.util.concurrent.Executors.newSingleThreadExecutor();
            final boolean[] closed={false};
            Runnable render=() -> {
                if(closed[0])return;
                final int requested=index[0];
                prev.setEnabled(false);next.setEnabled(false);count.setText("Loading…");
                pdfWorker.execute(()->{
                    android.graphics.Bitmap image=null;
                    try(android.graphics.pdf.PdfRenderer.Page page=renderer.openPage(requested)){
                        int h=Math.max(1,(int)((long)renderWidth*page.getHeight()/page.getWidth()));
                        image=android.graphics.Bitmap.createBitmap(renderWidth,h,android.graphics.Bitmap.Config.ARGB_8888);
                        image.eraseColor(Color.WHITE);page.render(image,null,null,android.graphics.pdf.PdfRenderer.Page.RENDER_MODE_FOR_DISPLAY);
                        final android.graphics.Bitmap ready=image;
                        runOnUiThread(()->{
                            if(closed[0]||isDestroyed()){ready.recycle();return;}
                            pageView.setImageBitmap(ready);pageView.setLayoutParams(new android.widget.FrameLayout.LayoutParams(ready.getWidth(),ready.getHeight()));
                            if(bitmap[0]!=null)bitmap[0].recycle();bitmap[0]=ready;
                            count.setText((requested+1)+" / "+pages);prev.setEnabled(requested>0);next.setEnabled(requested+1<pages);
                            scroll.scrollTo(0,0);horizontal.scrollTo(0,0);
                        });
                    }catch(Exception e){
                        if(image!=null)image.recycle();
                        runOnUiThread(()->{if(!closed[0]){count.setText("Unable to render");prev.setEnabled(requested>0);next.setEnabled(requested+1<pages);Toast.makeText(this,"Cannot render PDF page",Toast.LENGTH_LONG).show();}});
                    }
                });
            };
            prev.setOnClickListener(v->{if(index[0]>0){index[0]--;render.run();}});next.setOnClickListener(v->{if(index[0]+1<pages){index[0]++;render.run();}});
            print.setOnClickListener(v->printPdf(Uri.fromFile(file)));close.setOnClickListener(v->dialog.dismiss());
            dialog.setOnDismissListener(d->{closed[0]=true;pageView.setImageDrawable(null);if(bitmap[0]!=null)bitmap[0].recycle();pdfWorker.execute(renderer::close);pdfWorker.shutdown();});
            dialog.setContentView(layout);dialog.show();dialog.getWindow().setLayout(-1,-1);render.run();
        }catch(Exception e){Toast.makeText(this,"Unable to preview PDF",Toast.LENGTH_LONG).show();}
    }
    private final java.util.Map<Long,Boolean> pendingDownloads = new java.util.LinkedHashMap<>();
    private final java.util.Map<Long,String> downloadNames = new java.util.HashMap<>();
    private final java.util.Set<String> usedDownloadNames = java.util.Collections.synchronizedSet(new java.util.HashSet<>());
    private LinearLayout downloadPanel;
    private TextView downloadStatus;
    private ProgressBar downloadProgress;
    private final android.os.Handler downloadHandler = new android.os.Handler(android.os.Looper.getMainLooper());
    private boolean preparingDownload;
    private boolean downloadQueryRunning;
    private final java.util.concurrent.ExecutorService downloadWorker = java.util.concurrent.Executors.newSingleThreadExecutor();
    private final Runnable preparationTimeout = () -> {
        if (!preparingDownload) return;
        preparingDownload = false;
        if (pendingDownloads.isEmpty()) showDownloadStatus("Download did not start. Please try again.", 0, false, true);
    };
    private final java.util.Set<String> nativeDownloads = new java.util.HashSet<>();
    private final Runnable hideDownload = () -> {
        if (!preparingDownload && pendingDownloads.isEmpty() && nativeDownloads.isEmpty() && downloadPanel != null) downloadPanel.setVisibility(View.GONE);
    };
    private final Runnable pollDownloads = new Runnable() {
        @Override public void run() {
            updateDownloads();
            if (!pendingDownloads.isEmpty()) downloadHandler.postDelayed(this, 700);
        }
    };
    private void createDownloadPanel(FrameLayout page) {
        downloadPanel = new LinearLayout(this);
        downloadPanel.setOrientation(LinearLayout.VERTICAL);
        downloadPanel.setBackgroundColor(Color.WHITE);
        downloadPanel.setElevation(dp(6));
        downloadPanel.setPadding(dp(14),dp(10),dp(14),dp(10));
        downloadStatus = new TextView(this);
        downloadStatus.setTextColor(Color.parseColor("#202124"));
        downloadStatus.setTextSize(14);
        downloadStatus.setMaxLines(3);
        downloadStatus.setTypeface(null, android.graphics.Typeface.BOLD);
        downloadPanel.addView(downloadStatus,new LinearLayout.LayoutParams(-1,-2));
        downloadProgress = new ProgressBar(this,null,android.R.attr.progressBarStyleHorizontal);
        downloadProgress.setMax(100);
        android.content.res.ColorStateList red=android.content.res.ColorStateList.valueOf(Color.parseColor("#B00000"));
        downloadProgress.setProgressTintList(red);
        downloadProgress.setIndeterminateTintList(red);
        downloadProgress.setContentDescription("File download progress");
        LinearLayout.LayoutParams progressParams=new LinearLayout.LayoutParams(-1,dp(7));
        progressParams.topMargin=dp(5);
        downloadPanel.addView(downloadProgress,progressParams);
        downloadPanel.setVisibility(View.GONE);
        page.addView(downloadPanel,new FrameLayout.LayoutParams(-1,-2,Gravity.BOTTOM));
    }
    private void showDownloadStatus(String text,int percent,boolean indeterminate,boolean done) {
        if (downloadPanel == null) return;
        downloadHandler.removeCallbacks(hideDownload);
        if (!text.contentEquals(downloadStatus.getText())) downloadStatus.setText(text);
        if (downloadProgress.isIndeterminate()!=indeterminate) downloadProgress.setIndeterminate(indeterminate);
        int value=Math.max(0,Math.min(100,percent));
        if (!indeterminate && downloadProgress.getProgress()!=value) downloadProgress.setProgress(value);
        if (downloadPanel.getVisibility()!=View.VISIBLE) downloadPanel.setVisibility(View.VISIBLE);
        if (done) downloadHandler.postDelayed(hideDownload,3500);
    }
    private void prepareDownloadUi() {
        preparingDownload = true;
        downloadHandler.removeCallbacks(preparationTimeout);
        downloadHandler.postDelayed(preparationTimeout,180000);
        if (pendingDownloads.isEmpty()) showDownloadStatus("Preparing download…",0,true,false);
    }
    private String byteLabel(long bytes) {
        return bytes>=1048576 ? String.format(java.util.Locale.US,"%.1f MB",bytes/1048576.0) : String.format(java.util.Locale.US,"%.1f KB",bytes/1024.0);
    }
    private synchronized String availableDownloadName(String name) {
        name = name.replaceAll("[\\\\/\\p{Cntrl}]","_");
        if (name.isEmpty() || ".".equals(name) || "..".equals(name)) name="download";
        java.io.File directory=Environment.getExternalStoragePublicDirectory(Environment.DIRECTORY_DOWNLOADS);
        String result=name;
        int dot=name.lastIndexOf('.');
        String stem=dot>0?name.substring(0,dot):name, ext=dot>0?name.substring(dot):"";
        for(int i=1;usedDownloadNames.contains(result)||new java.io.File(directory,result).exists();i++) result=stem+" ("+i+")"+ext;
        usedDownloadNames.add(result);
        return result;
    }
    private void download(String url, String agent, String disposition, String mime, boolean print) {
        if(android.os.Build.VERSION.SDK_INT >= 29) {
            startPublicDownload(url,agent,disposition,mime,print); return;
        }
        preparingDownload=false;
        downloadHandler.removeCallbacks(preparationTimeout);
        try {
            Uri uri = Uri.parse(url); if (!trusted(uri)) throw new SecurityException("Untrusted download URL");
            String filename = availableDownloadName(URLUtil.guessFileName(url, disposition, mime));
            DownloadManager.Request request = new DownloadManager.Request(uri);
            String cookies = CookieManager.getInstance().getCookie(url);
            if (cookies != null) request.addRequestHeader("Cookie", cookies);
            if (agent != null) request.addRequestHeader("User-Agent", agent);
            request.setTitle(filename);
            request.setDescription("CANAAN PRIMARY SCHOOL NDAGGA AMIS file download");
            if (mime != null) request.setMimeType(mime);
            request.setNotificationVisibility(DownloadManager.Request.VISIBILITY_VISIBLE_NOTIFY_COMPLETED);
            request.setDestinationInExternalPublicDir(Environment.DIRECTORY_DOWNLOADS,filename);
            long id = ((DownloadManager)getSystemService(DOWNLOAD_SERVICE)).enqueue(request);
            pendingDownloads.put(id, print);
            downloadNames.put(id,filename);
            showDownloadStatus("Downloading "+filename+"\nWaiting for server…",0,true,false);
            downloadHandler.removeCallbacks(pollDownloads);
            downloadHandler.post(pollDownloads);
        } catch (Exception e) {
            showDownloadStatus("Download failed: "+(e.getMessage()==null?"Check storage permission and connection":e.getMessage()),0,false,true);
            Toast.makeText(this,"Download failed",Toast.LENGTH_LONG).show();
        }
    }
    private final java.util.concurrent.ExecutorService nativeDownloadWorker = java.util.concurrent.Executors.newSingleThreadExecutor();
    private Uri lastSavedUri;
    private String lastSavedMime, lastSavedName;

    private void startPublicDownload(String url,String agent,String disposition,String mime,boolean print) {
        if(url==null || !trusted(Uri.parse(url))) {
            showDownloadStatus("Download failed: unsupported or untrusted URL",0,false,true); return;
        }
        if(!nativeDownloads.add(url)) return;
        preparingDownload=false;
        downloadHandler.removeCallbacks(preparationTimeout);
        showDownloadStatus(nativeDownloads.size()>1?"Download queued…":"Preparing download…",0,true,false);
        final String userAgent=agent==null?webView.getSettings().getUserAgentString():agent;
        nativeDownloadWorker.execute(()->{
            android.content.ContentResolver resolver=getContentResolver();
            Uri saved=null;
            try {
                java.net.URL current=new java.net.URL(url);
                for(int i=0;i<6;i++) {
                    if(!trusted(Uri.parse(current.toString()))) throw new java.io.IOException("Untrusted download redirect");
                    javax.net.ssl.HttpsURLConnection connection=(javax.net.ssl.HttpsURLConnection)current.openConnection();
                    try {
                        connection.setInstanceFollowRedirects(false);
                        connection.setConnectTimeout(30000); connection.setReadTimeout(120000);
                        connection.setRequestProperty("User-Agent",userAgent);
                        connection.setRequestProperty("Accept-Encoding","identity");
                        String cookie=CookieManager.getInstance().getCookie(current.toString());
                        if(cookie!=null) connection.setRequestProperty("Cookie",cookie);
                        int status=connection.getResponseCode();
                        if(status>=300 && status<400) {
                            String location=connection.getHeaderField("Location");
                            if(location==null) throw new java.io.IOException("Missing redirect destination");
                            current=new java.net.URL(current,location); continue;
                        }
                        if(status!=200) throw new java.io.IOException("Server returned HTTP "+status+". Check your login and permissions.");
                        String headerType=connection.getContentType();
                        String actualType=headerType==null?"":headerType.split(";",2)[0].trim().toLowerCase(java.util.Locale.ROOT);
                        String headerDisposition=connection.getHeaderField("Content-Disposition");
                        if(actualType.equals("text/html") || actualType.equals("application/xhtml+xml") || actualType.equals("application/json"))
                            throw new java.io.IOException("Server returned a page instead of a file. Sign in again or check permissions.");
                        String finalDisposition=headerDisposition==null?disposition:headerDisposition;
                        if((finalDisposition==null || !finalDisposition.toLowerCase(java.util.Locale.ROOT).contains("attachment")) && !actualType.equals("application/pdf"))
                            throw new java.io.IOException("Server did not return a downloadable attachment.");
                        if(actualType.isEmpty()) actualType=mime==null?"application/octet-stream":mime.split(";",2)[0];
                        final String name=availableDownloadName(URLUtil.guessFileName(current.toString(),finalDisposition,actualType));
                        final String type=downloadMime(name,actualType);
                        android.content.ContentValues values=new android.content.ContentValues();
                        values.put(android.provider.MediaStore.MediaColumns.DISPLAY_NAME,name);
                        values.put(android.provider.MediaStore.MediaColumns.MIME_TYPE,type);
                        values.put(android.provider.MediaStore.MediaColumns.RELATIVE_PATH,Environment.DIRECTORY_DOWNLOADS+"/");
                        values.put(android.provider.MediaStore.MediaColumns.IS_PENDING,1);
                        saved=resolver.insert(android.provider.MediaStore.Downloads.EXTERNAL_CONTENT_URI,values);
                        if(saved==null) throw new java.io.IOException("Cannot create file in Downloads");
                        final long total=connection.getContentLengthLong();
                        long received=0,lastUpdate=0;
                        try(java.io.BufferedInputStream input=new java.io.BufferedInputStream(connection.getInputStream());
                            java.io.OutputStream output=resolver.openOutputStream(saved,"w")) {
                            if(output==null) throw new java.io.IOException("Cannot write to Downloads");
                            if("application/pdf".equals(type)) {
                                input.mark(5); byte[] magic=new byte[5];
                                new java.io.DataInputStream(input).readFully(magic); input.reset();
                                if(!"%PDF-".equals(new String(magic,java.nio.charset.StandardCharsets.US_ASCII))) throw new java.io.IOException("Invalid PDF received");
                            }
                            byte[] buffer=new byte[65536]; int count;
                            while((count=input.read(buffer))!=-1) {
                                if(Thread.currentThread().isInterrupted()) throw new java.io.InterruptedIOException("Download interrupted");
                                output.write(buffer,0,count); received+=count;
                                long now=android.os.SystemClock.elapsedRealtime();
                                if(now-lastUpdate>=250) {
                                    lastUpdate=now; final long bytes=received;
                                    runOnUiThread(()->{if(!isDestroyed()) showDownloadStatus("Downloading "+name+"\n"+(total>0?Math.min(99,(int)(bytes*100.0/total))+"% — "+byteLabel(bytes)+" / "+byteLabel(total):byteLabel(bytes)+" received"),total>0?Math.min(99,(int)(bytes*100.0/total)):0,total<=0,false);});
                                }
                            }
                            output.flush();
                        }
                        if(received<=0 || (total>=0 && received!=total)) throw new java.io.IOException("Incomplete or empty download");
                        android.content.ContentValues ready=new android.content.ContentValues();
                        ready.put(android.provider.MediaStore.MediaColumns.IS_PENDING,0);
                        if(resolver.update(saved,ready,null,null)!=1) throw new java.io.IOException("Cannot publish downloaded file");
                        final Uri finished=saved;
                        String actualName=name;
                        try(android.database.Cursor c=resolver.query(finished,new String[]{android.provider.MediaStore.MediaColumns.DISPLAY_NAME},null,null,null)) {
                            if(c!=null && c.moveToFirst()) actualName=c.getString(0);
                        }catch(Exception ignored){}
                        final String visibleName=actualName;
                        runOnUiThread(()->{
                            nativeDownloads.remove(url);
                            rememberSavedFile(finished,type,visibleName);
                            if(isDestroyed() || isFinishing()) return;
                            showDownloadStatus("100% — Saved to Downloads\n"+visibleName,100,false,true);
                            Toast.makeText(this,"Saved to Downloads: "+visibleName,Toast.LENGTH_SHORT).show();
                            if(print) printPdf(finished); else openSavedFile(finished,type);
                        });
                        return;
                    } finally {connection.disconnect();}
                }
                throw new java.io.IOException("Too many redirects");
            } catch(Exception error) {
                if(saved!=null) try{resolver.delete(saved,null,null);}catch(Exception ignored){}
                final String reason=error.getMessage()==null?"Check your connection and storage":error.getMessage();
                runOnUiThread(()->{nativeDownloads.remove(url);if(!isDestroyed()) {showDownloadStatus("Download failed: "+reason,0,false,true);Toast.makeText(this,reason,Toast.LENGTH_LONG).show();}});
            }
        });
    }
    private String downloadMime(String name,String type) {
        if(type!=null && !type.isEmpty() && !"application/octet-stream".equalsIgnoreCase(type)) return type;
        String extension=android.webkit.MimeTypeMap.getFileExtensionFromUrl(Uri.encode(name,".") );
        String guess=android.webkit.MimeTypeMap.getSingleton().getMimeTypeFromExtension(extension.toLowerCase(java.util.Locale.ROOT));
        return guess==null?"application/octet-stream":guess;
    }
    private void rememberSavedFile(Uri uri,String mime,String name) {
        lastSavedUri=uri;lastSavedMime=mime;lastSavedName=name;
        getSharedPreferences("canaan_last_download",MODE_PRIVATE).edit().putString("uri",uri.toString()).putString("mime",mime).putString("name",name).apply();
    }
    private void openLastSavedFile() {
        if(lastSavedUri==null) {
            android.content.SharedPreferences pref=getSharedPreferences("canaan_last_download",MODE_PRIVATE);
            String uri=pref.getString("uri",null);
            if(uri!=null){lastSavedUri=Uri.parse(uri);lastSavedMime=pref.getString("mime","application/octet-stream");lastSavedName=pref.getString("name","download");}
        }
        if(lastSavedUri!=null) openSavedFile(lastSavedUri,lastSavedMime);
        else showDownloadsFolder();
    }
    private void showDownloadsFolder() {
        try { startActivity(new Intent(DownloadManager.ACTION_VIEW_DOWNLOADS)); }
        catch(Exception error){Toast.makeText(this,"Open Files or File Manager > Downloads",Toast.LENGTH_LONG).show();}
    }
    private void openSavedFile(Uri file,String mime) {
        if(file==null){showDownloadsFolder();return;}
        final String type=mime==null?"application/octet-stream":mime;
        Intent view=new Intent(Intent.ACTION_VIEW).setDataAndType(file,type).addFlags(Intent.FLAG_GRANT_READ_URI_PERMISSION);
        view.setClipData(android.content.ClipData.newRawUri("CANAAN PRIMARY SCHOOL NDAGGA AMIS download",file));
        try {startActivity(view);return;} catch(Exception ignored){}
        if("application/pdf".equalsIgnoreCase(type)) {
            // Built-in PDF viewer when no external PDF application is installed.
            new Thread(()->{
                java.io.File cache=null;
                try {
                    cache=java.io.File.createTempFile("canaan-downloaded-",".pdf",getCacheDir());
                    try(java.io.InputStream in=getContentResolver().openInputStream(file);java.io.OutputStream out=new java.io.FileOutputStream(cache)){
                        if(in==null) throw new java.io.IOException("File no longer available");
                        byte[] buf=new byte[65536];int n;while((n=in.read(buf))!=-1)out.write(buf,0,n);
                    }
                    final java.io.File ready=cache;
                    runOnUiThread(()->{if(!isDestroyed()&&!isFinishing())showPdf(ready);else ready.delete();});
                }catch(Exception error){if(cache!=null)cache.delete();runOnUiThread(()->{if(!isDestroyed())Toast.makeText(this,"Cannot open file. Check Files > Downloads.",Toast.LENGTH_LONG).show();});}
            }).start();
        } else {Toast.makeText(this,"Saved in Downloads. No compatible file viewer is installed.",Toast.LENGTH_LONG).show();showDownloadsFolder();}
    }
    private static final class DownloadSnapshot {
        final long id, received, total;
        final int status;
        DownloadSnapshot(long id,int status,long received,long total){this.id=id;this.status=status;this.received=received;this.total=total;}
    }
    private void updateDownloads() {
        if(pendingDownloads.isEmpty() || downloadQueryRunning || downloadWorker.isShutdown())return;
        final long[] ids=new long[pendingDownloads.size()];int n=0;
        for(Long id:pendingDownloads.keySet())ids[n++]=id;
        downloadQueryRunning=true;
        downloadWorker.execute(()->{
            java.util.List<DownloadSnapshot> snapshots=new java.util.ArrayList<>();
            try {
                DownloadManager dm=(DownloadManager)getSystemService(DOWNLOAD_SERVICE);
                try(android.database.Cursor c=dm.query(new DownloadManager.Query().setFilterById(ids))) {
                    if(c!=null)while(c.moveToNext())snapshots.add(new DownloadSnapshot(
                        c.getLong(c.getColumnIndexOrThrow(DownloadManager.COLUMN_ID)),
                        c.getInt(c.getColumnIndexOrThrow(DownloadManager.COLUMN_STATUS)),
                        c.getLong(c.getColumnIndexOrThrow(DownloadManager.COLUMN_BYTES_DOWNLOADED_SO_FAR)),
                        c.getLong(c.getColumnIndexOrThrow(DownloadManager.COLUMN_TOTAL_SIZE_BYTES))));
                }
            }catch(Exception ignored){}
            runOnUiThread(()->{
                downloadQueryRunning=false;
                if(isFinishing()||isDestroyed())return;
                long received=0,total=0;boolean known=true,paused=false;int active=0;String name="";
                for(DownloadSnapshot item:snapshots){
                    if(!pendingDownloads.containsKey(item.id))continue;
                    if(item.status==DownloadManager.STATUS_SUCCESSFUL||item.status==DownloadManager.STATUS_FAILED){finishDownload(item.id);continue;}
                    active++;name=downloadNames.get(item.id);
                    received+=Math.max(0,item.received);if(item.total<=0)known=false;else total+=item.total;
                    paused|=item.status==DownloadManager.STATUS_PAUSED;
                }
                if(active>0){
                    String title=active==1?"Downloading "+name:"Downloading "+active+" files";
                    int percent=known&&total>0?(int)Math.min(99,received*100.0/total):0;
                    String detail=known&&total>0?percent+"% — "+byteLabel(received)+" / "+byteLabel(total):received>0?byteLabel(received)+" received":"Waiting for server…";
                    if(paused)detail="Waiting for network — "+detail;
                    showDownloadStatus(title+"\n"+detail,percent,!known||total<=0,false);
                }
            });
        });
    }
    private void finishDownload(long id) {
        if (!pendingDownloads.containsKey(id)) return;
        DownloadManager dm = (DownloadManager)getSystemService(DOWNLOAD_SERVICE);
        try (android.database.Cursor c = dm.query(new DownloadManager.Query().setFilterById(id))) {
            if (c==null||!c.moveToFirst()) return;
            int status = c.getInt(c.getColumnIndexOrThrow(DownloadManager.COLUMN_STATUS));
            if (status != DownloadManager.STATUS_SUCCESSFUL && status != DownloadManager.STATUS_FAILED) return;
            boolean print = pendingDownloads.remove(id);
            String name=downloadNames.remove(id);
            if (status != DownloadManager.STATUS_SUCCESSFUL) {
                if(pendingDownloads.isEmpty())showDownloadStatus("Download failed: "+name,0,false,true);
                Toast.makeText(this,"Download failed: "+name,Toast.LENGTH_LONG).show(); return;
            }
            Uri file = dm.getUriForDownloadedFile(id);
            if(file==null){showDownloadStatus("Download completed but the file is unavailable",0,false,true);showDownloadsFolder();return;}
            String type=downloadMime(name,dm.getMimeTypeForDownloadedFile(id));
            rememberSavedFile(file,type,name);
            if(pendingDownloads.isEmpty())showDownloadStatus("100% — Saved to Downloads\n"+name,100,false,true);
            Toast.makeText(this,"Saved to Downloads: "+name,Toast.LENGTH_SHORT).show();
            if(print) printPdf(file); else openSavedFile(file,type);
        } catch (Exception e) { Toast.makeText(this,"Unable to open download",Toast.LENGTH_LONG).show(); }
    }
    private final android.content.BroadcastReceiver completed = new android.content.BroadcastReceiver() {
        @Override public void onReceive(android.content.Context context, Intent intent) {
            if (DownloadManager.ACTION_DOWNLOAD_COMPLETE.equals(intent.getAction())) finishDownload(intent.getLongExtra(DownloadManager.EXTRA_DOWNLOAD_ID,-1));
        }
    };
    private void printPdf(Uri file) {
        android.print.PrintManager pm = (android.print.PrintManager)getSystemService(PRINT_SERVICE);
        pm.print("CANAAN PRIMARY SCHOOL NDAGGA AMIS Marksheet", new android.print.PrintDocumentAdapter() {
            @Override public void onLayout(android.print.PrintAttributes oldA, android.print.PrintAttributes newA, android.os.CancellationSignal cancel, LayoutResultCallback cb, Bundle extras) {
                if (cancel.isCanceled()) { cb.onLayoutCancelled(); return; }
                cb.onLayoutFinished(new android.print.PrintDocumentInfo.Builder("Marksheet.pdf").setContentType(android.print.PrintDocumentInfo.CONTENT_TYPE_DOCUMENT).build(), true);
            }
            @Override public void onWrite(android.print.PageRange[] pages, android.os.ParcelFileDescriptor dest, android.os.CancellationSignal cancel, WriteResultCallback cb) {
                new Thread(() -> {
                    try (java.io.InputStream in = getContentResolver().openInputStream(file); java.io.OutputStream out = new android.os.ParcelFileDescriptor.AutoCloseOutputStream(dest)) {
                        byte[] buf = new byte[8192]; int n;
                        while ((n=in.read(buf))!=-1 && !cancel.isCanceled()) out.write(buf,0,n);
                        if (cancel.isCanceled()) cb.onWriteCancelled(); else cb.onWriteFinished(new android.print.PageRange[]{android.print.PageRange.ALL_PAGES});
                    } catch(Exception e) { cb.onWriteFailed("Unable to print PDF"); }
                }).start();
            }
        }, new android.print.PrintAttributes.Builder().build());
    }
    @Override protected void onDestroy() { updateForeground=false; updateHandler.removeCallbacksAndMessages(null); finishPullRefresh(); downloadHandler.removeCallbacksAndMessages(null); downloadWorker.shutdownNow(); nativeDownloadWorker.shutdown(); unregisterReceiver(completed); super.onDestroy(); }
    private int dp(float n) { return Math.round(n * getResources().getDisplayMetrics().density); }
    private boolean isDesktop() {
        return "desktop".equals(displayMode) || ("auto".equals(displayMode) && getResources().getConfiguration().screenWidthDp >= 600);
    }
    private void applyDisplayMode(boolean reload) {
        WebSettings s = webView.getSettings();
        boolean desktop = isDesktop();
        s.setUserAgentString(desktop ? DESKTOP_AGENT : originalUserAgent);
        s.setUseWideViewPort(true);
        s.setLoadWithOverviewMode(desktop);
        s.setSupportZoom(true);
        s.setBuiltInZoomControls(true);
        s.setDisplayZoomControls(false);
        s.setTextZoom(100);
        webView.setInitialScale(0);
        if (reload && webView.getUrl() != null) webView.reload();
    }
    private void showDisplayMenu() {
        PopupMenu p = new PopupMenu(this, menuButton);
        p.getMenu().add(1,1,1,"Automatic view");
        p.getMenu().add(1,2,2,"Mobile site");
        p.getMenu().add(1,3,3,"Desktop site");
        p.getMenu().setGroupCheckable(1,true,true);
        p.getMenu().findItem("desktop".equals(displayMode)?3:"mobile".equals(displayMode)?2:1).setChecked(true);
        p.getMenu().add(2,4,4,"Refresh page");
        p.getMenu().add(2,5,5,"Home");
        p.getMenu().add(2,6,6,"Saved accounts");
        p.getMenu().add(2,7,7,"Remove saved account");
        p.getMenu().add(2,8,8,"Open last download");
        p.getMenu().add(2,9,9,"Downloads folder");
        p.getMenu().add(2,10,10,"Check for updates");
        p.setOnMenuItemClickListener(item -> {
            int id = item.getItemId();
            if (id == 10) checkAppUpdate(true);
            else if (id == 8) openLastSavedFile();
            else if (id == 9) showDownloadsFolder();
            else if (id == 6) accountDialog();
            else if (id == 7) removeAccounts();
            else if (id == 4) refreshCurrentPage();
            else if (id == 5) webView.loadUrl(APP_URL);
            else if (id >= 1 && id <= 3) {
                String mode = id == 1 ? "auto" : id == 2 ? "mobile" : "desktop";
                if (!mode.equals(displayMode)) { displayMode = mode; applyDisplayMode(true); }
            } else return false;
            return true;
        });
        p.show();
    }
    @Override public void onConfigurationChanged(Configuration config) {
        super.onConfigurationChanged(config);
        if ("auto".equals(displayMode)) applyDisplayMode(true);
    }
    @Override protected void onSaveInstanceState(Bundle state) {
        webView.saveState(state);
        state.putString("display_mode", displayMode);
        long[] ids=new long[pendingDownloads.size()];boolean[] prints=new boolean[ids.length];String[] names=new String[ids.length];int i=0;
        for(java.util.Map.Entry<Long,Boolean> e:pendingDownloads.entrySet()){ids[i]=e.getKey();prints[i]=e.getValue();names[i]=downloadNames.get(e.getKey());i++;}
        state.putLongArray("download_ids",ids);state.putBooleanArray("download_prints",prints);state.putStringArray("download_names",names);
        super.onSaveInstanceState(state);
    }
    @Override protected void onActivityResult(int requestCode, int resultCode, Intent data) {
        super.onActivityResult(requestCode,resultCode,data);
        if (requestCode == UPDATE_INSTALL_REQUEST) lastInstallOfferAt=android.os.SystemClock.elapsedRealtime();
        if (requestCode == FILE_REQUEST && fileCallback != null) {
            fileCallback.onReceiveValue(WebChromeClient.FileChooserParams.parseResult(resultCode,data));
            fileCallback = null;
        }
    }
    @Override public void onBackPressed() {
        if (webView.canGoBack()) webView.goBack(); else super.onBackPressed();
    }
}
