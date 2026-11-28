# CANAAN PRIMARY SCHOOL NDAGGA AMIS

## Web deployment
Create a separate GitHub repository and Render Docker service using render.yaml. Attach a separate persistent disk at /var/data and set a strong ADMIN_PASSWORD and stable SECRET_KEY. The supplied database is an empty school seed, without imported accounts or learner records. The first start creates admin. Never mount the original school's live disk for a separate school. Use the actual Render HTTPS URL after deployment. Existing class names and grading logic are unchanged; verify these and the P.7 centre code with the school. The uploaded badge itself says CANAAN JUNIOR SCHOOL; it is retained exactly as supplied.

## Android build
Create GitHub repository variables CANAAN_PORTAL_URL (your actual HTTPS web portal), CANAAN_BACKEND_URL (your actual Render HTTPS origin), CANAAN_UPDATE_URL (your actual Netlify update origin). Use origins without trailing slashes. For direct Render access, portal and backend may be identical. Configure separate signing secrets CANAAN_KEYSTORE_BASE64, CANAAN_STORE_PASSWORD, CANAAN_KEY_ALIAS, CANAAN_KEY_PASSWORD. Run Actions > Build CANAAN_PRIMARY_NDAGGA_AMIS APK > Run workflow. Download the artifact. The package com.canaan.primary.ndagga.amis installs separately from CIS-AMIS. Keep the same Canaan signing key for future releases. The source has not been built here; the Android SDK and Gradle are required.

## Android updates
After building a signed APK, run `python publish_update.py APK VERSION_CODE VERSION_NAME https://YOUR-ACTUAL-RENDER-HOST --aapt PATH_TO_AAPT --apksigner PATH_TO_APKSIGNER` from the repository root. Use the actual values from the built APK. This produces the Netlify deploy zip with the verified APK and update manifest. Deploy only to your separate Canaan Netlify site. Until that site is published, automatic update checks may fail; the web portal remains independent. No old APK is bundled.

## Desktop
Set ADMIN_PASSWORD before first start. Set CANAAN_PLE_CENTRE to the actual centre number if needed. The web app uses the configured DATA_DIR or DATABASE_PATH; the desktop app uses its local DATA directory. Do not share the old school's database unless you are authorized and intend to migrate it.
