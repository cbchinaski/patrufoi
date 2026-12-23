# Microsoft Store package

The Store build is separate from the installer. Microsoft signs it after certification, so it needs no certificate of ours.

1. In Partner Center, open the product and copy the three values from **Product identity**.
2. Check the version in `package.json`. It must start with 1 or higher and grow with every submission.
3. Build:

```powershell
$env:PATRUFOI_STORE_IDENTITY = '<Package/Identity/Name>'
$env:PATRUFOI_STORE_PUBLISHER = '<Package/Identity/Publisher, starting with CN=>'
$env:PATRUFOI_STORE_PUBLISHER_NAME = '<Package/Properties/PublisherDisplayName>'
npm run dist:store
```

The `.appx` files for x64 and ia32 are written to `release/store`. They are unsigned and are meant only for upload.
