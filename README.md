# Server Inventory Dashboard

A static, client-side dashboard for consolidating and exploring server
inventory data from Excel spreadsheets. Everything runs in the browser —
no backend, no build step, no data ever leaves the user's machine.

![Inventory dashboard](https://img.shields.io/badge/status-static%20site-blue) ![No backend](https://img.shields.io/badge/backend-none-green)

## Features

- **Excel upload** — drag & drop or browse `.xlsx` / `.xls` files (parsed in-browser via [SheetJS](https://sheetjs.com/))
- **Flexible header mapping** — auto-maps varied column names (`hostname`/`host`/`servername`, `instanceid`/`ec2instanceid`, etc.) to a unified schema
- **Search** — live filtering on hostname, instance ID, IP, and application, with a suggestions dropdown
- **Filters** — environment, state, and OS, populated dynamically from the loaded data
- **Sortable, paginated table** — click any column to sort; 10 rows per page
- **Stats** — total, running, stopped, and patched server counts
- **Details drawer** — click a row for a full breakdown, including every original spreadsheet column
- **Export** — download the current filtered view as `.xlsx`
- **Dark / light theme** — toggle persisted in `localStorage`
- **Responsive** — adapts from desktop to mobile

## Project structure

```
.
├── index.html    # markup + layout
├── styles.css    # styling, theming, responsive rules
├── app.js        # all application logic
└── README.md
```

External libraries (SheetJS, Inter font, Font Awesome) load over HTTPS from
CDNs, so an internet connection is required at runtime.

## Run locally

No build needed. Serve the folder with any static server:

```bash
# Python
python3 -m http.server 8080

# or Node
npx serve .
```

Then open <http://localhost:8080>. (Opening `index.html` directly via
`file://` also works, but a local server avoids browser quirks.)

## Deploy: S3 + CloudFront (HTTPS)

This setup keeps the S3 bucket **private** and serves it over HTTPS through
CloudFront using Origin Access Control (OAC) — the recommended pattern.

> Prerequisites: an AWS account, the AWS CLI configured (`aws configure`),
> and permission to manage S3 and CloudFront. Replace `your-bucket-name`
> and the region as needed.

### 1. Create the bucket and upload

```bash
BUCKET=your-bucket-name
REGION=us-east-1

aws s3 mb "s3://$BUCKET" --region "$REGION"

# Upload the site files
aws s3 sync . "s3://$BUCKET" \
  --exclude ".*" --exclude "README.md"
```

Leave Block Public Access **enabled** — CloudFront reaches the bucket
privately via OAC, so the bucket never needs to be public.

### 2. Create a CloudFront distribution

In the AWS Console → **CloudFront → Create distribution**:

1. **Origin domain**: select your S3 bucket (the REST endpoint,
   `your-bucket-name.s3.amazonaws.com`, *not* the website endpoint).
2. **Origin access**: choose **Origin access control settings (recommended)**,
   then **Create control setting** (defaults are fine).
3. **Default root object**: `index.html`.
4. **Viewer protocol policy**: **Redirect HTTP to HTTPS**.
5. Create the distribution.

CloudFront will show a banner with a **bucket policy to copy** — apply it so
the distribution can read the bucket:

```bash
DIST_ARN=arn:aws:cloudfront::<ACCOUNT_ID>:distribution/<DISTRIBUTION_ID>

aws s3api put-bucket-policy --bucket "$BUCKET" --policy "$(cat <<EOF
{
  "Version": "2012-10-17",
  "Statement": [{
    "Sid": "AllowCloudFrontServicePrincipal",
    "Effect": "Allow",
    "Principal": { "Service": "cloudfront.amazonaws.com" },
    "Action": "s3:GetObject",
    "Resource": "arn:aws:s3:::$BUCKET/*",
    "Condition": { "StringEquals": { "AWS:SourceArn": "$DIST_ARN" } }
  }]
}
EOF
)"
```

### 3. Single-page error handling (optional)

Under the distribution's **Error pages**, map `403` and `404` responses to
`/index.html` with a `200` status so deep links resolve to the app.

### 4. Visit the site

Use the distribution domain, e.g. `https://d1234abcd.cloudfront.net`.
Add a custom domain via **Alternate domain names (CNAMEs)** plus an
ACM certificate (in `us-east-1`) if desired.

### Updating the site

```bash
aws s3 sync . "s3://$BUCKET" --exclude ".*" --exclude "README.md"

# Invalidate the CloudFront cache so changes appear immediately
aws cloudfront create-invalidation \
  --distribution-id <DISTRIBUTION_ID> --paths "/*"
```

## Deploy: S3 static website only (HTTP, simpler)

If you don't need HTTPS or a CDN:

```bash
BUCKET=your-bucket-name
REGION=us-east-1

aws s3 mb "s3://$BUCKET" --region "$REGION"
aws s3 website "s3://$BUCKET" --index-document index.html --error-document index.html
aws s3 sync . "s3://$BUCKET" --exclude ".*" --exclude "README.md"

# Make objects publicly readable
aws s3api put-public-access-block --bucket "$BUCKET" \
  --public-access-block-configuration \
  "BlockPublicAcls=false,IgnorePublicAcls=false,BlockPublicPolicy=false,RestrictPublicBuckets=false"

aws s3api put-bucket-policy --bucket "$BUCKET" --policy "{
  \"Version\":\"2012-10-17\",
  \"Statement\":[{\"Sid\":\"PublicRead\",\"Effect\":\"Allow\",\"Principal\":\"*\",
    \"Action\":\"s3:GetObject\",\"Resource\":\"arn:aws:s3:::$BUCKET/*\"}]
}"
```

Site URL: `http://your-bucket-name.s3-website-<REGION>.amazonaws.com`

## License

MIT
