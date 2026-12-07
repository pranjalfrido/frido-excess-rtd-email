# ── Excess RTD Email — Deploy to Google Cloud Run + Scheduler ─────────────────
# Run this once from the Excess_RTD_Report folder:
#   cd "Excess_RTD_Report"
#   .\deploy.ps1

$PROJECT_ID   = "frido-429506"
$REGION       = "asia-south1"          # Mumbai — closest to IST timezone
$IMAGE        = "gcr.io/$PROJECT_ID/excess-rtd-email"
$JOB_NAME     = "excess-rtd-email-job"
$SA_EMAIL     = "for-quickcomm-automation@$PROJECT_ID.iam.gserviceaccount.com"

Write-Host "=== Step 1: Build & push Docker image ===" -ForegroundColor Cyan
gcloud builds submit --tag $IMAGE --project $PROJECT_ID

Write-Host "`n=== Step 2: Deploy Cloud Run Job ===" -ForegroundColor Cyan
gcloud run jobs deploy $JOB_NAME `
  --image $IMAGE `
  --region $REGION `
  --project $PROJECT_ID `
  --service-account $SA_EMAIL `
  --task-timeout 600 `
  --max-retries 1 `
  --memory 512Mi `
  --cpu 1 `
  --set-env-vars "CRON_SECRET=$env:CRON_SECRET,AZURE_CLIENT_ID=$env:AZURE_CLIENT_ID,AZURE_TENANT_ID=$env:AZURE_TENANT_ID,AZURE_CLIENT_SECRET=$env:AZURE_CLIENT_SECRET"

Write-Host "`n=== Step 3: Create Cloud Scheduler job (11:15 AM IST) ===" -ForegroundColor Cyan

# 11:15 AM IST = 05:45 UTC
gcloud scheduler jobs create http "excess-rtd-email-daily" `
  --location $REGION `
  --project $PROJECT_ID `
  --schedule "15 11 * * *" `
  --time-zone "Asia/Kolkata" `
  --uri "https://$REGION-run.googleapis.com/apis/run.googleapis.com/v1/namespaces/$PROJECT_ID/jobs/$JOB_NAME`:run" `
  --http-method POST `
  --oauth-service-account-email $SA_EMAIL `
  --message-body "" `
  --attempt-deadline 600s

Write-Host "`n=== Done! ===" -ForegroundColor Green
Write-Host "Daily job : 11:15 AM IST  (cron: 15 11 * * *  Asia/Kolkata)"
Write-Host "Cloud Run Job: $JOB_NAME in $REGION"
