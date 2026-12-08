#!/usr/bin/env bash
set -euo pipefail

# Azure App Service + ACR Deployment Script for Enterprise Analytics Portal
RESOURCE_GROUP="${AZURE_RESOURCE_GROUP:-rg-enterprise-analytics}"
LOCATION="${AZURE_LOCATION:-centralindia}"
ACR_NAME="${AZURE_ACR_NAME:-acrenterpriseanalytics}"
PLAN_NAME="${AZURE_PLAN_NAME:-plan-analytics-p2v3}"
WEBAPP_NAME="${AZURE_WEBAPP_NAME:-enterprise-analytics-portal}"
IMAGE_TAG="${IMAGE_TAG:-$(date +%Y%m%d%H%M%S)}"

echo "Ensuring Azure Resource Group: $RESOURCE_GROUP"
az group create --name "$RESOURCE_GROUP" --location "$LOCATION" --output none

echo "Ensuring Azure Container Registry: $ACR_NAME"
az acr create --resource-group "$RESOURCE_GROUP" --name "$ACR_NAME" --sku Premium --admin-enabled true --output none

echo "Building and pushing container image..."
az acr build --registry "$ACR_NAME" --image "analytics-portal:${IMAGE_TAG}" .

echo "Provisioning App Service Plan ($PLAN_NAME)..."
az appservice plan create \
  --name "$PLAN_NAME" \
  --resource-group "$RESOURCE_GROUP" \
  --is-linux \
  --sku P2V3 \
  --output none

echo "Deploying Web App ($WEBAPP_NAME)..."
az webapp create \
  --resource-group "$RESOURCE_GROUP" \
  --plan "$PLAN_NAME" \
  --name "$WEBAPP_NAME" \
  --deployment-container-image-name "${ACR_NAME}.azurecr.io/analytics-portal:${IMAGE_TAG}" \
  --output none || true

az webapp config container set \
  --name "$WEBAPP_NAME" \
  --resource-group "$RESOURCE_GROUP" \
  --container-image-name "${ACR_NAME}.azurecr.io/analytics-portal:${IMAGE_TAG}" \
  --output none

az webapp config appsettings set \
  --resource-group "$RESOURCE_GROUP" \
  --name "$WEBAPP_NAME" \
  --settings \
    WEBSITES_PORT=3000 \
    NODE_ENV=production \
    AZURE_TENANT_ID="${AZURE_TENANT_ID:-}" \
    AZURE_CLIENT_ID="${AZURE_CLIENT_ID:-}" \
    AZURE_CLIENT_SECRET="${AZURE_CLIENT_SECRET:-}" \
    POWERBI_WORKSPACE_ID="${POWERBI_WORKSPACE_ID:-}" \
  --output none

echo "Deployment complete: https://${WEBAPP_NAME}.azurewebsites.net"
