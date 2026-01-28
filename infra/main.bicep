// Azure Function App deployment for Teams Transcript Bot
// Deploys to Azure Functions with Flex Consumption plan (FC1)

@description('Location for all resources')
param location string = resourceGroup().location

@description('Name of the Function App')
param functionAppName string = 'transcriptbot-${uniqueString(resourceGroup().id)}'

@description('Name of the storage account')
param storageAccountName string = 'stbot${uniqueString(resourceGroup().id)}'

@description('Name of the App Insights')
param appInsightsName string = 'ai-${functionAppName}'

@description('Microsoft App ID for bot')
@secure()
param microsoftAppId string

@description('Microsoft App Password for bot')
@secure()
param microsoftAppPassword string

@description('Microsoft Tenant ID')
@secure()
param microsoftTenantId string

@description('Azure OpenAI Endpoint')
param azureOpenAiEndpoint string

@description('Azure OpenAI API Key')
@secure()
param azureOpenAiApiKey string

@description('Azure OpenAI Deployment name')
param azureOpenAiDeployment string = 'gpt-4'

@description('Salesforce Client ID')
@secure()
param salesforceClientId string

@description('Salesforce Client Secret')
@secure()
param salesforceClientSecret string

@description('Salesforce Domain')
param salesforceDomain string = 'login'

@description('Salesforce Username')
param salesforceUsername string

@description('Salesforce Password')
@secure()
param salesforcePassword string

@description('Webhook Client State Secret')
@secure()
param clientStateSecret string = newGuid()

// Storage Account
resource storageAccount 'Microsoft.Storage/storageAccounts@2023-01-01' = {
  name: storageAccountName
  location: location
  sku: {
    name: 'Standard_LRS'
  }
  kind: 'StorageV2'
  properties: {
    supportsHttpsTrafficOnly: true
    minimumTlsVersion: 'TLS1_2'
  }
}

// Application Insights
resource appInsights 'Microsoft.Insights/components@2020-02-02' = {
  name: appInsightsName
  location: location
  kind: 'web'
  properties: {
    Application_Type: 'web'
    Request_Source: 'rest'
  }
}

// Function App (Flex Consumption)
resource functionApp 'Microsoft.Web/sites@2023-01-01' = {
  name: functionAppName
  location: location
  kind: 'functionapp,linux'
  properties: {
    reserved: true
    siteConfig: {
      linuxFxVersion: 'PYTHON|3.11'
      appSettings: [
        {
          name: 'AzureWebJobsStorage'
          value: 'DefaultEndpointsProtocol=https;AccountName=${storageAccount.name};EndpointSuffix=${environment().suffixes.storage};AccountKey=${storageAccount.listKeys().keys[0].value}'
        }
        {
          name: 'FUNCTIONS_WORKER_RUNTIME'
          value: 'python'
        }
        {
          name: 'FUNCTIONS_EXTENSION_VERSION'
          value: '~4'
        }
        {
          name: 'APPLICATIONINSIGHTS_CONNECTION_STRING'
          value: appInsights.properties.ConnectionString
        }
        {
          name: 'MICROSOFT_APP_ID'
          value: microsoftAppId
        }
        {
          name: 'MICROSOFT_APP_PASSWORD'
          value: microsoftAppPassword
        }
        {
          name: 'MICROSOFT_TENANT_ID'
          value: microsoftTenantId
        }
        {
          name: 'AZURE_OPENAI_ENDPOINT'
          value: azureOpenAiEndpoint
        }
        {
          name: 'AZURE_OPENAI_API_KEY'
          value: azureOpenAiApiKey
        }
        {
          name: 'AZURE_OPENAI_DEPLOYMENT'
          value: azureOpenAiDeployment
        }
        {
          name: 'SALESFORCE_CLIENT_ID'
          value: salesforceClientId
        }
        {
          name: 'SALESFORCE_CLIENT_SECRET'
          value: salesforceClientSecret
        }
        {
          name: 'SALESFORCE_DOMAIN'
          value: salesforceDomain
        }
        {
          name: 'SALESFORCE_USERNAME'
          value: salesforceUsername
        }
        {
          name: 'SALESFORCE_PASSWORD'
          value: salesforcePassword
        }
        {
          name: 'WEBHOOK_URL'
          value: 'https://${functionAppName}.azurewebsites.net'
        }
        {
          name: 'CLIENT_STATE_SECRET'
          value: clientStateSecret
        }
      ]
    }
  }
}

output functionAppName string = functionApp.name
output functionAppUrl string = 'https://${functionApp.properties.defaultHostName}'
output storageAccountName string = storageAccount.name
output appInsightsName string = appInsights.name
