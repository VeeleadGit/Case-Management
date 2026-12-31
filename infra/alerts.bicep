// Optional failure alert: an email when ReadMail, ManageMailbox, RenewSubscriptions, AssignCases, AutoMerge or
// DraftReply logs an exception or a failed run.

targetScope = 'resourceGroup'

param location string = resourceGroup().location
param appInsightsName string
param namePrefix string
@description('Email address that receives failure alerts.')
param alertEmail string

resource appInsights 'Microsoft.Insights/components@2020-02-02' existing = {
  name: appInsightsName
}

resource actionGroup 'Microsoft.Insights/actionGroups@2023-01-01' = {
  name: 'ag-${namePrefix}'
  location: 'Global'
  properties: {
    groupShortName: 'CaseMailAlrt'
    enabled: true
    emailReceivers: [
      {
        name: 'PrimaryAlertEmail'
        emailAddress: alertEmail
        useCommonAlertSchema: true
      }
    ]
  }
}

resource functionFailureAlert 'Microsoft.Insights/scheduledQueryRules@2023-03-15-preview' = {
  name: 'alert-${namePrefix}-function-failures'
  location: location
  properties: {
    displayName: 'Case Mail Automation - Function Execution Failures'
    description: 'Fires when a function logs an exception or a failed invocation in Application Insights.'
    enabled: true
    severity: 2
    evaluationFrequency: 'PT5M'
    windowSize: 'PT5M'
    scopes: [
      appInsights.id
    ]
    criteria: {
      allOf: [
        {
          query: '''
            union exceptions, (requests | where success == false and toint(resultCode) >= 500)
            | where operation_Name in ("ReadMail", "ManageMailbox", "RenewSubscriptions", "AssignCases", "AutoMerge", "DraftReply", "RegenerateDraft", "MailboxAccess")
          '''
          timeAggregation: 'Count'
          operator: 'GreaterThan'
          threshold: 0
          failingPeriods: {
            numberOfEvaluationPeriods: 1
            minFailingPeriodsToAlert: 1
          }
        }
      ]
    }
    actions: {
      actionGroups: [
        actionGroup.id
      ]
    }
  }
}
