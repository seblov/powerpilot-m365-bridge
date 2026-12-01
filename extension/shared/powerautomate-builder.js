import { createZipBytes, uint8ArrayToBase64 } from './mini-zip.js';

/**
 * Baseline Microsoft 365 Standard Power Automate Connector Metadata.
 * All connectors listed here are included in standard baseline M365 subscriptions (no Premium license).
 */
export const STANDARD_FLOW_CONNECTORS = Object.freeze({
  shared_sharepointonline: {
    id: '/providers/Microsoft.PowerApps/apis/shared_sharepointonline',
    displayName: 'SharePoint',
    iconUri: 'https://connectoricons-prod.azureedge.net/releases/v1.0.1695/1.0.1695.3770/sharepointonline/icon.png'
  },
  shared_office365: {
    id: '/providers/Microsoft.PowerApps/apis/shared_office365',
    displayName: 'Office 365 Outlook',
    iconUri: 'https://connectoricons-prod.azureedge.net/releases/v1.0.1695/1.0.1695.3770/office365/icon.png'
  },
  shared_office365users: {
    id: '/providers/Microsoft.PowerApps/apis/shared_office365users',
    displayName: 'Office 365 Users',
    iconUri: 'https://connectoricons-prod.azureedge.net/releases/v1.0.1695/1.0.1695.3770/office365users/icon.png'
  },
  shared_teams: {
    id: '/providers/Microsoft.PowerApps/apis/shared_teams',
    displayName: 'Microsoft Teams',
    iconUri: 'https://connectoricons-prod.azureedge.net/releases/v1.0.1695/1.0.1695.3770/teams/icon.png'
  },
  shared_approvals: {
    id: '/providers/Microsoft.PowerApps/apis/shared_approvals',
    displayName: 'Approvals',
    iconUri: 'https://connectoricons-prod.azureedge.net/releases/v1.0.1695/1.0.1695.3770/approvals/icon.png'
  },
  shared_planner: {
    id: '/providers/Microsoft.PowerApps/apis/shared_planner',
    displayName: 'Planner',
    iconUri: 'https://connectoricons-prod.azureedge.net/releases/v1.0.1695/1.0.1695.3770/planner/icon.png'
  }
});

function makeUuid() {
  if (typeof crypto !== 'undefined' && typeof crypto.randomUUID === 'function') {
    return crypto.randomUUID();
  }
  return 'xxxxxxxx-xxxx-4xxx-yxxx-xxxxxxxxxxxx'.replace(/[xy]/g, (c) => {
    const r = (Math.random() * 16) | 0;
    const v = c === 'x' ? r : (r & 0x3) | 0x8;
    return v.toString(16);
  });
}

export function sanitizeActionKey(name, fallback = 'Action') {
  const cleaned = String(name || fallback)
    .trim()
    .replace(/[^A-Za-z0-9_ -]/g, '')
    .replace(/\s+/g, '_');
  return cleaned || fallback;
}

function buildTrigger(triggerSpec = {}, connectorsUsed, siteUrlOverride) {
  const kind = String(triggerSpec.type || 'powerapps_v2').toLowerCase().trim();
  const siteUrl = siteUrlOverride || triggerSpec.siteUrl || '{{SITE_URL}}';
  const listName = triggerSpec.listName || 'MyList';

  switch (kind) {
    case 'powerapps_v2':
    case 'powerapps': {
      const properties = {};
      const required = [];
      const inputs = Array.isArray(triggerSpec.inputs) ? triggerSpec.inputs : [];
      inputs.forEach((inp, idx) => {
        const name = inp.name || `input_${idx + 1}`;
        const rawType = String(inp.type || 'text').toLowerCase();
        const key = rawType === 'number' ? `number${idx || ''}` : rawType === 'boolean' ? `boolean${idx || ''}` : `text${idx || ''}`;
        const schemaType = rawType === 'number' ? 'number' : rawType === 'boolean' ? 'boolean' : 'string';
        properties[key] = {
          title: name,
          type: schemaType,
          'x-ms-dynamically-added': true,
          'x-ms-content-hint': rawType === 'email' ? 'EMAIL' : rawType === 'date' ? 'DATE' : rawType.toUpperCase()
        };
        if (inp.required !== false) required.push(key);
      });

      return {
        name: 'manual',
        definition: {
          type: 'Request',
          kind: 'PowerAppV2',
          inputs: {
            schema: {
              type: 'object',
              properties,
              required
            }
          }
        }
      };
    }

    case 'sharepoint_item_created': {
      connectorsUsed.add('shared_sharepointonline');
      return {
        name: 'When_an_item_is_created',
        definition: {
          type: 'OpenApiConnection',
          recurrence: {
            frequency: 'Minute',
            interval: Number(triggerSpec.intervalMinutes) || 1
          },
          splitOn: '@triggerOutputs()?[\'body/value\']',
          inputs: {
            host: {
              connectionName: 'shared_sharepointonline',
              operationId: 'GetOnNewItems',
              apiId: '/providers/Microsoft.PowerApps/apis/shared_sharepointonline'
            },
            parameters: {
              dataset: siteUrl,
              table: listName
            },
            authentication: '@parameters(\'$authentication\')'
          }
        }
      };
    }

    case 'sharepoint_item_created_or_modified': {
      connectorsUsed.add('shared_sharepointonline');
      return {
        name: 'When_an_item_is_created_or_modified',
        definition: {
          type: 'OpenApiConnection',
          recurrence: {
            frequency: 'Minute',
            interval: Number(triggerSpec.intervalMinutes) || 1
          },
          splitOn: '@triggerOutputs()?[\'body/value\']',
          inputs: {
            host: {
              connectionName: 'shared_sharepointonline',
              operationId: 'GetOnUpdatedItems',
              apiId: '/providers/Microsoft.PowerApps/apis/shared_sharepointonline'
            },
            parameters: {
              dataset: siteUrl,
              table: listName
            },
            authentication: '@parameters(\'$authentication\')'
          }
        }
      };
    }

    case 'recurrence':
    case 'schedule': {
      return {
        name: 'Recurrence',
        definition: {
          type: 'Recurrence',
          recurrence: {
            frequency: triggerSpec.frequency || 'Day',
            interval: Number(triggerSpec.interval) || 1,
            ...(triggerSpec.timeZone ? { timeZone: triggerSpec.timeZone } : {}),
            ...(triggerSpec.schedule ? { schedule: triggerSpec.schedule } : {})
          }
        }
      };
    }

    case 'manual':
    default: {
      return {
        name: 'manual',
        definition: {
          type: 'Request',
          kind: 'Button',
          inputs: {
            schema: {
              type: 'object',
              properties: {},
              required: []
            }
          }
        }
      };
    }
  }
}

function buildActionList(rawActions = [], connectorsUsed, siteUrlOverride) {
  const actionsMap = {};
  let prevKey = null;

  for (let i = 0; i < rawActions.length; i++) {
    const act = rawActions[i];
    if (!act || typeof act !== 'object') continue;

    const type = String(act.type || 'compose').toLowerCase().trim();
    const baseKey = sanitizeActionKey(act.name || act.title || `${type}_${i + 1}`, `Step_${i + 1}`);
    const key = actionsMap[baseKey] ? `${baseKey}_${i + 1}` : baseKey;
    const runAfter = prevKey ? { [prevKey]: ['Succeeded'] } : {};
    const siteUrl = siteUrlOverride || act.siteUrl || '{{SITE_URL}}';

    let built = null;

    switch (type) {
      case 'outlook_send_email':
      case 'send_email': {
        connectorsUsed.add('shared_office365');
        built = {
          runAfter,
          type: 'OpenApiConnection',
          inputs: {
            host: {
              connectionName: 'shared_office365',
              operationId: 'SendEmailV2',
              apiId: '/providers/Microsoft.PowerApps/apis/shared_office365'
            },
            parameters: {
              'emailMessage/To': act.to || '',
              'emailMessage/Subject': act.subject || 'Notification',
              'emailMessage/Body': act.body || '',
              ...(act.cc ? { 'emailMessage/Cc': act.cc } : {}),
              ...(act.importance ? { 'emailMessage/Importance': act.importance } : {})
            },
            authentication: '@parameters(\'$authentication\')'
          }
        };
        break;
      }

      case 'teams_post_message':
      case 'post_teams_message': {
        connectorsUsed.add('shared_teams');
        built = {
          runAfter,
          type: 'OpenApiConnection',
          inputs: {
            host: {
              connectionName: 'shared_teams',
              operationId: 'PostMessageToConversation',
              apiId: '/providers/Microsoft.PowerApps/apis/shared_teams'
            },
            parameters: {
              poster: act.poster || 'Flow bot',
              location: act.location || 'Channel',
              'body/recipient/groupId': act.teamId || '',
              'body/recipient/channelId': act.channelId || '',
              'body/messageBody': act.message || act.body || ''
            },
            authentication: '@parameters(\'$authentication\')'
          }
        };
        break;
      }

      case 'sharepoint_create_item': {
        connectorsUsed.add('shared_sharepointonline');
        built = {
          runAfter,
          type: 'OpenApiConnection',
          inputs: {
            host: {
              connectionName: 'shared_sharepointonline',
              operationId: 'PostItem',
              apiId: '/providers/Microsoft.PowerApps/apis/shared_sharepointonline'
            },
            parameters: {
              dataset: siteUrl,
              table: act.listName || 'MyList',
              item: act.item || act.fields || {}
            },
            authentication: '@parameters(\'$authentication\')'
          }
        };
        break;
      }

      case 'sharepoint_update_item': {
        connectorsUsed.add('shared_sharepointonline');
        built = {
          runAfter,
          type: 'OpenApiConnection',
          inputs: {
            host: {
              connectionName: 'shared_sharepointonline',
              operationId: 'PatchItem',
              apiId: '/providers/Microsoft.PowerApps/apis/shared_sharepointonline'
            },
            parameters: {
              dataset: siteUrl,
              table: act.listName || 'MyList',
              id: act.itemId || '@triggerOutputs()?[\'body/ID\']',
              item: act.item || act.fields || {}
            },
            authentication: '@parameters(\'$authentication\')'
          }
        };
        break;
      }

      case 'sharepoint_get_items': {
        connectorsUsed.add('shared_sharepointonline');
        built = {
          runAfter,
          type: 'OpenApiConnection',
          inputs: {
            host: {
              connectionName: 'shared_sharepointonline',
              operationId: 'GetItems',
              apiId: '/providers/Microsoft.PowerApps/apis/shared_sharepointonline'
            },
            parameters: {
              dataset: siteUrl,
              table: act.listName || 'MyList',
              ...(act.filterQuery ? { $filter: act.filterQuery } : {}),
              ...(act.orderBy ? { $orderby: act.orderBy } : {}),
              ...(act.top ? { $top: Number(act.top) } : {})
            },
            authentication: '@parameters(\'$authentication\')'
          }
        };
        break;
      }

      case 'office365_get_profile': {
        connectorsUsed.add('shared_office365users');
        built = {
          runAfter,
          type: 'OpenApiConnection',
          inputs: {
            host: {
              connectionName: 'shared_office365users',
              operationId: 'UserProfile_V2',
              apiId: '/providers/Microsoft.PowerApps/apis/shared_office365users'
            },
            parameters: {
              id: act.userPrincipalName || act.email || ''
            },
            authentication: '@parameters(\'$authentication\')'
          }
        };
        break;
      }

      case 'office365_get_manager': {
        connectorsUsed.add('shared_office365users');
        built = {
          runAfter,
          type: 'OpenApiConnection',
          inputs: {
            host: {
              connectionName: 'shared_office365users',
              operationId: 'Manager_V2',
              apiId: '/providers/Microsoft.PowerApps/apis/shared_office365users'
            },
            parameters: {
              id: act.userPrincipalName || act.email || ''
            },
            authentication: '@parameters(\'$authentication\')'
          }
        };
        break;
      }

      case 'approval_start_and_wait': {
        connectorsUsed.add('shared_approvals');
        built = {
          runAfter,
          type: 'OpenApiConnectionWebhook',
          inputs: {
            host: {
              connectionName: 'shared_approvals',
              operationId: 'StartAndWaitForAnApproval',
              apiId: '/providers/Microsoft.PowerApps/apis/shared_approvals'
            },
            parameters: {
              approvalType: act.approvalType || 'Basic',
              'ApprovalCreationInput/title': act.approvalTitle || act.title || 'Approval Required',
              'ApprovalCreationInput/assignedTo': act.assignedTo || '',
              'ApprovalCreationInput/details': act.details || ''
            },
            authentication: '@parameters(\'$authentication\')'
          }
        };
        break;
      }

      case 'condition':
      case 'if': {
        const left = act.left ?? '';
        const op = String(act.operator || 'equals').toLowerCase();
        const right = act.right ?? '';
        const exprOp = ['equals', 'contains', 'greater', 'greaterorequals', 'less', 'lessorequals', 'startswith'].includes(op)
          ? op
          : 'equals';
        const expression = act.expression || {
          and: [
            {
              [exprOp]: [left, right]
            }
          ]
        };

        built = {
          runAfter,
          type: 'If',
          expression,
          actions: buildActionList(act.ifTrue || act.actions || [], connectorsUsed, siteUrlOverride),
          else: {
            actions: buildActionList(act.ifFalse || act.elseActions || [], connectorsUsed, siteUrlOverride)
          }
        };
        break;
      }

      case 'initialize_variable': {
        built = {
          runAfter,
          type: 'InitializeVariable',
          inputs: {
            variables: [
              {
                name: act.variableName || 'varResult',
                type: act.variableType || 'string',
                value: act.value ?? ''
              }
            ]
          }
        };
        break;
      }

      case 'set_variable': {
        built = {
          runAfter,
          type: 'SetVariable',
          inputs: {
            name: act.variableName || 'varResult',
            value: act.value ?? ''
          }
        };
        break;
      }

      case 'respond_to_powerapps': {
        const outputs = act.outputs && typeof act.outputs === 'object' ? act.outputs : { status: 'OK' };
        const schemaProps = {};
        for (const [k, v] of Object.entries(outputs)) {
          schemaProps[k] = {
            title: k,
            type: typeof v === 'number' ? 'number' : typeof v === 'boolean' ? 'boolean' : 'string',
            'x-ms-dynamically-added': true
          };
        }
        built = {
          runAfter,
          type: 'Response',
          kind: 'PowerApp',
          inputs: {
            statusCode: 200,
            body: outputs,
            schema: {
              type: 'object',
              properties: schemaProps
            }
          }
        };
        break;
      }

      case 'compose':
      default: {
        built = {
          runAfter,
          type: 'Compose',
          inputs: act.inputs ?? act.value ?? ''
        };
        break;
      }
    }

    if (built) {
      actionsMap[key] = built;
      prevKey = key;
    }
  }

  return actionsMap;
}

/**
 * Compile a PowerPilot `create_powerautomate_flow` specification into:
 * - Normalized metadata
 * - Complete Power Automate `definition.json`
 * - Ready-to-import Legacy Package `.zip` (Uint8Array + base64)
 */
export function buildPowerAutomatePackage(rawSpec = {}, { siteUrlOverride = '' } = {}) {
  const flowName = String(rawSpec.flowName || rawSpec.name || rawSpec.displayName || 'PowerPilot Flow').trim();
  const description = String(rawSpec.description || 'Generated by PowerPilot M365 Bridge (Baseline M365 Standard connectors).').trim();
  const flowUuid = makeUuid();
  const connectorsUsed = new Set();

  let workflowDefinition;
  if (rawSpec.definition && rawSpec.definition.triggers && rawSpec.definition.actions) {
    workflowDefinition = rawSpec.definition;
    // Detect standard connector references inside raw definition JSON
    const rawStr = JSON.stringify(workflowDefinition);
    for (const connKey of Object.keys(STANDARD_FLOW_CONNECTORS)) {
      if (rawStr.includes(connKey)) connectorsUsed.add(connKey);
    }
  } else {
    const trig = buildTrigger(rawSpec.trigger, connectorsUsed, siteUrlOverride);
    const actions = buildActionList(rawSpec.actions || [], connectorsUsed, siteUrlOverride);
    workflowDefinition = {
      $schema: 'https://schema.management.azure.com/providers/Microsoft.Logic/schemas/2016-06-01/workflowdefinition.json#',
      contentVersion: '1.0.0.0',
      parameters: {
        $connections: { defaultValue: {}, type: 'Object' },
        $authentication: { defaultValue: {}, type: 'SecureObject' }
      },
      triggers: {
        [trig.name]: trig.definition
      },
      actions,
      outputs: {}
    };
  }

  // Build connectionReferences, apisMap.json, connectionsMap.json, and root manifest.json
  const connectionReferences = {};
  const apisMap = {};
  const connectionsMap = {};
  const resources = {};
  const flowDependencies = [];

  for (const connKey of connectorsUsed) {
    const meta = STANDARD_FLOW_CONNECTORS[connKey] || {
      id: `/providers/Microsoft.PowerApps/apis/${connKey}`,
      displayName: connKey,
      iconUri: ''
    };
    const apiUuid = makeUuid();
    const connUuid = makeUuid();

    apisMap[connKey] = apiUuid;
    connectionsMap[connKey] = connUuid;
    flowDependencies.push(apiUuid, connUuid);

    connectionReferences[connKey] = {
      connectionName: '',
      source: 'Embedded',
      id: meta.id,
      tier: 'NotSpecified'
    };

    resources[apiUuid] = {
      id: meta.id,
      name: connKey,
      type: 'Microsoft.PowerApps/apis',
      suggestedCreationType: 'Existing',
      details: {
        displayName: meta.displayName,
        iconUri: meta.iconUri
      },
      configurableBy: 'System',
      hierarchy: 'Child',
      dependsOn: []
    };

    resources[connUuid] = {
      type: 'Microsoft.PowerApps/apis/connections',
      suggestedCreationType: 'Existing',
      creationType: 'Existing',
      details: {
        displayName: `${meta.displayName} (Select during import)`,
        iconUri: meta.iconUri
      },
      configurableBy: 'User',
      hierarchy: 'Child',
      dependsOn: [apiUuid]
    };
  }

  resources[flowUuid] = {
    type: 'Microsoft.Flow/flows',
    suggestedCreationType: 'New',
    creationType: 'Existing, New, Update',
    details: {
      displayName: flowName
    },
    configurableBy: 'User',
    hierarchy: 'Root',
    dependsOn: flowDependencies
  };

  const rootManifest = {
    schema: '1.0',
    details: {
      displayName: flowName,
      description,
      createdTime: new Date().toISOString(),
      packageTelemetryId: makeUuid(),
      creator: 'PowerPilot M365 Bridge',
      sourceEnvironment: ''
    },
    resources
  };

  const flowsManifest = {
    packageSchemaVersion: '1.0',
    flowAssets: {
      assetPaths: [flowUuid]
    }
  };

  const flowDefinitionFile = {
    name: flowUuid,
    id: `/providers/Microsoft.Flow/flows/${flowUuid}`,
    type: 'Microsoft.Flow/flows',
    properties: {
      apiId: '/providers/Microsoft.PowerApps/apis/shared_logicflows',
      displayName: flowName,
      definition: workflowDefinition,
      connectionReferences,
      flowFailureAlertSubscribed: false
    }
  };

  const files = [
    { path: 'manifest.json', content: JSON.stringify(rootManifest, null, 2) },
    { path: 'Microsoft.Flow/flows/manifest.json', content: JSON.stringify(flowsManifest, null, 2) },
    { path: `Microsoft.Flow/flows/${flowUuid}/definition.json`, content: JSON.stringify(flowDefinitionFile, null, 2) },
    { path: `Microsoft.Flow/flows/${flowUuid}/apisMap.json`, content: JSON.stringify(apisMap, null, 2) },
    { path: `Microsoft.Flow/flows/${flowUuid}/connectionsMap.json`, content: JSON.stringify(connectionsMap, null, 2) }
  ];

  const zipBytes = createZipBytes(files);
  const safeFileName = `${flowName.replace(/[^A-Za-z0-9_-]+/g, '_') || 'PowerPilot_Flow'}.zip`;

  return {
    flowName,
    description,
    flowUuid,
    fileName: safeFileName,
    connectors: Array.from(connectorsUsed),
    definitionFile: flowDefinitionFile,
    rootManifest,
    files,
    zipBytes,
    zipBase64: uint8ArrayToBase64(zipBytes)
  };
}
