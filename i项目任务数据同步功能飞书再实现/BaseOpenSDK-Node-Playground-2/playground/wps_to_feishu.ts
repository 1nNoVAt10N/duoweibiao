import { BaseClient } from '@lark-base-open/node-sdk'

interface AkLike {
  fields: Record<string, any>
}
const TABLEID = process.env['TABLE_ID']
export function replacePlaceholder(template: string, data: Record<string, any>): string {
  return template.replace(/\{(\w+)\}/g, (match, key) => {
    if (data[key] !== undefined) {
      return String(data[key])
    } else if (data[match] !== undefined) {
      return String(data[match])
    } else {
      return match
    }
  })
}

export async function getProjectProgressRecords(ak: AkLike) {
  const APP_TOKEN = process.env['APP_TOKEN']
  const PERSONAL_BASE_TOKEN = process.env['PERSONAL_BASE_TOKEN']
  const client = new BaseClient({
    appToken: APP_TOKEN,
    personalBaseToken: PERSONAL_BASE_TOKEN,
  })
  const apiParams = {
    server: ak.fields['接口地址'],
    tenant_id: ak.fields['租户ID'],
    tenant_code: ak.fields['租户CODE'],
    user_id: ak.fields['USER_ID']
  }

  let urlTemplate =
    '{server}/service/mom/dm/v2/api/tenants/{tenant_id}/tenant-reports/codes/PS991_2?user_id={user_id}&dashboard_id=645739872442867712'

  const url = replacePlaceholder(urlTemplate, apiParams)
  console.log('接口地址：' + url)

  const resp: any = await client.request({
    method: 'POST',
    url,
    params: {},
    data: { filter: [], linkage_filters: [], drill: [] },
    headers: {
      Accept: 'application/json',
      'Content-Type': 'application/json',
      'T-Code': ak.fields['租户CODE'],
      Authorization: 'Bearer ' + ak.fields['AK']
    },
    timeout: 2000,
  })

  const status = resp?.status ?? resp?.statusCode
  const statusText = resp?.statusText
  const payload = resp?.data ?? resp?.body
  const jsonResp = typeof payload === 'string' ? (() => { try { return JSON.parse(payload) } catch { return {} } })() : payload

  console.log(status)
  console.log(statusText)

  if (status === undefined || status === 200) {
    return jsonResp?.data?.tableRow
  }
  throw new Error('fetch err! status is ' + status)
}


