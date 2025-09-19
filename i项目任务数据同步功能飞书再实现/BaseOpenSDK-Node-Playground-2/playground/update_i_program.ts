// const sheet1 = getSheetByName('项目管理数据上传队列表')

// console.log("获取待更新的数据")
// let updatingRecords = fetchDbtRecords(sheet1, {
//     "mode": "AND",
//     "criteria": [
//         {
//             "field": "上传状态",
//             "op": "Intersected",
//             "values": ['未上传','上传错误']
//         }
//     ]
// })

import { BaseClient } from '@lark-base-open/node-sdk'
import axios from 'axios'



function replacePlaceholder(template, data) {
    return template.replace(/\{(\w+)\}/g, (match, key) => {
        if (data[key] !== undefined) {
            return data[key]
        } else if (data[match] !== undefined) {
            return data[match]
        } else {
            return match
        }
    });
}


/**
 * 查询项目ID
 */
export async function queryProjectId(ak: any, apiParams: any): Promise<string> {
  const queryUrlTemplate =
    '{server}/service/mom/ps/v2/api/tenants/{tenant_id}/ld/nprj/projects/list'

  const url = replacePlaceholder(queryUrlTemplate, apiParams)
  console.log('项目查询接口地址：' + url)

  try {
    const resp = await axios.post(
      url,
      {
        q_text: apiParams['project_no'],
        project_type_list: [],
        project_areas: [],
        status_list: [],
        history_data_target: false,
        created_date: [],
        risk_ranks: [],
        project_label_ids: [],
        size: 10,
        page: 0,
        sort: [],
        sort_type: null,
      },
      {
        timeout: 20000,
        headers: {
          Accept: 'application/json',
          'Content-Type': 'application/json',
          'T-Code': ak.fields['租户CODE'],
          Authorization: 'Bearer ' + ak.fields['AK'],
        },
      }
    )

    console.log(resp.status) // 200
    console.log(resp.statusText) // OK

    const data = resp.data
    if (resp.status === 200 && data.content?.length === 1) {
      const project_id = data.content[0].id
      if (!project_id) {
        throw new Error('项目ID不能为空')
      }
      return project_id
    } else {
      throw new Error(
        'fetch err! status is ' +
          resp.status +
          ', response is ' +
          JSON.stringify(data)
      )
    }
  } catch (err: any) {
    throw new Error(err.response?.data?.message || err.message)
  }
}
export async function getProjectDetail(ak: any, apiParams: any): Promise<any> {
  const queryUrlTemplate =
    '{server}/service/mom/ps/v2/api/tenants/{tenant_id}/ld/nprj/projects/{project_id}/detail'
  const url = replacePlaceholder(queryUrlTemplate, apiParams)
  console.log('项目查询接口地址：' + url)

  try {
    const resp = await axios.get(url, {
      timeout: 20000,
      headers: {
        Accept: 'application/json',
        'Content-Type': 'application/json',
        'T-Code': ak.fields['租户CODE'],
        Authorization: 'Bearer ' + ak.fields['AK'],
      },
    })

    console.log(resp.status) // 200
    console.log(resp.statusText) // OK

    const data = resp.data
    if (resp.status === 200 && data) {
      if (data.id === undefined) {
        throw new Error('项目ID不能为空')
      }
      if (data.project_no === undefined) {
        throw new Error('项目NO不能为空')
      }
      return data
    } else {
      throw new Error(
        'fetch err! status is ' + resp.status + ', response is ' + JSON.stringify(data)
      )
    }
  } catch (err: any) {
    throw new Error(err.response?.data?.message || err.message)
  }
}
/**
 * 更新单条项目记录
 */
export async function updateProjectRecord(ak: any, record: any) {
  // 只更新风险等级
  let updateJson: any = {}
  const riskLevel = record.fields['风险等级']
  if (riskLevel === '高风险') updateJson['risk_rank'] = 'RED'
  else if (riskLevel === '中风险') updateJson['risk_rank'] = 'YELLOW'
  else if (riskLevel === '低风险') updateJson['risk_rank'] = 'GREEN'

  const apiParams: any = {
    server: ak.fields['接口地址'],
    tenant_id: ak.fields['租户ID'],
    tenant_code: ak.fields['租户CODE'],
    user_id: ak.fields['USER_ID'],
  }

  const project_no = record.fields['项目编号']
  if (!project_no) throw new Error('项目编号不能为空')

  apiParams['project_no'] = project_no
  apiParams['project_id'] = await queryProjectId(ak, apiParams)

  const projectDetail = await getProjectDetail(ak, apiParams)

  updateJson['project_no'] = project_no
  updateJson['project_name'] = projectDetail['project_name']
  updateJson['project_type'] = projectDetail['project_type']
  updateJson['pm_user_id'] = projectDetail['pm_user_id']
  updateJson['pm_org_id'] = projectDetail['pm_org_id']

  const updateUrlTemplate =
    '{server}/service/mom/ps/v2/api/tenants/{tenant_id}/ld/nprj/projects/{project_id}'
  const url = replacePlaceholder(updateUrlTemplate, apiParams)
  console.log('接口地址：' + url)

  try {
    const resp = await axios.put(url, updateJson, {
      timeout: 20000,
      headers: {
        'Accept': 'application/json',
        'Content-Type': 'application/json',
        'T-Code': ak.fields['租户CODE'],
        'Authorization': 'Bearer ' + ak.fields['AK'],
      },
    })

    if (resp.status === 200) {
      console.log('更新成功：' + record.fields['项目名称'])
      return { success: true }
    } else {
      throw new Error(
        'update err! status is ' + resp.status + ', response: ' + JSON.stringify(resp.data)
      )
    }
  } catch (err: any) {
    throw new Error(err.response?.data?.message || err.message)
  }
}

/**
 * 批量更新记录
 */
export async function updateRecordsBatch(ak: any, updatingRecords: any[]) {
  const updatedRecords: any[] = []

  // 先处理状态，不调用 updateProjectRecord
  for (const record of updatingRecords) {
    try {
      await updateProjectRecord(ak, record)
      record.fields['上传状态'] = '已上传'
      record.fields['上传错误信息'] = '成功'
    } catch (e: any) {
      record.fields['上传状态'] = '上传错误'
      record.fields['上传错误信息'] = e.message
      console.error(`更新失败：${record.fields['项目名称']} -> ${e.message}`)
    }
    updatedRecords.push(record)
  }

  // 批量写回表格（500 条为一批）
  const chunkSize = 500
  for (let i = 0; i < updatedRecords.length; i += chunkSize) {
    const chunk = updatedRecords.slice(i, i + chunkSize).map(rec => ({
      record_id: rec.record_id,
      fields: {
        '上传状态': rec.fields['上传状态'],
        '上传错误信息': rec.fields['上传错误信息'],
      }
    }))

    try {
      const resp = await client.base.appTableRecord.batchUpdate({
        path: { table_id: TABLEID },
        data: { records: chunk },
      })
      console.log(`batchUpdate 成功: ${chunk.length} 条`, resp)
    } catch (e: any) {
      console.error(`batchUpdate 失败: ${e.message}`)
    }
  }

  return updatedRecords
}


/**
 * 获取“上传状态”为未上传或上传错误的记录
 */
export async function getPendingUploadRecord( APP_TOKEN: string, PERSONAL_BASE_TOKEN: string, TABLEID: string): Promise<any[]> {
  const client = new BaseClient({
    appToken: APP_TOKEN,
    personalBaseToken: PERSONAL_BASE_TOKEN,
  })
  let allRecords: any[] = []
  let pageToken: string | undefined = undefined

  do {
    const resp = await client.base.appTableRecord.list({
      path: { table_id: TABLEID },
      params: {
        page_size: 500,
        page_token: pageToken,
      },
    })

    const records = resp.data?.items ?? []
    allRecords.push(...records)
    pageToken = resp.data?.page_token
  } while (pageToken)
  // console.log(allRecords)
  return allRecords
}
export async function getPendingUploadRecords(APP_TOKEN: string, PERSONAL_BASE_TOKEN: string, TABLEID: string): Promise<any[]> {
  const allRecords = await getPendingUploadRecord(APP_TOKEN, PERSONAL_BASE_TOKEN, TABLEID)

  // 自己过滤未上传或上传错误
  const pending = allRecords.filter(
    rec => rec.fields['上传状态'] === '未上传' || rec.fields['上传状态'] === '上传错误'
  )

  console.log(`获取到待上传记录 ${pending.length} 条`)
  return pending
}