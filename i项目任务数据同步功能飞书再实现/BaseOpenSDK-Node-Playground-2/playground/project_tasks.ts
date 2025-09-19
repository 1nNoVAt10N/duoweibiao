import { BaseClient } from '@lark-base-open/node-sdk'
import axios from 'axios'

function replacePlaceholder(template: string, data: Record<string, any>): string {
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

// 分片工具函数
function chunkArray<T>(arr: T[], size: number): T[][] {
  const chunks: T[][] = []
  for (let i = 0; i < arr.length; i += size) {
    chunks.push(arr.slice(i, i + size))
  }
  return chunks
}

// 获取项目日历记录
async function getProjectCalendarRecords(ak: any) {
  const apiParams = {
    server: ak.fields['接口地址'],
    tenant_id: ak.fields['租户ID'],
    tenant_code: ak.fields['租户CODE'],
    user_id: ak.fields['USER_ID']
  }

  const urlTemplate = '{server}/service/mom/ps/v2/api/tenants/{tenant_id}/ld/nprj/project-calendar/page'
  const url = replacePlaceholder(urlTemplate, apiParams)

  let allRecords: any[] = []
  let page = 1
  const size = 100

  while (true) {
    try {
      const resp = await axios.post(
        url,
        {
          page: page,
          size: size,
          sort: []
        },
        {
          timeout: 5000,
          headers: {
            'Accept': 'application/json',
            'Content-Type': 'application/json',
            'T-Code': ak.fields['租户CODE'],
            'Authorization': 'Bearer ' + ak.fields['AK']
          }
        }
      )

      if (resp.status !== 200) {
        throw new Error("fetch err! status is " + resp.status)
      }

      const jsonResp = resp.data
      console.log("当前页：" + page)

      if (!jsonResp || !jsonResp.content || jsonResp.content.length === 0) {
        break // 没有数据就结束
      }

      allRecords = allRecords.concat(jsonResp.content)
      page++
    } catch (error: any) {
      console.error("获取项目日历记录失败:", error.message)
      throw error
    }
  }

  console.log("总数据条数：" + allRecords.length)
  return allRecords
}

// 映射任务状态
function mapTaskStatus(apiStatus: string): string {
  // I=进行中, P=未开始, C=已完成
  switch ((apiStatus || "").toUpperCase()) {
    case "I":
      return "进行中"
    case "P":
      return "未开始"
    case "C":
      return "已完成"
    default:
      return ""
  }
}

// 映射逾期状态
function mapOverdueStatus(apiValue: string): string {
  // "是"=逾期, "否"=未逾期
  if (apiValue === "是") {
    return "已逾期"
  } else if (apiValue === "否") {
    return "未逾期"
  }
  return ""
}

// 映射任务优先级
function mapTaskPriority(apiValue: string): string {
  if (apiValue === "SERIOUS_LEVEL") {
    return "最高"
  } else if (apiValue === "HIGH_LEVEL") {
    return "高"
  } else if (apiValue === "MIDDLE_LEVEL") {
    return "中"
  } else if (apiValue === "LOW_LEVEL") {
    return "低"
  } else if (apiValue === "NONE_LEVEL") {
    return "最低"
  }
  return ""
}

// 确保字段存在
async function ensureFieldsExist(client: BaseClient, tableId: string, requiredFields: string[]) {
  try {
    // 获取表格现有字段
    const fieldsResp = await client.base.appTableField.list({
      path: { table_id: tableId },
      params: { page_size: 100 }
    })
    
    const currentFields = fieldsResp.data?.items || []
    const currentFieldNames = currentFields.map(field => field.field_name)
    
    console.log("当前表已有字段：", currentFieldNames)
    
    // 检查需要创建的字段
    for (const fieldName of requiredFields) {
      if (!currentFieldNames.includes(fieldName)) {
        let type = 1 // 默认文本类型
        let property: any = {}
        
        // 根据字段名推断类型
        if (fieldName.includes("日期")) {
          type = 5 // 日期类型
          property = {
            date_formatter: "yyyy-MM-dd"
          }
        } else if (fieldName.includes("人天") || fieldName.includes("进度")) {
          type = 2 // 数字类型
        } else if (fieldName === "任务状态") {
          type = 3 // 单选类型
          property = {
            options: [
              { name: "未开始" },
              { name: "进行中" },
              { name: "已完成" }
            ]
          }
        } else if (fieldName === "逾期状态") {
          type = 3 // 单选类型
          property = {
            options: [
              { name: "未逾期" },
              { name: "已逾期" }
            ]
          }
        } else if (fieldName === "任务优先级") {
          type = 3 // 单选类型
          property = {
            options: [
              { name: "最高" },
              { name: "高" },
              { name: "中" },
              { name: "低" },
              { name: "最低" }
            ]
          }
        }
        
        // 创建字段
        try {
          await client.base.appTableField.create({
            path: { table_id: tableId },
            data: {
              field_name: fieldName,
              type: type,
              property: property
            }
          })
          
          console.log(`创建字段: ${fieldName}(${type})`)
        } catch (err: any) {
          console.error(`创建字段 ${fieldName} 失败:`, err.data || err.message)
        }
      }
    }
    
    console.log("字段检查完成")
  } catch (error: any) {
    console.error("确保字段存在时出错:", error.data || error.message)
    throw error
  }
}

// 同步项目任务到表格
export async function syncProjectTasks(APP_TOKEN: string, PERSONAL_BASE_TOKEN: string, LOGIN_TABLE_ID: string, TASK_TABLE_ID: string) {
  const client = new BaseClient({
    appToken: APP_TOKEN,
    personalBaseToken: PERSONAL_BASE_TOKEN,
  })
  
  try {
    // 1. 获取登录信息
    const queryResp = await client.base.appTableRecord.list({
      path: { table_id: LOGIN_TABLE_ID },
      params: {
        filter: 'CurrentValue.[系统编码] = "IN3"',
      },
    })
    
    const records = queryResp.data?.items || []
    if (records.length !== 1) {
      throw new Error("系统编码为IN3的记录数量有误")
    }
    
    const ak = records[0]
    const lastLogin = ak.fields['AK日期']

    // 确保lastLogin是数字类型再进行比较
    const lastLoginTime = typeof lastLogin === 'number' ? lastLogin : 
                     typeof lastLogin === 'string' ? new Date(lastLogin).getTime() : 0

    if (!ak.fields['AK'] || !ak.fields['USER_ID'] || lastLoginTime < Date.now() - 2*60*60*1000) {
      throw new Error('需要重新登录')
    }
    
    // 2. 定义必要字段
    const requiredFields = [
      "项目编号", "项目名称", "项目标签", "项目经理", 
      "子项目编号", "子项目名称", "子项目标签", 
      "任务类型", "任务名称", "任务状态", "任务优先级", 
      "逾期状态", "任务负责人", "任务负责人部门", 
      "任务经办人", "任务经办人部门", 
      "计划开始日期", "计划完成日期", "实际开始日期", "实际完成日期", 
      "计划人天", "实际人天", "任务进度", "任务id"
    ]
    
    // 3. 确保表格有所需字段
    await ensureFieldsExist(client, TASK_TABLE_ID, requiredFields)
    
    // 4. 获取项目日历记录
    const projectCalendarRecords = await getProjectCalendarRecords(ak)
    
    // 5. 获取现有表格数据
    let allExistingRecords: any[] = []
    let pageToken: string | undefined = undefined
    
    do {
      const resp = await client.base.appTableRecord.list({
        path: { table_id: TASK_TABLE_ID },
        params: { page_size: 500, page_token: pageToken }
      })
      
      const records = resp.data?.items || []
      allExistingRecords = allExistingRecords.concat(records)
      pageToken = resp.data?.page_token
    } while (pageToken)
    
    console.log("现有记录总数：" + allExistingRecords.length)
    
    // 6. 用任务ID做唯一标识
    const existingMap = new Map<string, any>()
    for (const record of allExistingRecords) {
      const actId = String(record.fields["任务id"] || "").trim()
      if (actId) {
        existingMap.set(actId, record)
      }
    }
    
    // 7. 处理API传入的新数据
    const toCreate: any[] = []
    const toUpdate: any[] = []
    const comingSet = new Set<string>()
    
    for (const record of projectCalendarRecords) {
      const actId = String(record.act_id || "").trim()
      if (!actId) {
        console.warn("API 记录缺少 act_id，跳过")
        continue
      }
      
      comingSet.add(actId)
      
      const mapped = {
        "项目编号": record.project_no || "",
        "项目名称": record.project_name || "",
        "项目标签": record.project_label_str || "",
        "项目经理": record.pm_user_name || "",
        "子项目编号": record.wbse_no || "",
        "子项目名称": record.wbse_name || "",
        "子项目标签": record.label_list_str || "",
        "任务类型": record.act_type || "",
        "任务名称": record.act_name || "",
        "任务状态": mapTaskStatus(record.status),
        "任务优先级": mapTaskPriority(record.importance),
        "逾期状态": mapOverdueStatus(record.overdue_status),
        "任务负责人": record.act_owner_name || "",
        "任务负责人部门": record.act_owner_org_name || "",
        "任务经办人": record.operator_name || "",
        "任务经办人部门": record.operator_org_name || "",
        "计划开始日期": record.planned_start_date ? new Date(record.planned_start_date.replace(/-/g, '/')).getTime() : null,
        "计划完成日期": record.planned_finish_date ? new Date(record.planned_finish_date.replace(/-/g, '/')).getTime() : null,
        "实际开始日期": record.actual_start_date ? new Date(record.actual_start_date.replace(/-/g, '/')).getTime() : null,
        "实际完成日期": record.actual_finish_date ? new Date(record.actual_finish_date.replace(/-/g, '/')).getTime() : null,
        "计划人天": record.planned_man_hour || null,
        "实际人天": record.actual_man_hour || null,
        "任务进度": record.act_progress || null,
        "任务id": actId
      }
      
      if (existingMap.has(actId)) {
        // 已存在 → 更新
        toUpdate.push({
          record_id: existingMap.get(actId).record_id,
          fields: mapped
        })
      } else {
        // 不存在 → 新增
        toCreate.push({ fields: mapped })
      }
    }
    
    // 8. 找出要删除的记录
    const toDelete: string[] = []
    for (const record of allExistingRecords) {
      const actId = String(record.fields["任务id"] || "").trim()
      if (actId && !comingSet.has(actId)) {
        toDelete.push(record.record_id)
      }
    }
    
    console.log(`准备新增 ${toCreate.length} 条，更新 ${toUpdate.length} 条，删除 ${toDelete.length} 条`)
    
    // 9. 批量新增
    for (const chunk of chunkArray(toCreate, 500)) {
      const resp = await client.base.appTableRecord.batchCreate({
        path: { table_id: TASK_TABLE_ID },
        data: { records: chunk }
      })
      console.log(`已新增 ${Math.min(chunk.length, toCreate.length)} 条记录`)
    }
    
    // 10. 批量更新
    for (const chunk of chunkArray(toUpdate, 500)) {
      const resp = await client.base.appTableRecord.batchUpdate({
        path: { table_id: TASK_TABLE_ID },
        data: { records: chunk }
      })
      console.log(`已更新 ${Math.min(chunk.length, toUpdate.length)} 条记录`)
    }
    
    // 11. 批量删除
    for (const chunk of chunkArray(toDelete, 500)) {
      const resp = await client.base.appTableRecord.batchDelete({
        path: { table_id: TASK_TABLE_ID },
        data: { records: chunk }
      })
      console.log(`已删除 ${Math.min(chunk.length, toDelete.length)} 条记录`)
    }
    
    console.log("同步完成")
    return {
      created: toCreate.length,
      updated: toUpdate.length,
      deleted: toDelete.length
    }
  } catch (error: any) {
    
    throw error
  }
} 