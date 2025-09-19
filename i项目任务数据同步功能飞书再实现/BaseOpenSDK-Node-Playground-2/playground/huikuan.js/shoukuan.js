function getSheetByName(name) {
    return Application.Sheets(name);
}

/**
 * 转换Net系数字段值，确保数据类型正确
 * @param value 原始值
 * @returns 转换后的值
 */
function convertNetCoefficient(value) {
    console.log('=== Net系数转换调试 ===')
    console.log('原始值:', value)
    console.log('原始值类型:', typeof value)
    
    // 如果值为空或undefined，返回空字符串
    if (value === null || value === undefined || value === '') {
        console.log('值为空，返回空字符串')
        return ''
    }
    
    // 转换为字符串
    const stringValue = String(value).trim()
    console.log('转换为字符串:', stringValue)
    
    // 尝试转换为数字
    const numValue = parseFloat(stringValue)
    console.log('转换为数字:', numValue)
    console.log('是否为有效数字:', !isNaN(numValue))
    
    // 如果是有效数字，返回数字；否则返回字符串
    if (!isNaN(numValue)) {
        console.log('返回数字类型:', numValue)
        return numValue
    } else {
        console.log('返回字符串类型:', stringValue)
        return stringValue
    }
}

/**
 * 验证Net系数字段值是否有效
 * @param value 字段值
 * @returns 是否有效
 */
function isValidNetCoefficient(value) {
    if (value === null || value === undefined || value === '') {
        return true // 空值认为是有效的
    }
    
    // 如果是数字类型
    if (typeof value === 'number') {
        return !isNaN(value) && isFinite(value)
    }
    
    // 如果是字符串类型
    if (typeof value === 'string') {
        const trimmed = value.trim()
        if (trimmed === '') return true
        const numValue = parseFloat(trimmed)
        return !isNaN(numValue) && isFinite(numValue)
    }
    
    return false
}

/**
 * 检查表格字段是否存在，过滤掉不存在的字段
 * @param sheet 表格对象
 * @param record 记录对象
 * @returns 过滤后的记录对象
 */
function filterExistingFields(sheet, record) {
    try {
        // 确保参数存在
        if (!sheet) {
            console.error('filterExistingFields: sheet 参数为空')
            return {}
        }
        if (!record) {
            console.error('filterExistingFields: record 参数为空')
            return {}
        }
        
        // 直接返回记录，不进行字段过滤
        console.log('filterExistingFields: 直接返回原始记录')
        return record
    } catch (error) {
        console.error('filterExistingFields 发生错误:', error.message)
        console.error('错误详情:', error)
        return {}
    }
}

function fetchDbtRecords(sheet) {
    let records = [];
    let offset = null;

    // 获取当前视图
    const view = sheet.Selection.GetActiveView();

    while (true) {
        let result = sheet.Record.GetRecords({
            ViewId: view.viewId,
            Offset: offset
        });

        if (!result.records || result.records.length === 0) break;

        records = records.concat(result.records);
        offset += result.records.length;

        if (!result.hasMore) break;
    }
    return records;
}

function getPsAccessToken() {
    let sheet = getSheetByName("系统设置")
    let records = fetchDbtRecords( sheet)

    let in3records = [];
    for (let i = 0; i < records.length; i++) {
        //console.log(records[i]["fields"]["系统编码"]);
        if (records[i]["fields"]["系统编码"] != undefined && records[i]["fields"]["系统编码"][0] === "IN3") {
            in3records.push(records[i])
        }
    }
    console.log(in3records)
    if (in3records.length !== 1) {
        throw "系统编码为IN3的记录数量有误"
    }


    let lastLoginDate = in3records[0].fields['AK日期']
    // 如果上一次登录日期为空，或者登录日期在2个小时之前，则需要重新登录
    if (lastLoginDate === undefined ||
        in3records[0].fields['AK'] === undefined ||
        in3records[0].fields['USER_ID'] === undefined ||
        new Date(lastLoginDate).getTime() < new Date().getTime() - 2 * 60 * 60 * 1000) {
        throw new Error("需要重新登录")
    }

    return in3records[0]
}

/**
 * 获取i项目实际收款数据
 * 
 * 收款数据字段：
 * - 项目名称、项目编号、项目区域、项目类型、项目经理、客户名称
 * - 是否核销、核销金额、收款编号、收款日期、记账日期、结算方式、金额、收款率
 * - 财务基本信息-Net系数、财务基本信息-订单类型、收款-收款-订单类型、收款-收款-Net系数
 * 
 * @param ak access token
 * @returns 实际收款数据 [{}]
 */
function getActualPaymentRecords(ak) {
    let all = []
    let page_number = 0
    let total_pages = 100

    // console.log('开始分页获取实际收款数据...')
    const apiParams = {
        server: ak.fields['接口地址'],
        tenant_id: ak.fields['租户ID'],
        tenant_code: ak.fields['租户CODE'],
        user_id: ak.fields['USER_ID']
    };
    while (all.length === 0 || page_number < total_pages) {
        // console.log('正在获取第' + (page_number + 1) + '页数据...')
        
        // 从系统设置中获取配置参数
        const tenantId = ak.fields['租户ID'] || '9998'
        const tenantCode = ak.fields['租户CODE'] || 'industics'
        const server = ak.fields['接口地址'] || 'https://apiv3.industics.com'
        
        // console.log('使用配置 - 租户ID:', tenantId, '租户CODE:', tenantCode, '服务器:', server)
        
        const resp = HTTP.get(
            server + '/service/mom/ps/v2/api/tenants/' + tenantId + '/ld/nprj/fn2/report/payment?is_sales=true&page=' + page_number + '&size=100&page_size=100',
            {
                timeout: 2000,
                headers: {
                    'Accept': 'application/json',
                    'Content-Type': 'application/json',
                    'T-Code': tenantCode,
                    'Authorization': 'Bearer ' + ak.fields['AK']
                }
            })

        const jsonResp = resp.json()
        // console.log('收款数据API响应状态：' + resp.status)
        // console.log('收款数据API响应信息：' + resp.statusText)

        if (resp.status === 200) {
            // console.log('API响应数据结构:', Object.keys(jsonResp))
            
            // 检查数据结构
            let dataKey = ''
            if (jsonResp['prj_fn2_payment_entrys']) {
                dataKey = 'prj_fn2_payment_entrys'
            } else if (jsonResp['prj_fn2_actual_payment_entrys']) {
                dataKey = 'prj_fn2_actual_payment_entrys'
            } else if (jsonResp['prj_fn2_report_payment_entrys']) {
                dataKey = 'prj_fn2_report_payment_entrys'
            } else {
                // console.log('未知的响应数据结构:', jsonResp)
                throw new Error("无法识别的API响应数据结构")
            }
            
            // console.log('=== 开始处理API数据 ===')
            // console.log('数据键:', dataKey)
            // console.log('原始数据条数:', jsonResp[dataKey]['content'].length)
            // console.log('原始数据示例:', JSON.stringify(jsonResp[dataKey]['content'][0], null, 2))
            
            let records = jsonResp[dataKey]['content'].map((item, index) => {
                console.log(`--- 处理第${index + 1}条记录 ---`)
                console.log('原始项目数据:', JSON.stringify(item, null, 2))
                
                // 调试客户名称字段
                console.log('=== 客户名称字段调试 ===')
                console.log('item.customer_name 原始值:', item['customer_name'])
                console.log('item.account_name 原始值:', item['account_name'])
                console.log('item.client_name 原始值:', item['client_name'])
                console.log('所有可能的客户名称字段:')
                console.log('  - customer_name:', item['customer_name'])
                console.log('  - account_name:', item['account_name'])
                console.log('  - client_name:', item['client_name'])
                console.log('  - customer:', item['customer'])
                console.log('  - client:', item['client'])
                console.log('  - account:', item['account'])
                console.log('item.customer_name 类型:', typeof item['customer_name'])
                console.log('item.customer_name 是否为null:', item['customer_name'] === null)
                console.log('item.customer_name 是否为undefined:', item['customer_name'] === undefined)
                console.log('item.customer_name 是否为空字符串:', item['customer_name'] === '')
                console.log('item.customer_name 处理后值:', item['customer_name'] || '')
                
                let record = {
                    '项目名称': item['project_name'] || '',
                    '项目编号': item['project_no'] || '',
                    '项目区域': item['project_area_name'] || '',
                    '项目类型': item['project_type_name'] || '',
                    '项目经理': item['pm_user_name'] || '',
                    '客户名称': item['account_name'] || item['customer_name'] || item['client_name'] || '',
                    '是否核销': item['is_verified_text'] || item['vertification'] || '',
                    '核销金额': item['verified_amount'] || item['verification_amount'] || 0,
                    '收款编号': item['payment_number'] || item['payment_no'] || '',
                    '收款日期': item['payment_date'] || '',
                    '记账日期': item['posting_at'] || item['accounting_date'] || '',
                    '结算方式': item['settlement_method_text'] || item['payment_method_text'] || '',
                    '金额': item['total_tax_amount'] || item['payment_amount'] || 0,
                    '收款率': item['payment_ratio'] || item['collection_ratio'] || 0,
                    '财务基本信息-Net系数': '',
                    '财务基本信息-订单类型': '',
                    '收款-收款-订单类型': '',
                    '收款-收款-Net系数': ''
                }
                
                console.log('=== 客户名称字段最终值 ===')
                console.log('record.客户名称:', record['客户名称'])
                console.log('record.客户名称 类型:', typeof record['客户名称'])
                console.log('record.客户名称 长度:', record['客户名称'] ? record['客户名称'].length : 'N/A')
                
                // console.log('基础字段映射结果:', JSON.stringify(record, null, 2))

                // 处理扩展字段值
                console.log('扩展字段数量:', item['field_values'] ? item['field_values'].length : 0)
                if (item['field_values'] && item['field_values'].length > 0) {
                    console.log('扩展字段数据:', JSON.stringify(item['field_values'], null, 2))
                    
                    // 创建字段编号到字段名称的映射
                    const fieldMapping = {
                        'ED2022111700077': 'Net系数',
                        'ED2025030400107': '订单类型'
                    }
                    
                    for (let i = 0; i < item['field_values'].length; i++) {
                        const fieldValue = item['field_values'][i]
                        console.log(`处理扩展字段${i + 1}:`, JSON.stringify(fieldValue, null, 2))
                        
                        // 获取字段名称
                        const fieldName = fieldMapping[fieldValue['field_no']] || fieldValue['field_name'] || ''
                        const fieldValueData = fieldValue['field_value'] || ''
                        
                        console.log(`字段编号: ${fieldValue['field_no']}, 字段名称: ${fieldName}, 字段值: ${fieldValueData}, 业务类型: ${fieldValue['biz_type']}`)
                        
                        // 财务基本信息字段 (PS_FN_BASE)
                        if (fieldValue['biz_type'] === 'PS_FN_BASE') {
                            if (fieldName === 'Net系数') {
                                // 数据类型转换和验证
                                const netCoeffValue = convertNetCoefficient(fieldValueData)
                                record['财务基本信息-Net系数'] = netCoeffValue
                                console.log('设置财务基本信息-Net系数 (PS_FN_BASE):', fieldValueData, '→', netCoeffValue)
                            } else if (fieldName === '订单类型') {
                                record['财务基本信息-订单类型'] = fieldValueData
                                console.log('设置财务基本信息-订单类型 (PS_FN_BASE):', fieldValueData)
                            }
                        }
                        
                        // 收款收款相关字段 (PS_FN_COLLECTION_P)
                        if (fieldValue['biz_type'] === 'PS_FN_COLLECTION_P') {
                            if (fieldName === 'Net系数') {
                                // 数据类型转换和验证
                                const netCoeffValue = convertNetCoefficient(fieldValueData)
                                record['收款-收款-Net系数'] = netCoeffValue
                                console.log('设置收款-收款-Net系数 (PS_FN_COLLECTION_P):', fieldValueData, '→', netCoeffValue)
                            } else if (fieldName === '订单类型') {
                                record['收款-收款-订单类型'] = fieldValueData
                                console.log('设置收款-收款-订单类型 (PS_FN_COLLECTION_P):', fieldValueData)
                            }
                        }
                        
                        // 收款相关字段 (PS_PAYMENT) - 备用处理
                        if (fieldValue['biz_type'] === 'PS_PAYMENT') {
                            if (fieldName === 'Net系数') {
                                // 数据类型转换和验证
                                const netCoeffValue = convertNetCoefficient(fieldValueData)
                                record['收款-收款-Net系数'] = netCoeffValue
                                console.log('设置收款-收款-Net系数 (PS_PAYMENT):', fieldValueData, '→', netCoeffValue)
                            } else if (fieldName === '订单类型') {
                                record['收款-收款-订单类型'] = fieldValueData
                                console.log('设置收款-收款-订单类型 (PS_PAYMENT):', fieldValueData)
                            }
                        }
                    }
                } else {
                    console.log('无扩展字段数据')
                }

                // 调试财务字段最终值
                console.log('=== 财务字段最终值调试 ===')
                console.log('财务基本信息-Net系数:', record['财务基本信息-Net系数'], '类型:', typeof record['财务基本信息-Net系数'])
                console.log('财务基本信息-订单类型:', record['财务基本信息-订单类型'], '类型:', typeof record['财务基本信息-订单类型'])
                console.log('收款-收款-Net系数:', record['收款-收款-Net系数'], '类型:', typeof record['收款-收款-Net系数'])
                console.log('收款-收款-订单类型:', record['收款-收款-订单类型'], '类型:', typeof record['收款-收款-订单类型'])
                
                // 验证Net系数字段值
                console.log('=== Net系数字段验证 ===')
                if (record['财务基本信息-Net系数'] !== '') {
                    const isValid = isValidNetCoefficient(record['财务基本信息-Net系数'])
                    console.log('财务基本信息-Net系数验证:', record['财务基本信息-Net系数'], '是否为有效值:', isValid)
                    if (!isValid) {
                        console.log('⚠️ 财务基本信息-Net系数值无效，设置为空字符串')
                        record['财务基本信息-Net系数'] = ''
                    }
                }
                if (record['收款-收款-Net系数'] !== '') {
                    const isValid = isValidNetCoefficient(record['收款-收款-Net系数'])
                    console.log('收款-收款-Net系数验证:', record['收款-收款-Net系数'], '是否为有效值:', isValid)
                    if (!isValid) {
                        console.log('⚠️ 收款-收款-Net系数值无效，设置为空字符串')
                        record['收款-收款-Net系数'] = ''
                    }
                }
                
                console.log('最终记录数据:', JSON.stringify(record, null, 2))
                return record
            })

            if (records) {
                all = all.concat(records)
                // console.log('第' + (page_number + 1) + '页获取到' + records.length + '条记录')
            } else {
                // console.log('第' + (page_number + 1) + '页无数据，结束获取')
                break
            }

            total_pages = jsonResp[dataKey]['total_pages']
            page_number++
        } else {
            throw new Error("获取收款数据失败! 状态码: " + resp.status + ", 响应: " + resp.statusText)
        }
    }

    // console.log('总共获取到实际收款数据条数：' + all.length)
    return all
}

/**
 * 更新收款数据到表格
 * 
 * @param sheet 目标表格
 * @param comingRecords 收款数据记录
 */
function updatePaymentRecords(sheet, comingRecords) {
    // console.log('=== 开始更新收款数据到表格 ===')
    // console.log('目标表格ID:', sheet.id)
    // console.log('目标表格名称:', sheet.name)
    // console.log('待处理记录数量:', comingRecords.length)
    
    const addingRecords = []
    const deletingRecords = []
    const updateRecords = []

    // console.log('开始获取当前表格中的收款数据...')
    const dbtRecords = fetchDbtRecords(sheet)
    const dbtRecordMap = new Map()
    const comingRecordSet = new Set()

    // console.log('当前收款数据表格中存在' + (dbtRecords ? dbtRecords.length : 0) + '行数据')
    
    if (dbtRecords && dbtRecords.length > 0) {
        // console.log('现有记录示例:', JSON.stringify(dbtRecords[0], null, 2))
        for (let i in dbtRecords) {
            // 使用收款编号作为唯一标识
            const paymentNumber = dbtRecords[i].fields["收款编号"]
            // console.log(`现有记录${i}: 收款编号=${paymentNumber}, ID=${dbtRecords[i].id}`)
            dbtRecordMap.set(paymentNumber, dbtRecords[i])
        }
    } else {
        // console.log('当前表格中无现有记录')
    }

    console.log('开始处理新获取的收款数据...')
    for (let i in comingRecords) {
        const paymentNumber = comingRecords[i]["收款编号"]
        console.log(`处理记录${i}: 收款编号=${paymentNumber}`)
        
        // 调试客户名称字段
        console.log('=== 更新记录中的客户名称调试 ===')
        console.log(`记录${i}的客户名称:`, comingRecords[i]["客户名称"])
        console.log(`记录${i}的客户名称类型:`, typeof comingRecords[i]["客户名称"])
        console.log(`记录${i}的客户名称是否为空:`, !comingRecords[i]["客户名称"])
        
        if (dbtRecordMap.has(paymentNumber)) {
            const existingRecord = dbtRecordMap.get(paymentNumber)
            console.log(`记录${i}已存在，将更新: ID=${existingRecord.id}`)
            
            // 调试现有记录的客户名称
            console.log('=== 现有记录客户名称调试 ===')
            console.log('现有记录客户名称:', existingRecord.fields["客户名称"])
            console.log('现有记录客户名称类型:', typeof existingRecord.fields["客户名称"])
            console.log('新记录客户名称:', comingRecords[i]["客户名称"])
            console.log('客户名称是否发生变化:', existingRecord.fields["客户名称"] !== comingRecords[i]["客户名称"])
            
            updateRecords.push({
                id: existingRecord.id, 
                record: comingRecords[i]
            })
        } else {
            console.log(`记录${i}为新记录，将添加`)
            addingRecords.push(comingRecords[i])
        }
        comingRecordSet.add(paymentNumber)
    }

    // 标记待删除的数据
    // console.log('检查需要删除的记录...')
    for (let i in dbtRecords) {
        const paymentNumber = dbtRecords[i].fields["收款编号"]
        if (!comingRecordSet.has(paymentNumber)) {
            // console.log(`记录${i}需要删除: 收款编号=${paymentNumber}, ID=${dbtRecords[i].id}`)
            deletingRecords.push(dbtRecords[i])
        }
    }
    
    // console.log('=== 数据分类结果 ===')
    // console.log('需要更新的记录数量:', updateRecords.length)
    // console.log('需要添加的记录数量:', addingRecords.length)
    // console.log('需要删除的记录数量:', deletingRecords.length)

    // 更新记录
    // console.log("=== 开始更新记录 ===")
    // console.log("待更新收款数据" + updateRecords.length + "行")
    if (updateRecords.length > 0) {
        // console.log('更新记录示例:', JSON.stringify(updateRecords[0], null, 2))
        
        const updateData = updateRecords.map(item => {
            const filteredFields = filterExistingFields(sheet, item.record)
            console.log(`更新记录ID ${item.id} 的过滤后字段:`, JSON.stringify(filteredFields, null, 2))
            
            // 调试客户名称字段在更新数据中的情况
            console.log('=== 更新数据中的客户名称调试 ===')
            console.log('原始记录客户名称:', item.record["客户名称"])
            console.log('过滤后字段客户名称:', filteredFields["客户名称"])
            console.log('客户名称是否被过滤掉:', !filteredFields.hasOwnProperty("客户名称"))
            
            return {
                id: item.id,
                fields: filteredFields
            }
        })
        
        // console.log('更新API调用数据:', JSON.stringify(updateData, null, 2))
        
        try {
            const updateResult = sheet.Record.UpdateRecords({
                Records: updateData
            })
            // console.log("✅ 更新记录API调用成功:", JSON.stringify(updateResult, null, 2))
            // console.log("已更新收款数据" + updateRecords.length + "行")
        } catch (error) {
            console.error(error.message)
            console.error("错误详情:", error)
            throw error
        }
    }

    // 新增记录
    // console.log("=== 开始新增记录 ===")
    // console.log("待插入收款数据" + addingRecords.length + "行")
    if (addingRecords.length > 0) {
        // console.log('新增记录示例:', JSON.stringify(addingRecords[0], null, 2))
        
        const createData = addingRecords.map(item => {
            const filteredFields = filterExistingFields(sheet, item)
            // console.log(`新增记录的过滤后字段:`, JSON.stringify(filteredFields, null, 2))
            return {
                fields: filteredFields
            }
        })
        
        // console.log('新增API调用数据:', JSON.stringify(createData, null, 2))
        
        try {
            const createResult = sheet.Record.CreateRecords({
                Records: createData
            })
            // console.log("✅ 新增记录API调用成功:", JSON.stringify(createResult, null, 2))
            // console.log("已插入收款数据" + addingRecords.length + "行")
        } catch (error) {
            console.error(error.message)
            console.error("错误详情:", error)
            throw error
        }
    }

    // 删除记录
    // console.log("=== 开始删除记录 ===")
    // console.log("待删除收款数据" + deletingRecords.length + "行")
    if (deletingRecords.length > 0) {
        const deleteIds = deletingRecords.map(item => item.id)
        // console.log('删除记录ID列表:', deleteIds)
        
        try {
            const deleteResult = sheet.Record.DeleteRecords({
                RecordIds: deleteIds
            })
            // console.log("✅ 删除记录API调用成功:", JSON.stringify(deleteResult, null, 2))
            // console.log("已删除收款数据" + deleteResult)
        } catch (error) {
            console.error(error.message)
            console.error("错误详情:", error)
            throw error
        }
    }
    
    // console.log('=== 收款数据更新完成 ===')
}

// 主执行流程
try {
    // console.log('=== 开始同步i项目实际收款数据 ===')
    
    // 1. 获取目标表格
    // console.log('=== 步骤1: 获取目标表格 ===')
    const paymentSheet = getSheetByName('实际收款数据表')
    if (!paymentSheet) {
        throw new Error("未找到名为'实际收款数据表'的表格，请检查表格名称是否正确")
    }
    // console.log('✅ 目标表格获取成功:', paymentSheet.name, 'ID:', paymentSheet.id)
    
    // 2. 获取访问令牌
    // console.log('=== 步骤2: 获取访问令牌 ===')
    // console.log('正在获取访问令牌...')
    let ak = getPsAccessToken()
    // console.log('✅ 访问令牌获取成功')
    // console.log('AK字段信息:', Object.keys(ak.fields))
    
    // 3. 获取实际收款数据
    // console.log('=== 步骤3: 获取实际收款数据 ===')
    // console.log('开始获取实际收款数据...')
    let paymentRecords = getActualPaymentRecords(ak)
    // console.log('✅ 实际收款数据获取完成，总条数:', paymentRecords.length)
    
    if (paymentRecords.length === 0) {
        // console.log('⚠️ 未获取到收款数据，同步结束')
    } else {
        // console.log('收款数据示例:', JSON.stringify(paymentRecords[0], null, 2))
        
        // 4. 更新数据到表格
        // console.log('=== 步骤4: 更新数据到表格 ===')
        // console.log('开始更新收款数据到表格...')
        updatePaymentRecords(paymentSheet, paymentRecords)
        // console.log('✅ 收款数据同步完成')
    }
    
} catch (error) {
    console.error(error.message)
    console.error( error.stack)
    throw error
}
