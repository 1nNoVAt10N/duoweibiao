function getSheetByName(name) {
    return Application.Sheets(name);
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
 *  获取项目回款信息（i项目）
 *
 * @param ak access token
 * @returns 项目信息 [{}]
 */
function getProjectRecords(ak) {
    let all = []
    //console.log(ak)

    let page_number = 0;
    let total_pages = 100;

    while (all.length === 0 || page_number < total_pages) {
        const resp = HTTP.get(
            'https://apiv3.industics.com/service/mom/ps/v2/api/tenants/9997/ld/nprj/fn2/report/plan-payment?is_sales=true&page=' + page_number + '&size=100&page_size=100',
            {
                timeout: 2000,
                headers: {
                    'Accept': 'application/json',
                    'Content-Type': 'application/json',
                    'T-Code': 'industics',
                    'Authorization': 'Bearer ' + ak['fields']['AK']
                }
            })
        
        const jsonResp = resp.json()
        console.log(resp.status) // 200
        console.log(resp.statusText) // OK
        console.log(jsonResp)

        if (resp.status === 200) {
            // console.log(jsonResp['prj_fn2_plan_payment_entrys'])
            let records = jsonResp['prj_fn2_plan_payment_entrys']['content'].map(item => {
                let record = {
                    '项目名称': item['project_name'],
                    '项目编号': item['project_no'],
                    '项目状态': item['project_status_text'],
                    '项目类型': item['project_type_name'],
                    '项目风险': item['risk_rank_name'],
                    '项目区域': item['project_area_name'],
                    '项目经理': item['pm_user_name'],
                    // '客户名称': item['project_name'],
                    '计划款项编号': item['payment_no'],
                    '计划款项名称': item['payment_name'],
                    '款项条件': item['payment_condition_text'],
                    '参考单据类型': item['ref_type_text'],
                    '参考单据名称': item['ref_text'],
                    // '参考单据编号': item['project_name'],
                    '是否达成收款条件': item['fulfill_payment_term_text'],
                    '实际回款状态': item['collection_status_text'],
                    '计划款项总金额': item['planned_payment_amount'],
                    '已开票金额': item['verification_amount'],
                    '已回款金额': item['collection_total_amount'],
                    '开票状态': item['invoice_status_text'],
                    '回款率': item['collection_ratio'],
                    '计划收款日期': item['planned_payment_date']
                }

                if (item['field_values'] && item['field_values'].length > 0) {
                    for (let i = 0; i < item['field_values'].length; i++) {
                        const fieldValue = item['field_values'][i]
                        if (fieldValue['biz_type'] === 'PS_FN_BASE') {
                            record['财务基础信息-Net系数'] = fieldValue['field_value']
                            break
                        }
                    }
                }

                return record
            })

            if (records) {
                all = all.concat(records)
            } else {
                break
            }

            total_pages = jsonResp['prj_fn2_plan_payment_entrys']['total_pages']
            page_number++
        } else {
            throw new Error("fetch err! status is " + resp.status)
        }
    }

    return all
}

/*
 * 更新数据到表格
 *
 * 数据格式示例：[{"项目名称":"北京松岛菱电设备有限公司铜排加工设备项目","项目创建日期":"2025-06-30","风险等级":"低风险","风险更新方式":"手动更改","项目编号":"BJSD.01","销售经理":"张智远","项目经理":"赖三多","项目目标":"","销售区域":"东北PMO","项目标签":"SD","项目范围":"数控母线冲剪机INDX ProPunch，数控折弯机INDX ProBend 20","客户名称":"北京松岛菱电设备有限公司","项目状态":"进行中"}]
 */
function updateDbtRecords(sheet, comingRecords) {
    const addingRecords = []
    const deletingRecords = []
    const updateRecords = []

    const dbtRecords = fetchDbtRecords(sheet)
    const dbtRecordMap = new Map();
    const comingRecordSet = new Set();

    console.log(dbtRecords)
    if (dbtRecords) {
        console.log("当前表格中存在" + dbtRecords.length + "行数据")
        for (let i in dbtRecords) {
            // console.log('项目编号:' + currentRecords[i].fields["项目编号"] + "存在")
            dbtRecordMap.set(dbtRecords[i].fields["计划款项编号"], dbtRecords[i])
        }
    }

    for (let i in comingRecords) {
        // console.log(records[i], oldMap.get(records[i]["项目编号"]))
        if (dbtRecordMap.has(comingRecords[i]["计划款项编号"])) {
            updateRecords.push({id: dbtRecordMap.get(comingRecords[i]["计划款项编号"]).id, record: comingRecords[i]})
        } else {
            addingRecords.push(comingRecords[i])
        }

        comingRecordSet.add(comingRecords[i]["计划款项编号"])
    }

    // 标记待删除的数据
    for (let i in dbtRecords) {
        if (!comingRecordSet.has(dbtRecords[i].fields["计划款项编号"])) {
            deletingRecords.push(dbtRecords[i])
        }
    }

    // console.log(updateRecords)
    console.log("待更新" + updateRecords.length + "行数据")
    sheet.Record.UpdateRecords({
        Records: updateRecords.map(item => ({
            id: item.id,
            fields: item.record
        }))
    })

    // console.log(addingRecords)
    console.log("待插入" + addingRecords.length + "行数据")
    sheet.Record.CreateRecords({
        Records: addingRecords.map(item => ({
            fields: item
        }))
    })

    // console.log(deletingRecords)
    console.log("待删除" + deletingRecords.length + "行数据")
    if(deletingRecords.length > 0){
        const result = sheet.Record.DeleteRecords({
            RecordIds: deletingRecords.map(item => item.id)
        })
        console.log("已删除数据" + result)
    }
}

//1. 获取项目进度数据表

//2. 获取数据
//2.1 获取token
let ak = getPsAccessToken()

//2.2 获取项目信息
let records = getProjectRecords(ak)


//4. 更新数据
const sheet2 = getSheetByName('回款管理数据表')
updateDbtRecords(sheet2, records)
