function getSheetByName(name) {
    return Application.Sheets(name);
}

function ensureFieldsExist(sheet, fields) {
    const existingFields = sheet.Field.ListFields();
    const existingNames = existingFields.map(f => f.name);

    const missingFields = fields.filter(f => !existingNames.includes(f.name));
    if (missingFields.length > 0) {
        sheet.Field.CreateFields({ Fields: missingFields });
        console.log("已补充缺失字段:", missingFields.map(f => f.name).join(", "));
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

//TODO: 获取分贝通token
function getFbtAccessToken() {
    return '???'
}

/**
 *  获取项目信息（i项目）
 *
 *  项目信息示例：
 *     [
 *       {
 *         "项目名称": "北京松岛菱电设备有限公司铜排加工设备项目",
 *         "项目创建日期": "2025-06-30",
 *         "风险等级": "低风险",
 *         "风险更新方式": "手动更改",
 *         "项目编号": "BJSD.01",
 *         "销售经理": "张智远",
 *         "项目经理": "赖三多",
 *         "项目目标": "",
 *         "销售区域": "东北PMO",
 *         "项目标签": "SD",
 *         "项目范围": "数控母线冲剪机INDX ProPunch，数控折弯机INDX ProBend 20",
 *         "客户名称": "北京松岛菱电设备有限公司",
 *         "项目状态": "进行中"
 *      }
 *    ]
 * @param ak access token
 * @returns 项目信息 [{}]
 */
function getProjectRecords(ak) {

    const apiParams = {
        server: ak.fields['接口地址'],
        tenant_id: ak.fields['租户ID'],
        tenant_code: ak.fields['租户CODE'],
        user_id: ak.fields['USER_ID']
    };

    let urlTemplate =
        '{server}/service/mom/dm/v2/api/tenants/{tenant_id}/tenant-reports/codes/PS991_01?user_id={user_id}&dashboard_id=645739872442867712'

    console.log('接口地址：' + replacePlaceholder(urlTemplate, apiParams))

    const resp = HTTP.post(
        replacePlaceholder(urlTemplate, apiParams),
        {'filter': [], 'linkage_filters': [], 'drill': []},
        {
            timeout: 2000,
            headers: {
                'Accept': 'application/json',
                'Content-Type': 'application/json',
                'T-Code': ak.fields['租户CODE'],
                'Authorization': 'Bearer ' + ak.fields['AK']
            }
        })

    const jsonResp = resp.json()
    console.log(resp.status) // 200
    console.log(resp.statusText) // OK
    // console.log(jsonResp.data.tableRow)

    if (resp.status === 200) {
        //加一层过滤，把任务状态为关闭或者废弃的项目过滤掉
        return jsonResp.data.tableRow.filter(row => {
            return row.项目状态 !== '关闭' && row.项目状态 !== '已废弃'
        })
    } else {
        throw new Error("fetch err! status is " + resp.status)
    }
}

/**
 * 获取进度数据（i项目）
 *
 * 进度数据示例：
 * [
 *      {
 *          "里程碑名称": "M4-验收款到位",
 *          "计划完成日期": "2025-12-15",
 *          "关联任务": "",
 *          "里程碑编号": "M4验收",
 *          "里程碑状态": "未完成",
 *          "备注": "",
 *          "项目编号": "JIAAN.01",
 *          "实际完成日期": ""
 *      }
 * ]
 */
function getProjectProgressRecords(ak) {
    const apiParams = {
        server: ak.fields['接口地址'],
        tenant_id: ak.fields['租户ID'],
        tenant_code: ak.fields['租户CODE'],
        user_id: ak.fields['USER_ID']
    };

    let urlTemplate =
        '{server}/service/mom/dm/v2/api/tenants/{tenant_id}/tenant-reports/codes/PS991_2?user_id={user_id}&dashboard_id=645739872442867712'

    console.log('接口地址：' + replacePlaceholder(urlTemplate, apiParams))

    const resp = HTTP.post(
        replacePlaceholder(urlTemplate, apiParams),
        {'filter': [], 'linkage_filters': [], 'drill': []},
        {
            timeout: 2000,
            headers: {
                'Accept': 'application/json',
                'Content-Type': 'application/json',
                'T-Code': ak.fields['租户CODE'],
                'Authorization': 'Bearer ' + ak.fields['AK']
            }
        })

    const jsonResp = resp.json()
    console.log(resp.status) // 200
    console.log(resp.statusText) // OK
    // console.log(jsonResp.data.tableRow)

    if (resp.status === 200) {
        return jsonResp.data.tableRow
    } else {
        throw new Error("fetch err! status is " + resp.status)
    }
}

//TODO：获取分贝通数据
function getProjectCostRecords(ak) {
    const url = "https://api.dbtek.com/api/v1/projects/" + ak + "/progress"
    return []
}

/**
 * 进度数据合并
 *
 * @param prj
 * @param prjProgress
 * @returns {*}
 */
function fulfillmentProgressRecords(prj, prjProgress) {
    // 修改为存储数组的 Map
    const prjProgressMap = new Map();

    // 构建项目编号到进度记录数组的映射
    prjProgress.forEach(item => {
        if (prjProgressMap.has(item["项目编号"])) {
            // 如果已存在该编号的记录，则添加到数组中
            prjProgressMap.get(item["项目编号"]).push(item);
        } else {
            // 否则创建新数组并添加记录
            prjProgressMap.set(item["项目编号"], [item]);
        }
    });

    prj.forEach(item => {
        const prjProgressList = prjProgressMap.get(item["项目编号"]);
        if (prjProgressList && prjProgressList.length > 0) {
            // 处理多个进度记录

            let currentState = 'M0'
            let hasState = false
            for(let i in prjProgressList) {
                let prjProgress = prjProgressList[i];
                if (prjProgress["里程碑编号"]) {
                    let milestone = extractMNum(prjProgress["里程碑编号"])
                    if (milestone && milestones.indexOf(milestone) > -1) {
                        if (prjProgress["里程碑状态"] === "已完成") {
                            item[milestone + "计划日期"] = "已完成"
                            hasState = true
                        } else {
                            // item
                            item[milestone + "计划日期"] = prjProgress["计划完成日期"]
                            if (milestone > currentState) {
                                currentState = milestone
                            }
                            hasState = true
                        }
                    }
                }
            }

            if(hasState) {
                if (currentState === 'M0') {
                    currentState = "已完成"
                }
                item["进度完成情况"] = currentState;
            } else {
                item["进度完成情况"] = '未知';
            }
        }
    });

    return prj;
}

function extractMNum(str) {
    const regex = /^M\d+/;
    const match = str.match(regex);
    // console.log(str,match)
    if (match) {
        return match[0];
    } else {
        return null; // 或者返回其他表示未匹配的值
    }
}

// 获取慧人天数据 & 最近三周的统计
function fulfillProjectWorkdaySummary(prj, summarySheet, workdaySheet) {
    console.log("获取慧人天数据行数")
    let summaryRecords = fetchDbtRecords(summarySheet)

    // 最近三周的统计
    console.log("获取慧人天报工详细数据")

    let allRecords = fetchDbtRecords(workdaySheet)
    let today = new Date();
    let workdayRecords = allRecords.filter(r => {
        let dateStr = r.fields["报工日期"]; // 假设字段是字符串 "YYYY-MM-DD"
        if (!dateStr) return false;
    
        let recordDate = new Date(dateStr);
        let diffDays = (today - recordDate) / (1000 * 60 * 60 * 24);
    
        return diffDays >= 0 && diffDays <= 30;
    });

    const prjSummaryMap = new Map();
    const prjWorkdayMap = new Map();

    // 构建项目编号到汇总信息与日报工当量数组的映射
    summaryRecords.forEach(item => {
        prjSummaryMap.set(item.fields["项目编号"], item)
    });

    workdayRecords.forEach(item => {
        if (prjWorkdayMap.has(item.fields["项目编号"])) {
            // 如果已存在该编号的记录，则添加到数组中
            prjWorkdayMap.get(item.fields["项目编号"]).push(item);
        } else {
            // 否则创建新数组并添加记录
            prjWorkdayMap.set(item.fields["项目编号"], [item]);
        }
    });

    prj.forEach(item => {
        // 处理summary
        let sr = prjSummaryMap.get(item["项目编号"]);
        // console.log('处理summary:' + sr)
        if (sr) {
            item['backlog金额'] = getFloatOrDefault(sr.fields['计划差旅金额'],0) - getFloatOrDefault(sr.fields['实际差旅金额'], 0)
            item['计划总人天'] = getFloatOrDefault(sr.fields['计划A当量'],0) + getFloatOrDefault(sr.fields['计划B当量'], 0)
            item['历史消耗总人天'] = getFloatOrDefault(sr.fields['实际消耗A当量'],0) + getFloatOrDefault(sr.fields['实际消耗B当量'], 0)
            if (item['计划总人天'] > 0 && item['历史消耗总人天']) {
                item['人天消耗进度'] = (item['历史消耗总人天'] / item['计划总人天'] * 100).toFixed(2) + '%'
            } else {
                item['人天消耗进度'] = ''
            }
        }

        // 处理workday
        let currentTime = new Date();
        const workdays = prjWorkdayMap.get(item["项目编号"]);
        if (workdays && workdays.length > 0) {
            // WK消耗(-1)
            let wk1 = 0.0
            // WK消耗(-2)
            let wk2 = 0.0
            // WK消耗(-3)
            let wk3 = 0.0

            for (let i in workdays) {
                let wk = workdays[i].fields;
                let dayRequire = getFloatOrDefault(wk['消耗当量'],0)
                if (wk['批准当量']) {
                    dayRequire = getFloatOrDefault(wk['批准当量'],0)
                }

                let differ = differInDay(new Date(wk['报工日期']), currentTime)
                if (differ <= 7) {
                    wk1 += dayRequire
                } else if (differ <= 14) {
                    wk2 += dayRequire
                } else if (differ <= 21) {
                    wk3 += dayRequire
                }
            }

            item['WK消耗(-3)'] = wk3
            item['WK消耗(-2)'] = wk2
            item['WK消耗(-1)'] = wk1
        }
    });

    return prj;
}

function differInDay(date1, date2) {
    // 获取时间戳（毫秒）
    const time1 = date1.getTime()
    const time2 = date2.getTime()

    // 计算毫秒差值
    const diffInMs = Math.abs(time2 - time1)

    // 转换为天数差
    const diffInDays = Math.floor(diffInMs / (1000 * 60 * 60 * 24))

    console.log(`两个日期之间相差 ${diffInDays} 天`)
    return diffInDays
}

function getFloatOrDefault(strValue, defaultValue) {
    if (strValue) {
        return parseFloat(strValue)
    } else {
        return defaultValue
    }
}

function fulfillProjectCostRecords(prj, prjCosts){
    //TODO 合并分贝通数据
    const prjCostMap = new Map();

    // 构建项目编号到进度记录数组的映射
    // prjCosts.forEach(item => {
    //     prjCostMap.set(item["项目编号"],item);
    // });
    //
    // prj.forEach(item => {
    //     const prjCost = prjCostMap.get(item["项目编号"]);
    //     if (prjCost ) {
    //         item["进度完成情况"] = currentState;
    //         item["进度完成情况"] = '未知';
    //     }
    // });

    return prj;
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
            dbtRecordMap.set(dbtRecords[i].fields["项目编号"], dbtRecords[i])
        }
    }

    for (let i in comingRecords) {
        // console.log(records[i], oldMap.get(records[i]["项目编号"]))
        if (dbtRecordMap.has(comingRecords[i]["项目编号"])) {
            updateRecords.push({id: dbtRecordMap.get(comingRecords[i]["项目编号"]).id, record: comingRecords[i]})
        } else {
            addingRecords.push(comingRecords[i])
        }

        comingRecordSet.add(comingRecords[i]["项目编号"])
    }

    // 标记待删除的数据
    for (let i in dbtRecords) {
        if (!comingRecordSet.has(dbtRecords[i].fields["项目编号"])) {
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

//0. 常量或配置定义
const milestones = ['M1','M2','M3','M4','M5']


// const sheet = Application.Selection.GetActiveSheet()
const sheet1 = getSheetByName('项目管理数据表')
const sheet3 = getSheetByName('慧人天项目表（线下导入）')
const sheet4 = getSheetByName('慧人天报工表（线下导入）')

//2. 获取数据
//2.1 获取token
let ak = getPsAccessToken()

//2.2 获取项目信息
let records = getProjectRecords(ak)

//2.3 获取项目进度数据
let  progressRecords = getProjectProgressRecords(ak)

records = fulfillmentProgressRecords(records, progressRecords)

//2.4 获取慧人天数据
records = fulfillProjectWorkdaySummary(records, sheet3, sheet4)

//2.5 获取分贝通数据
let fbtAk = getFbtAccessToken()
let  costRecords = getProjectCostRecords(fbtAk)
records = fulfillProjectCostRecords(records, costRecords)

//3. 更新数据
updateDbtRecords(sheet1, records)
