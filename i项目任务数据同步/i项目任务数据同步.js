function getSheetByName(name) {
    const sheets = Application.Sheet.GetSheets();
    for (let i = 0; i < sheets.length; i++) {
        if (sheets[i].name === name) {
            return sheets[i]
        }
    }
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

function fetchDbtRecords(sheet, filter) {
    let all = []
    let offset = null;

    while (all.length === 0 || offset) {
        let records = Application.Record.GetRecords({
            SheetId: sheet.id,
            Offset: offset,
            Filter: filter
        })
        offset = records.offset
        if (records && records.records) {
            all = all.concat(records.records)
        } else {
            break
        }
    }
    console.log(all.length)
    return all
}


function getPsAccessToken() {
    let sheet = getSheetByName("系统设置")
    let records = fetchDbtRecords( sheet, {
        "mode": "AND",
        "criteria": [
            {
                "field": "系统编码",
                "op": "Equals",
                "values": ["IN3"]
            }
        ]
    })

    if (records.length !== 1) {
        throw "系统编码为IN3的记录数量有误"
    }


    let lastLoginDate = records[0].fields['AK日期']
    // 如果上一次登录日期为空，或者登录日期在2个小时之前，则需要重新登录
    if (lastLoginDate === undefined ||
        records[0].fields['AK'] === undefined ||
        records[0].fields['USER_ID'] === undefined ||
        new Date(lastLoginDate).getTime() < new Date().getTime() - 2 * 60 * 60 * 1000) {
        throw new Error("需要重新登录")
    }

    return records[0]
}


function ensureFieldsExist(sheet, requiredFields) {
    // 获取当前表已有的字段名
    let currentFields = Application.Field.GetFields(sheet.id); 
    let currentFieldNames = []
    for (let i = 0; i < currentFields.length; i++) {
        currentFieldNames.push(currentFields[i].name);
    }
    console.log(currentFields);
    console.log("当前表已有字段：", currentFieldNames);
    let newFields = [];

    for (let i = 0; i < requiredFields.length; i++) {
        const fieldName = requiredFields[i];
        if (!currentFieldNames.includes(fieldName)) {
            let fieldType = "MultiLineText"; // 默认给文本型

            // 根据名字做简单类型推断
            if (fieldName.includes("日期")) {
                fieldType = "Date";
                newFields.push({
                    name: fieldName,
                    type: fieldType
                });
            } else if (fieldName.includes("人天") || fieldName.includes("进度")) {
                fieldType = "Number";
                newFields.push({
                    name: fieldName,
                    type: fieldType
                });
            }
            else if (fieldName === "任务状态"){
                fieldType = "MultipleSelect";
                newFields.push({
                    name: fieldName,
                    type: fieldType,
                    items:[{value:"未开始"},{value:"进行中"},{value:"已完成"}]
                });
            }
            else if (fieldName === "逾期状态"){
                fieldType = "MultipleSelect";
                newFields.push({
                    name: fieldName,
                    type: fieldType,
                    items:[{value:"未逾期"},{value:"逾期"}]
                });
            }
            else if (fieldName === "任务优先级"){
                fieldType = "MultipleSelect";
                newFields.push({
                    name: fieldName,
                    type: fieldType,
                    items:[{value:"最高"},{value:"高"},{value:"中"},{value:"低"},{value:"最低"}]
                });
            }
            else{
                newFields.push({
                    name: fieldName,
                    type: fieldType
                });
            }


        } else {
            console.log(`字段已存在，无需新增: ${fieldName}`);
        }
    }

    if (newFields.length > 0) {
        Application.Field.CreateFields({
            SheetId: sheet.id,
            Fields: newFields
        });
        //console.log("已新增字段: " + newFields.map(f => `${f.name}(${f.type})`).join(", "));
    } else {
        console.log("所有必需字段都已存在，无需新增。");
    }
}



function getProjectCalendarRecords(ak) {
    const apiParams = {
        server: ak.fields['接口地址'],
        tenant_id: ak.fields['租户ID'],
        tenant_code: ak.fields['租户CODE'],
        user_id: ak.fields['USER_ID']
    };

    let urlTemplate =
        '{server}/service/mom/ps/v2/api/tenants/{tenant_id}/ld/nprj/project-calendar/page';

    let url = replacePlaceholder(urlTemplate, apiParams);

    let allRecords = [];
    let page = 1;
    let size = 100;

    while (true) {
        const resp = HTTP.post(
            url,
            {
                "page": page,
                "size": size,
                "sort": []
            },
            {
                timeout: 5000,
                headers: {
                    'Accept': 'application/json',
                    'Content-Type': 'application/json',
                    'T-Code': ak.fields['租户CODE'],
                    'Authorization': 'Bearer ' + ak.fields['AK']
                }
            });

        if (resp.status !== 200) {
            //console.log(resp.text());
            throw new Error("fetch err! status is " + resp.status);
        }

        const jsonResp = resp.json();
        console.log("当前页：" + page);

        if (!jsonResp || !jsonResp.content || jsonResp.content.length === 0) {
            break; // 没有数据就结束
        }

        allRecords = allRecords.concat(jsonResp.content);
        page++;
    }

    console.log("总数据条数：" + allRecords.length);
    return allRecords;
}

const requiredFields = ["项目编号","项目名称","项目标签","项目经理","子项目编号","子项目名称","子项目标签","任务类型","任务名称","任务状态","任务优先级","逾期状态","任务负责人","任务负责人部门","任务经办人","任务经办人部门","计划开始日期","计划完成日期","实际开始日期","实际完成日期","计划人天","实际人天","任务进度","任务id"];
function mapTaskStatus(apiStatus) {
    // I=进行中, P=未开始, C=已完;
    switch ((apiStatus || "").toUpperCase()) {
        case "I":
            return ["进行中"];
        case "P":
            return ["未开始"];
        case "C":
            return ["已完成"];
        default:
            return [];
    }
}

function mapOverdueStatus(apiValue) {
    // "是"=逾期, "否"=未逾期
    if (apiValue === "是") {
        return ["已逾期"];
    } else if (apiValue === "否") {
        return ["未逾期"];
    }
    return [];
}

function mapTaskPriority(apiValue) {
    if (apiValue === "SERIOUS_LEVEL"){
        return ["最高"];
    }
    else if (apiValue === "HIGH_LEVEL"){
        return ["高"];
    }
    else if (apiValue === "MIDDLE_LEVEL"){
        return ["中"];
    }
    else if (apiValue === "LOW_LEVEL"){
        return ["低"];
    }
    else if (apiValue === "NONE_LEVEL"){
        return ["最低"];
    }
    return [];
}

function syncProjectTasksToSheet(records) {
    let sheet = getSheetByName("项目任务数据表");
    if (!sheet) {
        throw new Error("找不到名为 项目任务数据表 的工作表");
    }

    ensureFieldsExist(sheet, requiredFields);

    // 1. 取出现有记录
    let existingRecords = fetchDbtRecords(sheet, null);
    console.log("现有记录总数：" + existingRecords.length);

    // 用 act_id 做唯一标识
    let existingMap = new Map();
    for (let r of existingRecords) {
        let actId = (r.fields["任务id"] || "").toString().trim();
        if (actId) {
            existingMap.set(actId, r);
        }
    }

    let toCreate = [];
    let toUpdate = [];
    let comingSet = new Set();

    // 2. 处理 API 传入的新数据
    for (let r of records) {
        let actId = (r.act_id || "").toString().trim();
        if (!actId) {
            console.warn("API 记录缺少 act_id，跳过：", r);
            continue;
        }
        comingSet.add(actId);

        let mapped = {
            "项目编号": r.project_no || "",
            "项目名称": r.project_name || "",
            "项目标签": r.project_label_str || "",
            "项目经理": r.pm_user_name || "",
            "子项目编号": r.wbse_no || "",
            "子项目名称": r.wbse_name || "",
            "子项目标签": r.label_list_str || "",
            "任务类型": r.act_type || "",
            "任务名称": r.act_name || "",
            "任务状态": mapTaskStatus(r.status),
            "任务优先级": mapTaskPriority(r.importance) || "",
            "逾期状态": mapOverdueStatus(r.overdue_status),
            "任务负责人": r.act_owner_name || "",
            "任务负责人部门": r.act_owner_org_name || "",
            "任务经办人": r.operator_name || "",
            "任务经办人部门": r.operator_org_name || "",
            "计划开始日期": r.planned_start_date || "",
            "计划完成日期": r.planned_finish_date || "",
            "实际开始日期": r.actual_start_date || "",
            "实际完成日期": r.actual_finish_date || "",
            "计划人天": r.planned_man_hour || "",
            "实际人天": r.actual_man_hour || "",
            "任务进度": r.act_progress || "",
            "任务id": actId
        };

        if (existingMap.has(actId)) {
            // 已存在 → 更新
            toUpdate.push({
                id: existingMap.get(actId).id,
                fields: mapped
            });
        } else {
            // 不存在 → 新增
            toCreate.push({ fields: mapped });
        }
    }

    // 3. 找出要删除的
    let toDelete = [];
    for (let r of existingRecords) {
        let actId = (r.fields["任务id"] || "").toString().trim();
        if (actId && !comingSet.has(actId)) {
            toDelete.push(r.id);
        }
    }

    console.log(`准备新增 ${toCreate.length} 条，更新 ${toUpdate.length} 条，删除 ${toDelete.length} 条`);

    // 4. 批量新增
    const batchSize = 100;
    for (let i = 0; i < toCreate.length; i += batchSize) {
        let batch = toCreate.slice(i, i + batchSize);
        Application.Record.CreateRecords({
            SheetId: sheet.id,
            Records: batch
        });
        console.log(`已新增 ${Math.min(i + batch.length, toCreate.length)} / ${toCreate.length}`);
    }

    // 5. 批量更新
    for (let i = 0; i < toUpdate.length; i += batchSize) {
        let batch = toUpdate.slice(i, i + batchSize);
        Application.Record.UpdateRecords({
            SheetId: sheet.id,
            Records: batch
        });
        console.log(`已更新 ${Math.min(i + batch.length, toUpdate.length)} / ${toUpdate.length}`);
    }

    // 6. 批量删除
    for (let i = 0; i < toDelete.length; i += batchSize) {
        let batch = toDelete.slice(i, i + batchSize);
        Application.Record.DeleteRecords({
            SheetId: sheet.id,
            RecordIds: batch
        });
        console.log(`已删除 ${Math.min(i + batch.length, toDelete.length)} / ${toDelete.length}`);
    }

    console.log("同步完成。");
}




let ak = getPsAccessToken()
console.log(ak)
let projectCalendarRecords = getProjectCalendarRecords(ak)
console.log(projectCalendarRecords)

syncProjectTasksToSheet(projectCalendarRecords)