import express from 'express'
import { BaseClient } from '@lark-base-open/node-sdk'

const app = express()

// 移除硬编码的常量

/**
 * 获取表格所有记录（不分页）
 */
async function fetchAllRecords(tableId: string, client: BaseClient) {
  let all: any[] = []
  let pageToken: string | undefined = undefined
  do {
    const resp = await client.base.appTableRecord.list({
      path: { table_id: tableId },
      params: {
        page_size: 100,
        page_token: pageToken
      }
    })
  
    const records = resp?.data?.items || []
    // console.log(records)
    all = all.concat(records)  // 拼接到 all
    pageToken = resp?.data?.page_token  // 下页 token
  } while (pageToken)
  return all
}
/**
 * 同步记录
 */
// 判断两个记录字段是否相同（忽略 上传状态）
function isSameRecord(src: any, tgt: any): boolean {
  const srcFields = { ...src.fields };
  const tgtFields = { ...tgt.fields };

  delete srcFields['上传状态'];
  delete srcFields['上传错误信息'];

  delete tgtFields['上传状态'];
  delete tgtFields['上传错误信息'];

  return JSON.stringify(srcFields) === JSON.stringify(tgtFields);
}

export async function syncRecords(APP_TOKEN: string, PERSONAL_BASE_TOKEN: string, TABLEID1: string, TABLEID2: string) {
  const client = new BaseClient({
    appToken: APP_TOKEN,
    personalBaseToken: PERSONAL_BASE_TOKEN,
  });

  // 1️⃣ 获取源表记录
  const sourceRecords = await fetchAllRecords(TABLEID1, client);
  console.log(`源表记录数量: ${sourceRecords.length}`);

  // 2️⃣ 获取目标表记录
  const targetRecords = await fetchAllRecords(TABLEID2, client);
  console.log(`目标表记录数量: ${targetRecords.length}`);

  // 3️⃣ 构建目标表映射
  const targetMap = new Map<string, any>();
  for (let record of targetRecords) {
    const key = record.fields['项目编号'];
    if (key) {
      targetMap.set(key, record);
    }
  }

  // 4️⃣ 分析新增 / 更新
  const addingRecords: any[] = [];
  const updateRecords: any[] = [];

  for (const rec of sourceRecords) {
    const projectNo = rec.fields['项目编号'];
    if (!projectNo) continue;

    if (targetMap.has(projectNo)) {
      const targetRec = targetMap.get(projectNo);

      if (!isSameRecord(rec, targetRec)) {
        // 只有有差异时才更新
        updateRecords.push({
          record_id: targetRec.record_id,
          fields: {
            ...rec.fields,
            上传状态: '未上传',
          },
        });
      }
    } else {
      // 不存在 → 新增
      addingRecords.push({
        fields: {
          ...rec.fields,
          上传状态: '未上传',
        },
      });
    }
  }

  console.log("待更新", updateRecords.length, "条");
  console.log("待新增", addingRecords.length, "条");
  console.log(updateRecords)
  // 5️⃣ 批量更新
  if (updateRecords.length > 0) {
    for (const chunk of chunkArray(updateRecords, 500)) {
      const resp = await client.base.appTableRecord.batchUpdate({
        path: { table_id: TABLEID2 },
        data: { records: chunk },
      });
      console.log("batchUpdate 返回:", resp);
    }
  }

  // 6️⃣ 批量新增
  if (addingRecords.length > 0) {
    for (const chunk of chunkArray(addingRecords, 500)) {
      const resp = await client.base.appTableRecord.batchCreate({
        path: { table_id: TABLEID2 },
        data: { records: chunk },
      });
      console.log("batchCreate 返回:", resp);
    }
  }

  console.log(`同步完成：更新 ${updateRecords.length} 条，新增 ${addingRecords.length} 条`);
  return { updated: updateRecords.length, created: addingRecords.length };
}


// 工具函数：把数组拆分成固定大小的块
function chunkArray<T>(arr: T[], size: number): T[][] {
  const result: T[][] = [];
  for (let i = 0; i < arr.length; i += size) {
    result.push(arr.slice(i, i + size));
  }
  return result;
}
