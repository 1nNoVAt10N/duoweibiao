import express from 'express'
import { getProjectRecords } from "./playground/project_payment"
import { updateDbtRecords } from "./playground/project_payment2"
import { in3login } from "./playground/in3Login"
import {getPsAccessToken} from "./playground/project_management_data"
import {getProjectRecords2,getProjectProgressRecords,updateDbtRecords2,fulfillmentProgressRecords} from "./playground/sync_i_program"
import { syncRecords } from './playground/kkk'
import { getPendingUploadRecords, updateRecordsBatch } from './playground/update_i_program'
import { syncProjectTasks } from './playground/project_tasks'
const app = express()
const port = 3000

// parse json body
app.use(express.json())

//把 public 文件夹作为静态资源目录，浏览器可以直接访问该目录下的文件（比如 public/index.html
app.use(express.static('public'))


//项目回款表同步与更新
app.post('/project_payment',async (req, res) => {
    const { APP_TOKEN, PERSONAL_BASE_TOKEN,LOGIN_TABLE_ID, TABLE_ID } = req.body;
    if (!APP_TOKEN || !PERSONAL_BASE_TOKEN || !LOGIN_TABLE_ID) {
        return res.status(400).json({ error: 'APP_TOKEN, PERSONAL_BASE_TOKEN, and TABLE_ID are required' });
    }

    const ak = await getPsAccessToken(APP_TOKEN, PERSONAL_BASE_TOKEN, LOGIN_TABLE_ID)
    console.log(ak)
    const records = await getProjectRecords(ak.fields['AK'],APP_TOKEN, PERSONAL_BASE_TOKEN, TABLE_ID);
    console.log(records)
    await updateDbtRecords(records,APP_TOKEN, PERSONAL_BASE_TOKEN, TABLE_ID)
    res.send('success!!!')
});
// http trigger



app.get('/', async (req, res) => {
  res.send('hello world')
});
//登录
app.post('/in3login', async (req, res) =>{
  const { APP_TOKEN, PERSONAL_BASE_TOKEN, LOGIN_TABLE_ID } = req.body;
  console.log(req.body)
  if (!APP_TOKEN || !PERSONAL_BASE_TOKEN || !LOGIN_TABLE_ID) {
      return res.status(400).json({ error: 'APP_TOKEN, PERSONAL_BASE_TOKEN, and TABLE_ID are required' });
  }
  await in3login(APP_TOKEN, PERSONAL_BASE_TOKEN, LOGIN_TABLE_ID)
  res.json({ message: '登录成功' })
});


//同步i项目信息
app.post('/sync_i_program', async (req, res) => {
  try {
    const { APP_TOKEN, PERSONAL_BASE_TOKEN,LOGIN_TABLE_ID, TABLE_ID } = req.body;
    if (!APP_TOKEN || !PERSONAL_BASE_TOKEN || !TABLE_ID) {
        return res.status(400).json({ error: 'APP_TOKEN, PERSONAL_BASE_TOKEN, and TABLE_ID are required' });
    }

    const ak = await getPsAccessToken(APP_TOKEN, PERSONAL_BASE_TOKEN, LOGIN_TABLE_ID)

    // 一定要 await，获取实际数组
    let records = await getProjectRecords2(ak)
    console.log('获取项目记录成功 ✅')

    const projectProgressRecords = await getProjectProgressRecords(ak)
    console.log('获取项目进度记录成功 ✅')

    // ⚠️ 必须加 await
    records = await fulfillmentProgressRecords(records, projectProgressRecords)

    // 同步飞书表
    await updateDbtRecords2(records,APP_TOKEN, PERSONAL_BASE_TOKEN, TABLE_ID)

    // console.log(records)
    res.send('同步完成 ✅')
  } catch (err) {
    console.error(err)
    res.status(500).send(err.message)
  }
});
//监听i项目
app.post('/sync_project_records', async (req, res) => {
  try {
    const { APP_TOKEN, PERSONAL_BASE_TOKEN, LOGIN_TABLE_ID,TABLE_ID1,TABLE_ID2 } = req.body;
    if (!APP_TOKEN || !PERSONAL_BASE_TOKEN || !LOGIN_TABLE_ID) {
        return res.status(400).json({ error: 'APP_TOKEN, PERSONAL_BASE_TOKEN, and TABLE_ID are required' });
    }

    const result = await syncRecords(APP_TOKEN, PERSONAL_BASE_TOKEN, TABLE_ID1,TABLE_ID2)
    res.json({
      message: '同步成功 ✅',
      updated: result.updated,
      created: result.created
    })
  } catch (err: any) {
    console.error('同步失败:', err)
    res.status(500).json({ message: err.message })
  }
})
//更新i项目
app.post('/update_i_program', async (req, res) =>{
  const { APP_TOKEN, PERSONAL_BASE_TOKEN, LOGIN_TABLE_ID,TABLE_ID} = req.body;
  if (!APP_TOKEN || !PERSONAL_BASE_TOKEN || !TABLE_ID) {
      return res.status(400).json({ error: 'APP_TOKEN, PERSONAL_BASE_TOKEN, and TABLE_ID are required' });
  }

  const records = await getPendingUploadRecords(APP_TOKEN, PERSONAL_BASE_TOKEN, TABLE_ID);
  console.log(records);
  const ak = await getPsAccessToken(APP_TOKEN, PERSONAL_BASE_TOKEN, LOGIN_TABLE_ID);
  console.log(ak);
  const updatedRecords = await updateRecordsBatch(ak, records);
  res.json({ message: '更新完成', records: updatedRecords })
})

// 同步项目任务
app.post('/sync_project_tasks', async (req, res) => {
  try {
    const { APP_TOKEN, PERSONAL_BASE_TOKEN, LOGIN_TABLE_ID, TASK_TABLE_ID } = req.body;
    if (!APP_TOKEN || !PERSONAL_BASE_TOKEN || !LOGIN_TABLE_ID || !TASK_TABLE_ID) {
      return res.status(400).json({ error: 'APP_TOKEN, PERSONAL_BASE_TOKEN, LOGIN_TABLE_ID, and TASK_TABLE_ID are required' });
    }

    const result = await syncProjectTasks(APP_TOKEN, PERSONAL_BASE_TOKEN, LOGIN_TABLE_ID, TASK_TABLE_ID);
    res.json({
      message: '同步项目任务成功 ✅',
      created: result.created,
      updated: result.updated,
      deleted: result.deleted
    });
  } catch (err: any) {
    //console.error('同步项目任务失败:', err);
    res.status(500).json({ message: err.message });
  }
});

app.listen(port, () => {
  // Code.....
  console.log('Listening on port: ' + port)
})