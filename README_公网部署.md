# 空勤组环统计 公网部署说明

## 结论

这套系统现在已经可以按标准 Python Web 服务部署到公网。

推荐方式：

1. `Railway`
2. `Render`

原因：

- 都可以给固定公网网址
- 不再依赖本机开机
- 部门直接访问同一个网址，填写后你实时汇总

## 当前代码已支持

1. `gunicorn` 启动
2. 读取平台分配的 `PORT`
3. 反向代理下正确识别 `https`
4. 通过环境变量指定数据库持久化目录

## 必配环境变量

### `CREW_RUNTIME_DIR`

用于放 `crew_collection.db`，避免平台重启后丢数据。

示例：

- Railway Volume: `/data`
- Render Disk: `/var/data/crew-collection`

### 可选：`PUBLIC_BASE_URL`

一般不需要。

如果平台反向代理下域名识别异常，可手工指定：

```text
https://你的公网域名
```

## 启动方式

项目已内置：

- `requirements.txt`
- `Procfile`

启动命令：

```bash
gunicorn -w 2 -b 0.0.0.0:$PORT crew_collection_app:app
```

## Railway 部署要点

1. 新建项目并连接代码
2. 挂一个 Volume
3. 设置环境变量：
   - `CREW_RUNTIME_DIR=/data`
4. 部署完成后，会得到一个固定公网网址

官方文档：

- Railway Volumes: https://docs.railway.com/reference/volumes
- Railway Public Networking: https://docs.railway.com/reference/public-networking

## Render 部署要点

1. 新建 Python Web Service
2. Build Command:

```bash
pip install -r requirements.txt
```

3. Start Command:

```bash
gunicorn -w 2 -b 0.0.0.0:$PORT crew_collection_app:app
```

4. 挂 Persistent Disk
5. 设置环境变量：
   - `CREW_RUNTIME_DIR=/var/data/crew-collection`

官方文档：

- Render Python: https://render.com/docs/deploy-flask
- Render Disks: https://render.com/docs/disks

## 部署后使用

1. 打开公网首页
2. 导入 `S26.xlsx`
3. 把公网首页发给三个部门
4. 各部门在首页点自己的“进入填写”按钮
5. 你在汇总后台实时查看结果

## 说明

如果继续用 SQLite，这套系统建议始终单实例运行，不要开多副本。
