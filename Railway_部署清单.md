# Railway 部署清单

## 结论

这套系统现在已经具备上 Railway 的代码条件。

你真正上线时，需要准备的只有：

1. 一个 GitHub 仓库
2. 一个 Railway 账号
3. 一个持久化 Volume

上线后，你会得到一个固定公网网址。  
这个网址就是以后发给三个部门用的入口。

---

## 一、项目里已经准备好的文件

- [requirements.txt](/Users/amanda/Documents/New project/requirements.txt)
- [Procfile](/Users/amanda/Documents/New project/Procfile)
- [railway.toml](/Users/amanda/Documents/New project/railway.toml)
- [README_公网部署.md](/Users/amanda/Documents/New project/README_公网部署.md)

程序也已经支持：

- `PORT`
- `gunicorn`
- `https` 反向代理识别
- `CREW_RUNTIME_DIR` 数据库存储目录
- 健康检查路由：`/healthz`

---

## 二、上线前要准备什么

### 1. 把项目放到 GitHub

建议至少包含这些文件：

- `crew_collection_app.py`
- `templates/`
- `static/`
- `crew_collection.db`
- `requirements.txt`
- `Procfile`
- `railway.toml`

### 2. Railway 新建项目

在 Railway 里：

1. `New Project`
2. 选择 `Deploy from GitHub repo`
3. 选中这个项目仓库

---

## 三、Railway 里必须配置的东西

### 1. 挂一个 Volume

用途：

- 保存 `crew_collection.db`
- 避免重启后数据丢失

建议挂载路径：

```text
/data
```

### 2. 设置环境变量

添加：

```text
CREW_RUNTIME_DIR=/data
```

可选：

```text
PUBLIC_BASE_URL=https://你的Railway域名
```

一般不配也可以，系统会自动用当前访问域名生成部门链接。

---

## 四、Railway 启动逻辑

当前项目已固定为：

```text
gunicorn -w 2 -b 0.0.0.0:$PORT crew_collection_app:app
```

健康检查：

```text
/healthz
```

---

## 五、部署完成后怎么验证

部署成功后，按这个顺序检查：

1. 打开首页
2. 看首页是否正常显示“空勤组环统计”
3. 导入 `S26.xlsx`
4. 检查首页是否显示 3 个部门“进入填写”按钮
5. 分别点击或打开：
   - `/d/pilot?plan=S26`
   - `/d/cabin?plan=S26`
   - `/d/security?plan=S26`
6. 打开：
   - `/admin?plan=S26`
7. 打开：
   - `/healthz`

如果都正常，就可以正式发给部门。

---

## 六、上线后的使用方式

### 你这边

1. 打开首页
2. 导入计划
3. 把公网首页发给 3 个部门
4. 在汇总后台实时看结果

### 各部门

1. 打开同一个公网首页
2. 点击自己部门的“进入填写”
3. 直接在线保存

---

## 七、注意事项

### 1. 当前数据库仍是 SQLite

所以建议：

- 单实例运行
- 不要开多个副本

### 2. 不再使用临时隧道

后续目标是：

- 不再用 localhost.run
- 不再用 cloudflared 临时地址
- 不再依赖你电脑开机

### 3. Railway 是主方案

当前项目固定公网方案是：

- `Railway`

如果后续真要换平台，必须先确认不会影响 SQLite 持久化和固定公网链接。
