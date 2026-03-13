这是一份已经整理好的 Railway 上线包。

里面只保留了空勤组环统计系统上线需要的最小文件。

你后续如果要上传到 GitHub 或直接打包发我继续处理，就用这个文件夹，不要再用整个 New project。

核心文件：

1. crew_collection_app.py
2. requirements.txt
3. Procfile
4. railway.toml
5. crew_collection.db
6. templates/
7. static/

部署平台：

- Railway

部署前一定要在 Railway 里加环境变量：

CREW_RUNTIME_DIR=/data
