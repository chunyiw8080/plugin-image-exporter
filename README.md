# plugin-image-exporter

从 URL 清单下载插件包，或读取挂载目录中的插件包，提取 `manifest.yaml` 的 `spec.relatedImages`，将镜像清单导出为 Excel。

Excel 包含 `extension name`、`package name`、`image` 三列，每行一个镜像。一个插件有多个镜像时，前两列按镜像数量合并；`extension name` 留空供手动填写。另有“处理结果”工作表记录成功、失败和错误信息。

前台运行实时输出进度；任务结束后自动删除容器，Excel 保留在宿主机。输入文件和插件目录以只读方式挂载。

镜像地址：`ghcr.io/chunyiw8080/plugin-image-exporter:<Git提交SHA前八位>-<架构>`，例如 `ac87ab01-amd64`、`ac87ab01-arm64`。下面将 `COMMIT_SHA8` 替换为已构建提交的前八位，按宿主机选择 `amd64` 或 `arm64`。

## 准备输入和输出

在当前目录创建 `urls.txt`，每行一个完整的 HTTP(S) 下载 URL，保留签名查询参数。支持空行和 `#` 注释，不使用 Markdown 链接格式。例如：

```text
https://files.example.com/plugins/example.amd64.v1.0.0.tgz?token=example
```

目录模式将插件包放在当前目录的 `packages/` 中，递归读取 `.tgz` 和 `.tar.gz` 文件。

```bash
mkdir -p output
export IMAGE='ghcr.io/chunyiw8080/plugin-image-exporter:COMMIT_SHA8-arm64'
```

所有输出均写到宿主机当前目录的 `output/` 中，同名 Excel 会被替换。

## Apple Container

从 `urls.txt` 下载并解析：

```bash
container run --rm \
  -v "$PWD/urls.txt:/input/urls.txt:ro" \
  -v "$PWD/output:/output" \
  "$IMAGE" \
  --urls /input/urls.txt \
  --output /output/from-urls.xlsx
```

直接解析挂载目录：

```bash
container run --rm \
  -v "$PWD/packages:/packages:ro" \
  -v "$PWD/output:/output" \
  "$IMAGE" \
  --packages /packages \
  --output /output/from-directory.xlsx
```

## Docker

从 `urls.txt` 下载并解析：

```bash
docker run --rm \
  -v "$PWD/urls.txt:/input/urls.txt:ro" \
  -v "$PWD/output:/output" \
  "$IMAGE" \
  --urls /input/urls.txt \
  --output /output/from-urls.xlsx
```

直接解析挂载目录：

```bash
docker run --rm \
  -v "$PWD/packages:/packages:ro" \
  -v "$PWD/output:/output" \
  "$IMAGE" \
  --packages /packages \
  --output /output/from-directory.xlsx
```

## Podman

从 `urls.txt` 下载并解析：

```bash
podman run --rm --userns=keep-id \
  -v "$PWD/urls.txt:/input/urls.txt:ro,Z" \
  -v "$PWD/output:/output:Z" \
  "$IMAGE" \
  --urls /input/urls.txt \
  --output /output/from-urls.xlsx
```

直接解析挂载目录：

```bash
podman run --rm --userns=keep-id \
  -v "$PWD/packages:/packages:ro,Z" \
  -v "$PWD/output:/output:Z" \
  "$IMAGE" \
  --packages /packages \
  --output /output/from-directory.xlsx
```

Podman 示例使用 `--userns=keep-id` 保持宿主机用户的输出目录权限；`:Z` 用于启用 SELinux 的 Linux 主机。macOS/Windows 使用 Podman machine 时，输入和输出路径需能被 machine 访问。

三种运行时都可以在 `run` 后添加 `-d` 后台执行。两类输入也可同时挂载，并同时传入 `--urls` 和 `--packages`。
