# User Position Inspector

重点用户职务信息巡检工具

## 功能

根据Excel表格中的网址自动爬取用户职务信息，并与表格中记录的信息进行比对。

## 适用场景

- 政府部门人员职务信息定期核对
- 企事业单位领导职务信息更新检查
- 重点保障用户信息的准确性验证

## 安装使用

### 作为 OpenClaw Skill 安装

1. 下载 `user-position-inspector.skill` 文件
2. 放置到 OpenClaw skills 目录
3. 直接使用

### 独立运行

```bash
python3 scripts/inspector.py <excel文件路径> [输出文件路径]
```

## 支持的网站

- 广东人大 (www.gdpc.gov.cn)
- 省政协委员会 (www.gdszx.gov.cn)
- 省人民政府 (www.gd.gov.cn)
- 省委统战部 (www.gdtzb.gov.cn)
- 省教育厅 (edu.gd.gov.cn)
- 广州市政府 (www.gz.gov.cn)
- 深圳市政府 (www.sz.gov.cn)

## 许可证

MIT
