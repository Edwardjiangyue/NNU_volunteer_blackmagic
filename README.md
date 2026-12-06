# 南京师范大学抢志愿脚本

这个脚本用来：复制表单链接后，自动打开浏览器，并按 `configs.yaml` 里的内容填写文本框。  
单选框、多选框、验证码和最终提交需要手动完成。

## 使用方法

1. 安装依赖：
```bash
pip install selenium pyperclip pyyaml
```

2. 安装与 Chrome 版本一致的 ChromeDriver。

3. 在脚本同目录创建 `configs.yaml`，例如：
```yaml
姓名: 张三
手机号: 13800138000
邮箱: example@xxx.com
公司名称: 测试公司
性别: 男
```

4. 运行脚本：
```bash
python 抢志愿脚本.py
```

5. 复制QQ群里包含表单链接（支持 `jsj.top`、`jsjform`、`wjx.cn`）的整段消息，脚本会自动识别表单链接并打开表单。

6. 检查自动填写内容，手动补充选项、验证码等，然后自己点击提交。  
完成后按 `Esc` 关闭浏览器。

## 填写规则

- 配置里的关键词和表单字段标题会做模糊匹配，比如“手机号”可匹配“联系电话”。
- 脚本只自动填写文本框。
- 单选框、多选框、下拉框、隐私条款需要手动操作。

## 注意事项

- 运行前先关闭 Chrome，避免端口冲突。
- ChromeDriver 版本要和 Chrome 一致。
- `configs.yaml` 必须是 UTF-8 编码，YAML 格式不能写错。
- 如果表单结构变了，需要改脚本里的 XPath。
- 只建议用于个人学习和测试，不要违规刷表或虚假填报。

## 配置 ChromeDriver
1. 查看 Chrome 浏览器版本（设置 → 关于 Chrome）
2. 下载对应版本的 ChromeDriver：[ChromeDriver 官网](https://sites.google.com/chromium.org/driver/)
3. 解压后将 `chromedriver.exe`（Windows）/ `chromedriver`（Mac/Linux）放入 Python 安装目录，或添加到系统环境变量

## 常见问题

- 复制链接没反应：检查是否安装了 `pyperclip`，链接是否以 `https://` 开头。
- 填不进去/定位失败：检查 ChromeDriver 版本、表单平台是否支持，必要时改 XPath。
- 配置不生效：检查文件名是否为 `configs.yaml`、编码是否为 UTF-8、YAML 格式是否正确。
- 浏览器版本和驱动版本不一致：建议关闭浏览器自动更新，避免需要一直手动更新驱动版本


## 📄 许可证
本项目仅供学习使用，遵循 MIT 许可证。使用时请遵守相关平台的用户协议，切勿用于商业或违规场景。
---

如果觉得有用，欢迎 Star 🌟 支持！如有问题或优化建议，可提交 Issue 或 Pull Request~
笃学敏行，正德厚生
