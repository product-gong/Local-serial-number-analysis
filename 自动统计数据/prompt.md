请用 Python 写一个脚本，满足以下要求：
1. 读取本地一个 Excel（两个 Sheet：识别次数、识别明细）。
2. 根据 process_step_org 前缀把设备分成 8 类（光猫、主光猫…电视软终端）。
3. 按“设备”和“全体”两级粒度，统计：
   • 识别次数分布（1/2/3/≥4 次占比、平均次数）
   • 平均识别耗时（毫秒转秒）
   • 三个指定模型（Doubao-1.5-vision-lite、Doubao-1.5-vision-pro、qwen-vl-max-2025-04-08、qwen-vl-max）的平均耗时
4. 输出耗时>8 s 或 识别次数>10 的异常 apply_id 列表
5. 把结果写到同目录 Excel：识别统计日报_YYYYMMDD.xlsx（四个 Sheet）
6. 脚本通过命令行参数 -i 指定输入文件，无额外第三方依赖（仅用 pandas、openpyxl 标准库）
7. 代码带中文注释，异常处理完整。