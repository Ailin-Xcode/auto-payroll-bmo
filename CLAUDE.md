# BMO Payroll Automation - Claude Project Documentation

## 项目概述

**项目名称：** BMO 银行 EFT 工资自动填写工具

**项目目的：** 自动化从 Excel 文件读取员工工资数据，并填写到 BMO 银行网页的 EFT（电子资金转账）付款模板中

**使用场景：**
- 用户需要定期为多名员工发放工资
- BMO 网页已有员工列表，需要逐个填写金额
- Excel 文件中已准备好员工姓名和对应工资金额
- 通过自动化减少手工输入错误和时间

---

## 技术架构

### 技术栈
- **Python 3.9+**
- **Selenium WebDriver** - Web自动化框架
- **pandas** - Excel文件读取
- **Chrome Remote Debugging** - 连接到已打开的Chrome浏览器

### 为什么使用 Chrome Remote Debugging？

传统方式：Selenium 自己启动一个新的浏览器实例（未登录状态）
- ❌ 需要处理登录流程
- ❌ 可能遇到验证码、2FA等问题
- ❌ 无法利用用户已有的登录状态

Chrome远程调试方式：连接到用户已打开的浏览器
- ✅ 用户手动登录后保持登录状态
- ✅ 无需处理认证流程
- ✅ 可以直接操作已打开的页面
- ✅ 更稳定可靠

---

## 实现原理

### 1. Chrome远程调试连接机制

**启动Chrome（start_chrome_debug.sh）：**
```bash
/Applications/Google\ Chrome.app/Contents/MacOS/Google\ Chrome \
  --remote-debugging-port=9222 \
  --user-data-dir="$HOME/chrome-debug-profile"
```

- `--remote-debugging-port=9222`：在9222端口开启调试接口
- `--user-data-dir`：使用独立的用户配置文件目录，避免与正常Chrome实例冲突

**Python连接到Chrome：**
```python
chrome_options = Options()
chrome_options.add_experimental_option("debuggerAddress", "127.0.0.1:9222")
driver = webdriver.Chrome(options=chrome_options)
```

这样Selenium就连接到了已打开的Chrome实例，而不是启动新的浏览器。

### 2. 页面元素定位策略

**核心挑战：** 如何通过员工姓名找到对应的金额输入框？

**BMO页面结构分析：**
- 页面URL：`https://www22.bmo.com/uieft/DEFTWeb/#/EditTemplate`
- 页面标题：Online Banking for Business - EFT Modify EFT Template
- 页面包含164个金额输入框（quickAmount0 到 quickAmount163）
- 每个员工的姓名和对应的金额输入框在同一个DOM父元素中

**定位策略（两步法）：**

**步骤1：通过XPath查找员工姓名元素**
```python
xpath = f"//*[contains(text(), '{employee_name}')]"
name_element = driver.find_element(By.XPATH, xpath)
```
- 使用 `contains(text(), ...)` 模糊匹配包含员工姓名的任何元素
- 这个方法对页面结构变化有较好的容错性

**步骤2：在父元素中查找quickAmount输入框**
```python
# 先尝试直接父元素
parent = name_element.find_element(By.XPATH, '..')
amount_input = parent.find_element(By.CSS_SELECTOR, 'input[id^="quickAmount"]')

# 如果找不到，尝试上上层父元素
parent = name_element.find_element(By.XPATH, '../..')
amount_input = parent.find_element(By.CSS_SELECTOR, 'input[id^="quickAmount"]')
```
- `..` 表示父元素
- `input[id^="quickAmount"]` 表示id以"quickAmount"开头的input元素

### 3. 已知的员工→输入框映射

通过实际测试，发现的映射关系：
```
Nazim Saima         → quickAmount0
Anthony Xiuyang Hu  → quickAmount1
Natalie Gigliotti   → quickAmount2
Rajwant Kaur Corp   → quickAmount3
Iris Jiang          → quickAmount6
Anson Liang         → quickAmount10
```

**注意：** 这些映射关系是基于当前页面状态的，如果BMO页面结构变化，映射关系可能改变。但由于我们使用动态查找策略（通过姓名查找父元素），所以即使映射关系变化，代码仍然能正常工作。

---

## 代码结构

### 主文件：bmo_payroll_auto.py

**核心类：BMOPayrollAutomation**

```python
class BMOPayrollAutomation:
    def __init__(self, excel_file="payroll.xlsx")
    def connect_to_chrome()
    def read_payroll_data()
    def fill_employee_payment(employee_name, amount)
    def process_all_employees()
    def run()
```

**关键方法说明：**

#### `connect_to_chrome()`
- 连接到远程调试端口9222的Chrome
- 创建WebDriverWait对象（等待超时10秒）
- 显示当前页面标题确认连接成功

#### `read_payroll_data()`
- 使用pandas读取payroll.xlsx
- 返回DataFrame对象
- 异常处理：文件不存在或格式错误

#### `fill_employee_payment(employee_name, amount)`
**这是核心方法，实现了动态元素定位：**

1. 使用XPath查找包含员工姓名的元素：
   ```python
   xpath = f"//*[contains(text(), '{employee_name}')]"
   name_element = self.wait.until(
       EC.presence_of_element_located((By.XPATH, xpath))
   )
   ```

2. 在父元素中查找金额输入框（两层查找策略）：
   ```python
   try:
       parent = name_element.find_element(By.XPATH, '..')
       amount_input = parent.find_element(By.CSS_SELECTOR, 'input[id^="quickAmount"]')
   except:
       parent = name_element.find_element(By.XPATH, '../..')
       amount_input = parent.find_element(By.CSS_SELECTOR, 'input[id^="quickAmount"]')
   ```

3. 清空并输入金额：
   ```python
   amount_input.clear()
   amount_input.send_keys(str(amount))
   ```

#### `process_all_employees()`
- 遍历Excel中的所有员工记录
- 依次调用fill_employee_payment()
- 统计成功/失败数量
- 记录失败的员工名单

#### `run()`
- 协调整个流程
- 用户交互：确认页面后按Enter继续
- **注意：脚本不会点击保存按钮，需要用户手动保存**

---

## Excel文件格式

**文件名：** `payroll.xlsx`

**必需的列：**
- `员工姓名` - 员工的全名（必须与BMO页面上显示的姓名完全一致）
- `工资金额` - 数字类型，支持小数点

**示例：**
```
员工姓名              工资金额
Nazim Saima          3759.22
Iris Jiang           2535.77
Natalie Gigliotti    1313.24
Anthony Xiuyang Hu    195.55
Anson Liang           385.59
Rajwant Kaur Corp    1153.02
```

**重要注意事项：**
- 员工姓名必须与BMO页面上的姓名**完全匹配**（包括大小写、空格）
- 如果姓名不匹配，XPath查找会失败
- 金额会自动转换为字符串输入

---

## 运行步骤

### 前提条件
1. 已安装Python 3.9+
2. 已安装依赖库：
   ```bash
   pip3 install selenium pandas openpyxl
   ```
3. 已安装Chrome浏览器
4. 已安装ChromeDriver（与Chrome版本匹配）

### 执行流程

**第1步：启动Chrome调试模式**
```bash
bash start_chrome_debug.sh
```
- 会打开一个新的Chrome窗口
- 控制台会显示：Chrome 已启动在调试模式
- 显示调试端口信息（ws://127.0.0.1:9222/...）

**第2步：手动登录BMO**
- 在Chrome窗口中访问BMO网站
- 完成登录流程（包括密码、验证码、2FA等）
- 导航到EFT付款模板编辑页面
- 确保页面上已显示员工列表

**第3步：运行自动化脚本**
```bash
python3 bmo_payroll_auto.py
```

**脚本执行过程：**
1. 连接到Chrome
2. 显示当前页面URL和标题
3. 等待用户确认（按Enter）
4. 读取payroll.xlsx
5. 依次处理每个员工：
   - 查找员工姓名
   - 定位金额输入框
   - 填写金额
   - 显示进度
6. 显示处理结果摘要
7. 等待用户按Enter退出

**第4步：手动保存**
- 脚本完成后，检查填写的金额是否正确
- 在浏览器中手动点击"Save"或"Save & Create Payments"按钮
- 完成付款流程

---

## 故障排除

### 问题1：无法连接到Chrome
**错误信息：** `❌ 连接失败: ...`

**解决方法：**
1. 确认Chrome调试模式正在运行：
   ```bash
   lsof -i :9222
   ```
   应该看到Chrome进程
2. 重新启动Chrome：
   ```bash
   bash start_chrome_debug.sh
   ```
3. 确认端口9222未被其他程序占用

### 问题2：找不到员工姓名
**错误信息：** `❌ 处理失败 [员工姓名]: Message: ...`

**可能原因：**
- Excel中的姓名与页面上的姓名不匹配
- 页面未加载完成
- 员工不在当前页面上

**解决方法：**
1. 检查Excel中的姓名拼写
2. 在浏览器中按F12打开开发者工具
3. 使用Ctrl+F搜索员工姓名，确认是否在页面上
4. 如果姓名格式不同，修改Excel中的姓名

### 问题3：找到员工但找不到输入框
**错误信息：** 显示"✓ 找到员工"但之后失败

**可能原因：**
- 页面结构变化
- 输入框ID命名规则改变

**调试方法：**
```python
# 在浏览器控制台运行：
document.querySelectorAll('input[id^="quickAmount"]').length
```
查看页面上有多少个quickAmount输入框

**如果页面结构改变，需要修改代码：**
1. 检查新的输入框ID模式
2. 修改 `fill_employee_payment()` 中的CSS选择器
3. 可能需要调整父元素层级（..或../..）

### 问题4：金额填写错误
**现象：** 金额显示不正确或格式异常

**检查项：**
1. Excel中的金额是否为数字类型
2. 是否包含特殊字符（如$、逗号）
3. 小数点是否正确

**修改方法：**
- 在代码中添加格式化：
  ```python
  amount_str = f"{amount:.2f}"  # 格式化为两位小数
  amount_input.send_keys(amount_str)
  ```

### 问题5：Chrome远程调试冲突
**错误信息：** Chrome启动失败或端口被占用

**解决方法：**
```bash
# 查找占用9222端口的进程
lsof -i :9222

# 结束Chrome调试实例
killall "Google Chrome"

# 重新启动
bash start_chrome_debug.sh
```

---

## 关键注意事项

### 1. 不要在脚本运行时操作浏览器
- 脚本运行过程中，避免点击页面或切换标签页
- 可能导致元素定位失败

### 2. 脚本不会自动保存
- 这是有意的设计
- 允许用户在保存前检查所有金额
- 发现错误可以手动修改后再保存

### 3. Excel文件必须在项目根目录
- 默认文件名：`payroll.xlsx`
- 如需更改，修改 `BMOPayrollAutomation(excel_file="...")`

### 4. 姓名匹配是精确的
- 使用 `contains(text(), ...)` 进行匹配
- 姓名中的空格、大小写都必须一致
- 建议直接从BMO页面复制员工姓名到Excel

### 5. 页面必须已加载员工列表
- 脚本不会搜索或添加员工
- 只会在已有列表中填写金额
- 确保所有员工都已在页面上显示

---

## 扩展和维护

### 如果BMO页面结构变化

1. **查看控制台输出：** 脚本会显示详细的错误信息
2. **使用浏览器开发者工具：**
   - F12打开
   - 检查Elements找到新的元素结构
3. **更新选择器：**
   - 修改 `fill_employee_payment()` 中的XPath或CSS选择器
4. **测试验证：**
   - 可以创建测试脚本只处理一个员工
   - 确认定位策略有效后再处理全部

### 添加新功能建议

**可能的改进：**
- 添加金额验证（检查填写的值是否正确）
- 支持多个Excel文件
- 添加日志记录功能
- 生成处理报告
- 添加重试机制（失败自动重试）
- 截图功能（记录每次操作）

---

## 项目文件说明

```
David-try-payroll-with-cc/
├── CLAUDE.md                    # 本文档 - Claude的项目参考
├── bmo_payroll_auto.py          # 主自动化脚本
├── start_chrome_debug.sh        # Chrome调试模式启动脚本
├── payroll.xlsx                 # 员工工资数据（用户提供）
└── .claude/                     # Claude配置目录
```

**各文件作用：**
- `CLAUDE.md`：给Claude的完整项目文档，包含所有技术细节和原理
- `bmo_payroll_auto.py`：核心自动化逻辑
- `start_chrome_debug.sh`：便捷启动脚本
- `payroll.xlsx`：数据源（用户需要准备）

---

## 总结

这个项目使用Chrome远程调试技术，避免了复杂的登录处理，通过动态XPath定位策略实现了对BMO页面的自动化填写。关键创新点是使用"员工姓名→父元素→金额输入框"的两步定位法，使得代码对页面结构变化有较好的容错性。

**项目的成功关键：**
1. ✅ 用户手动登录，脚本复用登录状态
2. ✅ 动态定位策略，不依赖固定的元素ID
3. ✅ 用户手动保存，确保数据准确性
4. ✅ 简单直接的实现，易于维护和调试
