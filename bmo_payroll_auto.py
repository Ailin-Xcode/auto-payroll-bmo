#!/usr/bin/env python3
"""
BMO 网页自动填写员工付款信息
"""

from selenium import webdriver
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.common.keys import Keys
import pandas as pd
import time
import sys

class BMOPayrollAutomation:
    def __init__(self, excel_file="payroll.xlsx"):
        """初始化自动化对象"""
        self.excel_file = excel_file
        self.driver = None
        self.wait = None

    def connect_to_chrome(self):
        """连接到远程调试模式的 Chrome"""
        try:
            chrome_options = Options()
            chrome_options.add_experimental_option("debuggerAddress", "127.0.0.1:9222")

            print("正在连接到 Chrome...")
            self.driver = webdriver.Chrome(options=chrome_options)
            self.wait = WebDriverWait(self.driver, 10)

            print(f"✓ 成功连接到 Chrome")
            print(f"当前页面: {self.driver.title}")

            return True

        except Exception as e:
            print(f"❌ 连接失败: {str(e)}")
            print("\n请确保:")
            print("1. 已运行 bash start_chrome_debug.sh")
            print("2. Chrome 窗口保持打开")
            print("3. 已登录 BMO 网页")
            return False

    def read_payroll_data(self):
        """读取 Excel 中的员工付款数据"""
        try:
            df = pd.read_excel(self.excel_file)
            print(f"\n✓ 成功读取 Excel 文件")
            print(f"需要处理 {len(df)} 名员工")
            return df

        except Exception as e:
            print(f"❌ 读取 Excel 失败: {str(e)}")
            return None

    def fill_employee_payment(self, employee_name, amount):
        """
        为单个员工填写付款信息

        Args:
            employee_name: 员工姓名
            amount: 付款金额
        """
        try:
            print(f"\n处理员工: {employee_name} - 金额: ${amount:.2f}")

            # 步骤 1: 使用 XPath 找到包含员工名字的元素
            xpath = f"//*[contains(text(), '{employee_name}')]"
            name_element = self.wait.until(
                EC.presence_of_element_located((By.XPATH, xpath))
            )

            print(f"  ✓ 找到员工: {employee_name}")

            # 步骤 2: 在该元素的父元素中找到对应的金额输入框
            try:
                # 先尝试在直接父元素中查找
                parent = name_element.find_element(By.XPATH, '..')
                amount_input = parent.find_element(By.CSS_SELECTOR, 'input[id^="quickAmount"]')
            except:
                # 如果找不到，在更上层的父元素中查找
                parent = name_element.find_element(By.XPATH, '../..')
                amount_input = parent.find_element(By.CSS_SELECTOR, 'input[id^="quickAmount"]')

            input_id = amount_input.get_attribute('id')
            print(f"  ✓ 找到金额输入框: {input_id}")

            # 步骤 3: 滚动到元素位置，确保可见
            self.driver.execute_script("arguments[0].scrollIntoView({behavior: 'smooth', block: 'center'});", amount_input)
            time.sleep(0.5)  # 等待滚动完成

            # 步骤 4: 使用 JavaScript 方法填写金额（绕过交互限制）
            # BMO 页面可能有特殊的交互限制，使用 JS 直接设置值更可靠
            self.driver.execute_script(f"arguments[0].value = '{amount}';", amount_input)

            # 触发多个事件确保页面识别到变化
            self.driver.execute_script("""
                arguments[0].dispatchEvent(new Event('input', { bubbles: true }));
                arguments[0].dispatchEvent(new Event('change', { bubbles: true }));
                arguments[0].dispatchEvent(new Event('blur', { bubbles: true }));
            """, amount_input)

            print(f"  ✓ 已填写金额: ${amount:.2f}")

            time.sleep(0.3)  # 短暂等待

            print(f"✓ 完成: {employee_name}")
            return True

        except Exception as e:
            print(f"❌ 处理失败 {employee_name}: {str(e)}")
            import traceback
            traceback.print_exc()
            return False

    def process_all_employees(self):
        """处理所有员工的付款"""
        # 读取数据
        df = self.read_payroll_data()
        if df is None:
            return False

        # 统计
        total = len(df)
        success_count = 0
        failed_list = []

        print(f"\n开始处理 {total} 名员工...")
        print("=" * 50)

        # 遍历每个员工
        for index, row in df.iterrows():
            employee_name = row['员工姓名']
            amount = row['工资金额']

            print(f"\n[{index + 1}/{total}]", end=" ")

            success = self.fill_employee_payment(employee_name, amount)

            # 如果失败，等待后重试一次
            if not success:
                print(f"  ⚠ 首次尝试失败，等待 2 秒后重试...")
                time.sleep(2)
                success = self.fill_employee_payment(employee_name, amount)
                if success:
                    print(f"  ✓ 重试成功")

            if success:
                success_count += 1
            else:
                failed_list.append(employee_name)

            # 短暂休息，避免操作过快
            time.sleep(1)

        # 总结
        print("\n" + "=" * 50)
        print(f"\n处理完成!")
        print(f"成功: {success_count}/{total}")

        if failed_list:
            print(f"失败: {len(failed_list)}")
            print(f"失败列表: {', '.join(failed_list)}")

        return True

    def run(self):
        """运行自动化流程"""
        try:
            # 1. 连接 Chrome
            if not self.connect_to_chrome():
                return False

            # 2. 确认当前页面
            print(f"\n当前页面 URL: {self.driver.current_url}")
            input("\n请确认已在正确的 BMO 付款页面，按 Enter 继续...")

            # 3. 处理所有员工
            self.process_all_employees()

            # 4. 完成
            print("\n✓ 所有操作完成!")
            input("\n按 Enter 键退出...")

            return True

        except KeyboardInterrupt:
            print("\n\n用户中断操作")
            return False

        except Exception as e:
            print(f"\n❌ 发生错误: {str(e)}")
            return False

def main():
    """主函数"""
    print("=" * 50)
    print("BMO 员工付款自动填写工具")
    print("=" * 50)

    automation = BMOPayrollAutomation()
    automation.run()

if __name__ == "__main__":
    main()
