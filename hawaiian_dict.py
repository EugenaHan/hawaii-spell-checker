#!/usr/bin/env python3
# -*- coding: utf-8 -*-

import os
import re
from docx import Document


class HawaiianDict:
    def __init__(self, dictionary_path=None):
        """
        初始化夏威夷语词典查询类（纯本地查表模式）
        
        Args:
            dictionary_path: 官方词库 DOCX 文件路径，默认为项目根目录下的 maemae-hawaiian-list.docx
        """
        if dictionary_path is None:
            # 默认路径：项目根目录（相对路径，适合云端部署）
            # 获取当前脚本所在目录
            current_dir = os.path.dirname(os.path.abspath(__file__))
            dictionary_path = os.path.join(current_dir, "maemae-hawaiian-list.docx")
        
        self.dictionary_path = dictionary_path
        self.cache = {}
        self._load_from_docx()
    
    def _load_from_docx(self):
        """
        从官方 DOCX 文件加载词库
        
        解析逻辑：
        - 读取表格中的每一行
        - 第一列：查询键（转为小写并去除空白）
        - 第二列：正确值（带变音符号的正确拼写）
        - 第三列：忽略（可能是标记）
        """
        if not os.path.exists(self.dictionary_path):
            print(f"警告: 词库文件不存在: {self.dictionary_path}")
            print("请确保 maemae-hawaiian-list.docx 文件在项目根目录中")
            return
        
        try:
            doc = Document(self.dictionary_path)
            
            # 检查是否有表格
            if not doc.tables:
                print(f"警告: 词库文件中没有找到表格")
                return
            
            table = doc.tables[0]
            loaded_count = 0
            error_count = 0
            
            # 遍历表格的每一行
            for row_idx, row in enumerate(table.rows):
                try:
                    cells = row.cells
                    if len(cells) < 2:
                        continue
                    
                    # 第一列：查询键
                    key_raw = cells[0].text.strip()
                    # 转为小写并去除空白
                    key = key_raw.lower().strip()
                    
                    # 第二列：正确值
                    value = cells[1].text.strip()
                    
                    # 跳过空行或格式错误的行
                    if not key or not value:
                        continue
                    
                    # 将键值对存入缓存
                    self.cache[key] = value
                    loaded_count += 1
                    
                except Exception as e:
                    # 容错处理：跳过坏行
                    error_count += 1
                    continue
            
            print(f"成功加载官方词库，共 {loaded_count} 个词条")
            if error_count > 0:
                print(f"警告: 跳过了 {error_count} 行格式错误的条目")
                
        except Exception as e:
            print(f"错误: 无法加载词库文件: {e}")
            import traceback
            traceback.print_exc()
    
    def normalize(self, text):
        """
        标准化文本，用于匹配查询
        
        处理逻辑：
        1. 转为小写
        2. 移除所有变音符号（kahakō，如 ā -> a）
        3. 同时移除标准的 ʻokina (ʻ) 和用户可能误输入的英文单引号 (') 或智能引号 (')
        4. 去除首尾空格
        
        Args:
            text: 要标准化的文本
            
        Returns:
            标准化后的文本（小写，无变音符号，无引号）
        """
        if not text:
            return ""
        
        # 1. 转为小写
        text = text.lower()
        
        # 2. 移除所有变音符号（kahakō）
        text = text.replace('ā', 'a').replace('ē', 'e').replace('ī', 'i').replace('ō', 'o').replace('ū', 'u')
        text = text.replace('Ā', 'a').replace('Ē', 'e').replace('Ī', 'i').replace('Ō', 'o').replace('Ū', 'u')
        
        # 3. 同时移除标准的 ʻokina (ʻ) 和用户可能误输入的英文单引号 (') 或智能引号 (')
        text = text.replace('ʻ', '')  # 标准 ʻokina
        text = text.replace("'", '')  # 英文单引号
        text = text.replace("'", '')  # 智能引号（左）
        text = text.replace("'", '')  # 智能引号（右）
        text = text.replace('"', '')  # 双引号（以防万一）
        text = text.replace('"', '')  # 智能双引号（左）
        text = text.replace('"', '')  # 智能双引号（右）
        
        # 4. 去除首尾空格
        text = text.strip()
        
        return text
    
    def lookup(self, word):
        """
        查询夏威夷语正确拼写（纯本地查表）
        
        Args:
            word: 输入单词或短语（例如 "na pali" 或 "Waikiki"）
            
        Returns:
            带有正确夏威夷语变音符号的单词（例如 "Nā Pali" 或 "Waikīkī"）
            如果找不到，返回原样输入
        """
        if not word or not word.strip():
            return word
        
        # 标准化输入
        key = self.normalize(word)
        
        # 直接查表
        if key in self.cache:
            return self.cache[key]
        
        # 如果找不到，返回原样输入
        return word


if __name__ == '__main__':
    import sys
    
    if len(sys.argv) < 2:
        print("用法: python hawaiian_dict.py <单词或短语>")
        print("示例: python hawaiian_dict.py 'na pali'")
        print("示例: python hawaiian_dict.py Waikiki")
        sys.exit(1)
    
    input_word = " ".join(sys.argv[1:])
    hd = HawaiianDict()
    corrected = hd.lookup(input_word)
    print(corrected)
