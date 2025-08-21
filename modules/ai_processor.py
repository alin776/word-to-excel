"""
AI处理模块
负责与星火X1 API交互，处理文档理解和表格生成
"""

import json
import asyncio
import websockets
import base64
import hmac
import hashlib
import logging
import uuid
from datetime import datetime
from typing import Dict, List, Optional, Any
from urllib.parse import urlencode
import ssl

from config import SPARK_CONFIG, AI_CONFIG

logger = logging.getLogger(__name__)

class SparkAIProcessor:
    """星火X1 AI处理器"""
    
    def __init__(self):
        self.config = SPARK_CONFIG
        self.ai_config = AI_CONFIG
        self.session_id = None
        
    def _generate_auth_url(self) -> str:
        """生成认证URL"""
        # 获取当前时间戳
        timestamp = datetime.utcnow().strftime('%a, %d %b %Y %H:%M:%S GMT')
        
        # 构建签名字符串
        signature_origin = f"host: spark-api.xf-yun.com\ndate: {timestamp}\nGET /v1/x1 HTTP/1.1"
        
        # 计算签名
        signature_sha = base64.b64encode(
            hmac.new(
                self.config['api_secret'].encode('utf-8'),
                signature_origin.encode('utf-8'),
                digestmod=hashlib.sha256
            ).digest()
        ).decode()
        
        # 构建认证信息
        authorization_origin = f'api_key="{self.config["api_key"]}", algorithm="hmac-sha256", headers="host date request-line", signature="{signature_sha}"'
        authorization = base64.b64encode(authorization_origin.encode('utf-8')).decode()
        
        # 构建完整URL
        auth_params = {
            'authorization': authorization,
            'date': timestamp,
            'host': 'spark-api.xf-yun.com'
        }
        
        return f"{self.config['websocket_url']}?{urlencode(auth_params)}"
    
    def _build_request_data(self, content: str, system_prompt: Optional[str] = None) -> Dict:
        """构建请求数据"""
        messages = []
        
        # 添加系统提示
        if system_prompt:
            messages.append({
                "role": "system",
                "content": system_prompt
            })
        
        # 添加用户消息
        messages.append({
            "role": "user",
            "content": content
        })
        
        return {
            "header": {
                "app_id": self.config["app_id"],
                "uid": str(uuid.uuid4())[:32]
            },
            "parameter": {
                "chat": {
                    "domain": self.config["domain"],
                    "max_tokens": self.config["max_tokens"],
                    "temperature": self.config["temperature"],
                    "top_k": self.config["top_k"]
                }
            },
            "payload": {
                "message": {
                    "text": messages
                }
            }
        }
    
    async def _send_request(self, content: str, system_prompt: Optional[str] = None, timeout: int = 60) -> Dict:
        """发送WebSocket请求"""
        auth_url = self._generate_auth_url()
        request_data = self._build_request_data(content, system_prompt)
        
        # 创建SSL上下文
        ssl_context = ssl.create_default_context()
        ssl_context.check_hostname = False
        ssl_context.verify_mode = ssl.CERT_NONE
        
        try:
            # 设置连接参数，增加超时时间
            connect_kwargs = {
                'ssl': ssl_context,
                'ping_interval': 30,  # 30秒ping间隔
                'ping_timeout': 20,   # 20秒ping超时
                'close_timeout': 10,  # 10秒关闭超时
            }
            
            async with websockets.connect(auth_url, **connect_kwargs) as websocket:
                # 发送请求
                await websocket.send(json.dumps(request_data))
                
                # 接收响应
                full_response = ""
                reasoning_content = ""
                
                # 使用asyncio.wait_for设置总超时时间
                async def receive_messages():
                    nonlocal full_response, reasoning_content
                    async for message in websocket:
                        response = json.loads(message)
                        
                        # 检查错误
                        if response.get('header', {}).get('code', 0) != 0:
                            error_msg = response.get('header', {}).get('message', '未知错误')
                            raise Exception(f"API调用失败: {error_msg}")
                        
                        # 提取内容
                        choices = response.get('payload', {}).get('choices', {})
                        if 'text' in choices and choices['text']:
                            text_info = choices['text'][0]
                            
                            # 提取推理内容
                            if 'reasoning_content' in text_info:
                                reasoning_content += text_info['reasoning_content']
                            
                            # 提取回答内容
                            if 'content' in text_info:
                                full_response += text_info['content']
                        
                        # 检查是否结束
                        if response.get('header', {}).get('status', 0) == 2:
                            break
                    
                    return full_response, reasoning_content, response
                
                # 等待响应，设置总超时时间
                full_response, reasoning_content, last_response = await asyncio.wait_for(
                    receive_messages(), 
                    timeout=timeout
                )
                
                return {
                    'success': True,
                    'content': full_response,
                    'reasoning': reasoning_content,
                    'usage': last_response.get('payload', {}).get('usage', {})
                }
                
        except asyncio.TimeoutError:
            logger.error(f"WebSocket请求超时: {timeout}秒")
            return {
                'success': False,
                'error': f'请求超时（{timeout}秒），请稍后重试',
                'content': '',
                'reasoning': ''
            }
        except Exception as e:
            logger.error(f"WebSocket请求失败: {str(e)}")
            return {
                'success': False,
                'error': str(e),
                'content': '',
                'reasoning': ''
            }
    
    def process_document_to_table(self, document_content: str, max_retries: int = 3) -> Dict:
        """
        将文档内容转换为表格数据
        
        Args:
            document_content: 文档内容
            max_retries: 最大重试次数
            
        Returns:
            包含表格数据的字典
        """
        # 根据文档长度动态调整超时时间
        doc_length = len(document_content)
        if doc_length > 5000:
            timeout = 120  # 2分钟
        elif doc_length > 2000:
            timeout = 90   # 1.5分钟
        else:
            timeout = 60   # 1分钟
        
        logger.info(f"文档长度: {doc_length}, 设置超时: {timeout}秒")
        
        for attempt in range(max_retries):
            try:
                logger.info(f"AI处理尝试 {attempt + 1}/{max_retries}")
                
                # 准备提示词
                system_prompt = self.ai_config['system_prompt']
                
                # 构建用户输入
                user_content = f"""请分析以下Word文档内容，并将其转换为适合的Excel表格格式：

文档内容:
{document_content}

请仔细分析文档中的信息，识别可以制作成表格的数据，并按照要求的JSON格式输出。"""
                
                # 发送请求
                loop = asyncio.new_event_loop()
                asyncio.set_event_loop(loop)
                
                try:
                    response = loop.run_until_complete(
                        self._send_request(user_content, system_prompt, timeout)
                    )
                finally:
                    loop.close()
                
                if response['success']:
                    # 请求成功，解析结果
                    break
                else:
                    # 检查是否是超时错误，如果是且还有重试机会，继续重试
                    if '超时' in response['error'] and attempt < max_retries - 1:
                        logger.warning(f"请求超时，{2}秒后重试...")
                        import time
                        time.sleep(2)  # 等待2秒后重试
                        continue
                    else:
                        return {
                            'success': False,
                            'error': response['error'],
                            'table_data': None
                        }
                        
            except Exception as e:
                if attempt < max_retries - 1:
                    logger.warning(f"请求失败，2秒后重试: {str(e)}")
                    import time
                    time.sleep(2)
                    continue
                else:
                    logger.error(f"所有重试均失败: {str(e)}")
                    return {
                        'success': False,
                        'error': f'网络请求失败: {str(e)}',
                        'table_data': None
                    }
        
        # 处理成功的响应
        if not response['success']:
            return {
                'success': False,
                'error': response['error'],
                'table_data': None
            }
        
        # 解析AI响应
        ai_content = response['content']
        
        # 尝试提取JSON
        table_result = self._parse_ai_response(ai_content)
        
        if table_result['success']:
            logger.info("成功将文档转换为表格数据")
            return {
                'success': True,
                'table_data': table_result['table_data'],
                'analysis': table_result.get('analysis', ''),
                'suggestions': table_result.get('suggestions', []),
                'reasoning': response['reasoning'],
                'raw_response': ai_content
            }
        else:
            return {
                'success': False,
                'error': table_result['error'],
                'raw_response': ai_content
            }
    
    def process_modification_request(self, current_table: Dict, modification_request: str, original_document: Dict = None, max_retries: int = 3) -> Dict:
        """
        处理用户的修改请求
        
        Args:
            current_table: 当前表格数据
            modification_request: 修改请求
            original_document: 原始文档内容（用于智能填充）
            max_retries: 最大重试次数
            
        Returns:
            修改后的表格数据
        """
        try:
            # 构建修改提示词
            system_prompt = """你是一个表格编辑专家，能够根据用户的自然语言指令修改Excel表格。

用户会提供当前的表格数据和修改要求，如果涉及新增列或内容填充，你可以参考原始文档内容进行智能填充。

特别注意：
1. 如果用户要求添加新列（如"简介"、"描述"等），需要从原始文档中提取相关信息进行填充
2. 如果用户要求格式调整（如对齐、排序等），需要保持数据完整性
3. 如果原始文档中有相关信息，优先使用原始内容进行填充

输出格式必须是JSON：
{
  "success": true,
  "table_data": {
    "columns": ["新列名1", "新列名2"],
    "rows": [
      ["新数据1", "新数据2"],
      ["新数据3", "新数据4"]
    ]
  },
  "changes_made": "详细说明进行了哪些修改",
  "explanation": "修改的原因和逻辑"
}"""
            
            # 构建用户输入
            user_content = f"""当前表格数据：
{json.dumps(current_table, ensure_ascii=False, indent=2)}

用户修改要求：
{modification_request}"""

            # 如果有原始文档，添加到输入中
            if original_document and 'full_text' in original_document:
                user_content += f"""

原始文档内容（用于智能填充）：
{original_document['full_text'][:2000]}  # 限制长度避免超过token限制
"""
            
            user_content += "\n\n请根据用户的要求修改表格，如需新增列请从原始文档中提取相关信息填充，并按照指定的JSON格式返回结果。"
            
            # 发送请求
            loop = asyncio.new_event_loop()
            asyncio.set_event_loop(loop)
            
            try:
                response = loop.run_until_complete(
                    self._send_request(user_content, system_prompt)
                )
            finally:
                loop.close()
            
            if not response['success']:
                return {
                    'success': False,
                    'error': response['error'],
                    'table_data': current_table
                }
            
            # 解析AI响应
            ai_content = response['content']
            modification_result = self._parse_ai_response(ai_content)
            
            if modification_result['success']:
                logger.info("成功处理表格修改请求")
                return {
                    'success': True,
                    'table_data': modification_result['table_data'],
                    'changes_made': modification_result.get('changes_made', ''),
                    'explanation': modification_result.get('explanation', ''),
                    'raw_response': ai_content
                }
            else:
                return {
                    'success': False,
                    'error': modification_result['error'],
                    'table_data': current_table
                }
                
        except Exception as e:
            logger.error(f"修改请求处理失败: {str(e)}")
            return {
                'success': False,
                'error': str(e),
                'table_data': current_table
            }
    
    def _parse_ai_response(self, ai_content: str) -> Dict:
        """解析AI响应内容"""
        try:
            # 尝试提取JSON内容
            json_start = ai_content.find('{')
            json_end = ai_content.rfind('}') + 1
            
            if json_start == -1 or json_end == 0:
                # 如果没有找到JSON，尝试从markdown代码块中提取
                import re
                json_pattern = r'```json\s*(.*?)\s*```'
                json_match = re.search(json_pattern, ai_content, re.DOTALL)
                
                if json_match:
                    json_str = json_match.group(1)
                else:
                    return {
                        'success': False,
                        'error': 'AI响应中未找到有效的JSON格式数据'
                    }
            else:
                json_str = ai_content[json_start:json_end]
            
            # 解析JSON
            result = json.loads(json_str)
            
            # 验证必要字段
            if 'success' not in result:
                result['success'] = True
            
            if result.get('success') and 'table_data' in result:
                table_data = result['table_data']
                if 'columns' not in table_data or 'rows' not in table_data:
                    return {
                        'success': False,
                        'error': '表格数据格式不完整，缺少columns或rows字段'
                    }
            
            return result
            
        except json.JSONDecodeError as e:
            logger.error(f"JSON解析失败: {str(e)}")
            return {
                'success': False,
                'error': f'AI响应JSON格式错误: {str(e)}'
            }
        except Exception as e:
            logger.error(f"响应解析失败: {str(e)}")
            return {
                'success': False,
                'error': f'响应解析失败: {str(e)}'
            }