import asyncio

class ModelConfig:
    def __init__(self, API_KEY: str, API_URL: str, MODEL: str):
        self.API_KEY = API_KEY
        self.API_URL = API_URL
        self.MODEL = MODEL

    def __repr__(self):
        return f"ModelConfig(API_KEY={self.API_KEY}, API_URL={self.API_URL}, MODEL={self.MODEL})"

class APPConfig:
    def __init__(self):
        # Xinference部署模型管理地址
        self.XINFERENCE_URL = "http://0.0.0.0:9997"
        # 定义模型的加载方式和配置字典
        self.model_dic = {
            "default": {
                "mode": "openai",
                "api_key": "EMPTY",
                "api_url": self.XINFERENCE_URL + "/v1",
                "model": r"qwen2.5-14B",
                "gpu": 3,
                "temperature": 0.3,
                "max_tokens": 1024
            },
            "yanfa:Qwen2.5-14B": {
                "mode": "openai",
                "api_key": "EMPTY",
                "api_url": self.XINFERENCE_URL + "/v1",
                "model": r"qwen2.5-14B",
                "gpu": 3,
                "temperature": 0.3,
                "max_tokens": 1024
            },
            "yanfa:DeepSeek-R1-32B-1": {
                "mode": "openai",
                "api_key": "EMPTY",
                "api_url": self.XINFERENCE_URL + "/v1",
                "model": r"deepseek-r1-32B",
                "gpu": "0,1",
                "max_tokens": 15360,
                "temperature": 0.6,
            },
            "yanfa:Qwen2.5-VL-7B": {
                "mode": "openai",
                "api_key": "EMPTY",
                "api_url": self.XINFERENCE_URL + "/v1",
                "model": r"qwen2.5-vl-7B-instruct",
                "temperature": 1,
            },
            "tansun:DeepSeek-R1": {
                "mode": "url_api",
                "api_url": r"http://10.8.21.167:8100/deepseek_r1_chat_completion"
            },
            "deepseek:DeepSeek-R1": {
                "mode": "openai",
                "api_key": "sk-86b99efa908a46a18a689ed5b033da41",
                "api_url": r"https://api.deepseek.com",
                "model": r"deepseek-reasoner",
                "temperature": 0.6
            },
            "hnu:DeepSeek-R1-32B-1": {
                "mode": "openai",
                "api_key": "EMPTY",
                "api_url": r"http://192.168.242.193:8000/v1",
                "model": r"DeepSeek-R1-Distill-Qwen-32B",
                "temperature": 0.6,
                "request_timeout": 180
            },
            "hnu:DeepSeek-R1-32B-2": {
                "mode": "openai",
                "api_key": "EMPTY",
                "api_url": r"http://192.168.242.193:8100/v1",
                "model": r"DeepSeek-R1-Distill-Qwen-32B",
                "temperature": 0.6,
                "request_timeout": 180
            },
            "hnu:DeepSeek-R1": {
                "mode": "openai",
                "api_key": "EMPTY",
                "api_url": r"http://192.168.242.193:8080/v1",
                "model": r"deepseek-R1",
                "temperature": 0.6,
                "request_timeout": 180
            },
            "hnu:QwQ-32B": {
                "mode": "openai",
                "api_key": "EMPTY",
                "api_url": r"http://192.168.242.193:8000/v1",
                "model": r"QwQ-32B",
                "temperature": 0.6,
                "request_timeout": 180
            }
        }
        # 通义点金接口配置
        tongyi_config = {
            "API_KEY": r"KsIzRHgGD8P161trpksP6Jkv07s93CxipazFgIU8ZLxb1Db5",
            "API_URL": r"http://uat-console.fis.aliyuncs.com/api/model/chatCompletion",
            "MODEL": "",
        }
        self.TONGYI = ModelConfig(**tongyi_config)
        self.EMBEDDING_UID = "bge-large-zh-v1.5"
        self.EMBEDDING_TEXT_MODEL = r"/data/tansun/models/BAAI/bge-large-zh-v1.5"
        self.EMBEDDING_DEVICE = "cuda:1"
        self.UPLOAD_DIR = r"llm_tools_py/files/upload"
        self.VEC_FILE_DIR = r"llm_tools_py/files/vectorization"
        self.USE_VECTOR_SERVICE = False
        self.URI = r"http://0.0.0.0:19530"
        self.MAX_LENGTH = 6000
        self.DATASET_DIR = "llm_tools_py/app/train/data"
        self.OUTPUT_DIR = "llm_tools_py/app/train/output"
        self.EXPORT_DIR = "llm_tools_py/app/train/export"
        self.BASE_MODEL = self.TOKENIZER_PATH = r"llm_tools_py/models/Qwen2.5-14B-Instruct"
        self.MODEL_CONCURRENCY = 32
        self.DEFAULT_SEMAPHORE = asyncio.Semaphore(self.MODEL_CONCURRENCY)

        # 语义切片超参数
        self.SEMANTIC_SPLIT_MAX_WORKERS = 128
        self.SEMANTIC_SPLIT_TEXT_LENGTH_THRESHOLD = 2000
        self.SEMANTIC_SPLIT_INDENT_SPACES = 4
        self.SEMANTIC_SPLIT_TEMPERATURE = 0.8

        # 需求明细拆分超参数
        self.REQUIREMENT_SPLIT_TEMPERATURE = 0.8

        # 模型调用超参数
        self.DOCX_PROCESS_MODEL = "default"
        self.DOCX_PROCESS_MODEL_REQUEST_TIMEOUT = 180
        self.DOCX_PROCESS_MODEL_BASE_URL = "http://192.168.242.193:8100/v1"
        self.DOCX_PROCESS_MODEL_NAME = "DeepSeek-R1-Distill-Qwen-32B"
        self.DOCX_PROCESS_MODEL_API_KEY = "None"
        self.DOCX_PROCESS_MODEL_TEMPERATURE = 0.8

        # 日志配置
        self.LOG_LEVEL = "INFO"

        # 标题样式映射
        self.HEADING_STYLES = {
            'Heading 1': 1,
            'Heading 2': 2,
            'Heading 3': 3,
            'Heading 4': 4,
            'Heading 5': 5,
            'Heading 6': 6,
            'Heading 7': 7,
            'Heading 8': 8,
            'Heading 9': 9,
            'Heading 10': 10,
        }

        # JSON 输出列名
        self.JSON_OUTPUT_COLUMNS = [
            "标题树",
            "原始正文",
            "拆分后的正文片段",
            "模型输出内容",
            "交易名称",
            "需求明细"
        ]

app_config = APPConfig()