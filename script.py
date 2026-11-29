from pydantic_ai import Agent
from pydantic_ai.capabilities import LocalWorkspace
from pydantic_ai_harness.coder import Coder 
from pydantic_ai.providers.openrouter import OpenRouterProvider
import os
from pydantic_ai.models.openrouter import OpenRouterModel
from dotenv import load_dotenv
load_dotenv()

provider = OpenRouterProvider(api_key=os.getenv('API_KEY'))
model = OpenRouterModel(
    'deepseek/deepseek-v4.1-flash-1017',
    provider=provider
)
agent = Agent(model=model, capabilities=[LocalWorkspace('.'), Coder()])
result = agent.run_sync('Create a simple python script that prints "Hello, World!"')
print(result.output)