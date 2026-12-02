"""服务端组件之间共享的运行状态。"""


class ServerState:
    """保存旧版 server 模块暴露的状态及可替换的依赖。"""

    def bind_module(self, module):
        object.__setattr__(self, "_module", module)

    def __setattr__(self, name, value):
        object.__setattr__(self, name, value)
        module = self.__dict__.get("_module")
        if module is not None and name in module.__dict__:
            module.__dict__[name] = value


state = ServerState()
