from typing import Any

class Config:
    PIPELINE: Any = None

cfg = Config()
pipeline = cfg.PIPELINE

print(f"cfg.PIPELINE = {cfg.PIPELINE!r}, type: {type(cfg.PIPELINE)}")
print(f"pipeline = {pipeline!r}, type: {type(pipeline)}")

if pipeline is None:
    print("pipeline 是 None")
else:
    print("pipeline 不是 None")

