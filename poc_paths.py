# -*- coding: utf-8 -*-
"""配置路径统一入口。

规则：
  1. 真实配置一律放在 <程序目录>/data/ ，每台电脑各自调好、各自保存；
  2. 模板放在 <程序目录>/config.example/ ，文件名 <原名>.example.json；
  3. 程序启动时若 data/ 下缺某个配置，自动从模板复制一份过去；
  4. data/ 已在 .gitignore 中忽略，git pull 不会覆盖本机参数。

这样仓库里只有代码和模板，换电脑 clone 下来双击启动即可用默认参数跑起来。
"""
import json
import os
import shutil

HERE = os.path.dirname(os.path.abspath(__file__))
DATA_DIR = os.path.join(HERE, "data")
EXAMPLE_DIR = os.path.join(HERE, "config.example")

# 没有模板时兜底写一个合法的最小 JSON，避免 json.load 抛异常
_JSON_EMPTY = {"poc_ledger.json": {}, "poc_adjust_ledger.json": {}}


def example_path(name: str) -> str:
    """poc_tuner.json -> config.example/poc_tuner.example.json"""
    stem, ext = os.path.splitext(name)
    return os.path.join(EXAMPLE_DIR, "%s.example%s" % (stem, ext))


def data_path(name: str) -> str:
    return os.path.join(DATA_DIR, name)


def cfg(name: str, create: bool = True) -> str:
    """返回 data/ 下该配置的真实路径；缺失时按需从模板生成。"""
    try:
        os.makedirs(DATA_DIR, exist_ok=True)
    except Exception:
        pass
    path = data_path(name)
    if create and not os.path.exists(path):
        ex = example_path(name)
        try:
            if os.path.exists(ex):
                shutil.copyfile(ex, path)
            else:
                with open(path, "w", encoding="utf-8") as f:
                    json.dump(_JSON_EMPTY.get(name, {}), f, ensure_ascii=False, indent=2)
        except Exception:
            pass
    return path


def migrate_legacy():
    """把旧版放在程序根目录的配置搬到 data/ ，避免升级后参数丢失。

    只在本机第一次运行新版时起作用：根目录有、data/ 没有 -> 搬过去（复制，不删原件）。
    """
    names = [
        "poc_outbound_config.json",
        "poc_supplier_map.json",
        "poc_ledger.json",
        "poc_tuner.json",
        "poc_archive_field_map.json",
        "poc_adjust_ledger.json",
        "poc_details_cache.json",
    ]
    try:
        os.makedirs(DATA_DIR, exist_ok=True)
    except Exception:
        return
    for n in names:
        old = os.path.join(HERE, n)
        new = data_path(n)
        try:
            if os.path.exists(old) and not os.path.exists(new):
                shutil.copyfile(old, new)
        except Exception:
            pass


try:
    migrate_legacy()
except Exception:
    pass
