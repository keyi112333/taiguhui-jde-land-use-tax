#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""土地使用税 RPA 框架入口。"""
import time
from pathlib import Path

from config import config
from config.config import SYSTEM_CONFIG_PATH, USER_CONFIG_PATH
from init.init import initEnv
from log.loggingConfig import logger
from utils.helpers import format_time
from utils.period_dialog import MODE_REPORT_ONLY, ask_run_options
from workflows.land_tax_flow.main_task import JDEMainTask


def main():
    """主函数"""
    flow_start_time = time.time()

    config_path = Path(USER_CONFIG_PATH)
    if not config_path.is_absolute():
        config_path = Path(__file__).resolve().parent / config_path
    if config_path.exists():
        system_path = Path(SYSTEM_CONFIG_PATH)
        if not system_path.is_absolute():
            system_path = Path(__file__).resolve().parent / system_path
        config.load(str(config_path), str(system_path))
        config.ensure_directories()
    else:
        logger.error(f"配置文件不存在，请检查路径是否正确: {config_path}")
        raise Exception(f"配置文件不存在，请检查路径是否正确: {config_path}")

    # 运行前弹窗输入会计期间与运行模式；弹窗参数优先于配置的分录录入开关。
    period, mode = ask_run_options()
    config.set("土地使用税配置.会计期间", period)
    config.set("土地使用税配置.运行模式", mode)
    config.set(
        "土地使用税配置.是否录入分录",
        "否" if mode == MODE_REPORT_ONLY else "是",
    )
    logger.info(f"本次运行参数：会计期间={period}，运行模式={mode}")

    initEnv()

    logger.info(f"{config.project_name}开始执行")
    main_task = JDEMainTask(config)

    if main_task.run():
        elapsed_time = time.time() - flow_start_time
        logger.info(f"{config.project_name}完成执行, 总耗时: {format_time(elapsed_time)}")
        return True

    elapsed_time = time.time() - flow_start_time
    logger.error(
        f"{config.project_name}执行失败，状态: {main_task.status}, "
        f"总耗时: {format_time(elapsed_time)}"
    )
    return False


if __name__ == '__main__':
    raise SystemExit(0 if main() else 1)
