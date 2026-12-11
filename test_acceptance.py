# -*- coding: utf-8 -*-
"""验收标准 pytest 护栏：每条验收标准一个测试，直接读取交付 PPTX 本体。"""
import pytest

import verify as V


@pytest.fixture(scope="module")
def results():
    return {name: (ok, detail) for name, ok, detail in V.run_checks()}


def test_page_count_25_30(results):
    ok, detail = results["S1a 页数在 25–30 之间"]
    assert ok, detail


def test_every_page_has_notes(results):
    ok, detail = results["S1b 每页有讲师备注"]
    assert ok, detail


def test_five_approvals_std_limit(results):
    ok, detail = results["S2 五类审批各有处理标准与时限"]
    assert ok, detail


def test_cert_table(results):
    ok, detail = results["S3 认证标准表（表头六列 + L1/L2/L3 三行 + 评估人/否决项非空）"]
    assert ok, detail


def test_offboarding_three_steps(results):
    ok, detail = results["S4 离职交接三步且顺序正确"]
    assert ok, detail


def test_no_real_ip(results):
    ok, detail = results["S5a 无真实 IP"]
    assert ok, detail


def test_no_client_or_sdk_names(results):
    ok, detail = results["S5b 无客户/平台名与境外 SDK 名"]
    assert ok, detail


def test_glossary_coverage(results):
    ok, detail = results["S6 术语表全部术语出现在课件"]
    assert ok, detail


def test_wireframes_embedded(results):
    ok, detail = results["S7 四张线框图源文件存在且嵌页"]
    assert ok, detail
