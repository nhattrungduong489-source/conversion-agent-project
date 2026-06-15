# -*- coding: utf-8 -*-

from __future__ import annotations

from datetime import datetime

import streamlit as st

from processor_stable import StableConfigError, process_uploads_stable
from template_exporter_stable import TEMPLATE_EXPORTER_VERSION, TemplateExportError, build_teacher_template_outputs


st.set_page_config(page_title="转化数据自动汇总｜稳定版", layout="wide")


def show_preview(sheets, key: str, title: str) -> None:
    df = sheets.get(key)
    if df is None or df.empty:
        return
    st.subheader(title)
    st.dataframe(df.head(100), use_container_width=True, hide_index=True)


st.title("转化数据自动汇总｜稳定版")
st.caption(f"模板导出模块版本：{TEMPLATE_EXPORTER_VERSION}")

with st.sidebar:
    st.header("上传区")
    orders_file = st.file_uploader("订单导出 Excel", type=["xlsx"])
    upstream_file = st.file_uploader("上游课程ID渠道表", type=["xlsx", "csv"])
    period = st.text_input("本期期数", value=f"{datetime.now().strftime('%m%d')}期")

ready = orders_file is not None and upstream_file is not None
generate = st.button("生成汇总", type="primary", disabled=not ready)

if not ready:
    st.info("请上传订单导出 Excel 和上游课程ID渠道表。")

if generate:
    try:
        with st.spinner("正在生成稳定版汇总..."):
            result = process_uploads_stable(orders_file=orders_file, upstream_file=upstream_file)

        st.success("汇总生成完成")

        metric_cols = st.columns(5)
        metric_names = ["原始订单数", "状态筛选后", "渠道匹配成功", "商品ID匹配成功", "最终纳入统计"]
        for col, name in zip(metric_cols, metric_names):
            col.metric(name, int(result.metrics.get(name, 0)))

        st.divider()
        show_preview(result.sheets, "按渠道张数汇总", "按渠道张数汇总预览")
        show_preview(result.sheets, "按老师_年级_卡型汇总", "按老师、年级、卡型汇总预览")
        show_preview(result.sheets, "老师转化简表", "老师转化简表")
        show_preview(result.sheets, "渠道年级汇总", "渠道年级汇总")
        show_preview(result.sheets, "有效订单明细", "有效订单明细预览")

        st.download_button(
            "下载 Excel",
            data=result.excel_bytes,
            file_name=f"转化数据自动汇总_稳定版_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
        )

        try:
            template_bytes, template_diagnostics_bytes = build_teacher_template_outputs(result.sheets["有效订单明细"], period)
            st.download_button(
                "下载主讲转化数据模板版 Excel",
                data=template_bytes,
                file_name=f"主讲转化数据_{period}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="secondary",
            )
            st.download_button(
                "下载主讲转化数据模板版诊断 Excel",
                data=template_diagnostics_bytes,
                file_name=f"主讲转化数据_{period}_诊断.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="secondary",
            )
        except FileNotFoundError:
            st.warning("未找到 templates/主讲转化数据模板.xlsx，请把固定模板放入该目录。")
        except TemplateExportError as exc:
            st.warning(str(exc))
        except Exception as exc:
            st.warning(f"主讲转化数据模板版生成失败：{exc}")

    except StableConfigError as exc:
        st.error(str(exc))
    except Exception as exc:
        st.exception(exc)
