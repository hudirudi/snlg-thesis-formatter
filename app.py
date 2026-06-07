"""SNLG Thesis Formatter — Streamlit Web App.

Deploy on Streamlit Community Cloud (Linux). No Windows dependencies.
Upload a .docx thesis draft → formatted .docx compliant with
Shaanxi University of Technology thesis standards.
"""

import streamlit as st
import tempfile
import os
import sys

# Ensure scripts/ is importable
sys.path.insert(0, os.path.join(os.path.dirname(__file__), "scripts"))

from format_thesis import run_format_pipeline


# ── Page config ─────────────────────────────────────────────────
st.set_page_config(
    page_title="毕业论文格式排版",
    page_icon="🎓",
    layout="centered",
)

st.title("🎓 陕西理工大学毕业论文格式排版")
st.caption("上传你的论文初稿（.docx），自动按学校规范排版输出标准文档。")

st.divider()


# ── Privacy notice ──────────────────────────────────────────────
with st.expander("🔒 隐私与安全承诺", expanded=False):
    st.markdown("""
    - **临时处理**：上传的文件仅写入服务器临时目录，供排版引擎读取。
    - **处理后立即删除**：输出文件生成后，临时输入和输出文件均通过
      `os.remove()` 从服务器硬盘物理删除。
    - **不留存**：本应用**不会**将你的论文内容存储到任何数据库、对象存储或日志系统。
    - **传输安全**：如需更安全的传输，建议自行部署本应用。
    """)


# ── Sidebar options ─────────────────────────────────────────────
with st.sidebar:
    st.header("⚙️ 排版选项")

    style_map = {
        "自动检测": "auto",
        "理工科 (1, 1.1, 1.1.1)": "stem",
        "文科 (一、(一)、1)": "liberal",
    }
    style_label = st.selectbox(
        "标题编号方案",
        list(style_map.keys()),
        index=0,
    )
    style_value = style_map[style_label]

    st.divider()

    cover_title = st.text_input(
        "覆盖论文题目",
        value="",
        placeholder="留空则使用文档内题目",
    )
    cover_author = st.text_input(
        "覆盖作者姓名",
        value="",
        placeholder="留空则使用文档内作者",
    )

    st.divider()
    st.caption("💡 学校格式修改请编辑 `scripts/config.py`")


# ── File upload ─────────────────────────────────────────────────
uploaded_file = st.file_uploader(
    "📤 上传论文 (.docx)",
    type=["docx"],
    help="仅接受 .docx 格式。如果是 .doc 旧格式，请先用 Word 另存为 .docx。",
)

if uploaded_file is not None:
    file_size_mb = len(uploaded_file.getvalue()) / (1024 * 1024)
    st.caption(f"已上传：**{uploaded_file.name}** ({file_size_mb:.1f} MB)")


# ── Run button ──────────────────────────────────────────────────
run_clicked = st.button(
    "🚀 开始自动化排版",
    type="primary",
    disabled=(uploaded_file is None),
    use_container_width=True,
)


# ── Processing logic ────────────────────────────────────────────
if run_clicked and uploaded_file is not None:
    tmp_in_path = None
    tmp_out_path = None

    try:
        # ── Write uploaded bytes to temp file on disk ──
        with tempfile.NamedTemporaryFile(
            delete=False, suffix=".docx", prefix="thesis_in_"
        ) as tmp_in:
            tmp_in.write(uploaded_file.getvalue())
            tmp_in_path = tmp_in.name

        # ── Create temp output path ──
        tmp_out_fd, tmp_out_path = tempfile.mkstemp(
            suffix=".docx", prefix="thesis_out_"
        )
        os.close(tmp_out_fd)

        # ── Run formatting pipeline ──
        with st.spinner("正在排版，请稍候..."):
            progress = st.progress(0, text="解析文档结构...")

            result = run_format_pipeline(
                input_path=tmp_in_path,
                output_path=tmp_out_path,
                style=style_value,
                cover_title=cover_title.strip() or None,
                cover_author=cover_author.strip() or None,
            )

            progress.progress(100, text="排版完成！")

        if not result["success"]:
            st.error(f"❌ 排版失败：{result.get('error', '未知错误')}")

        else:
            # ── Read output file for download ──
            with open(tmp_out_path, "rb") as f:
                output_bytes = f.read()

            # ── Show results ──
            s = result["stats"]
            st.success("✅ 排版完成！")

            col1, col2, col3 = st.columns(3)
            with col1:
                st.metric("段落数", s.get("paragraphs", "?"))
            with col2:
                st.metric("章数", s.get("chapters", "?"))
            with col3:
                st.metric("参考文献", s.get("references", "?"))

            style_name = "理工科" if s.get("style") == "stem" else "文科"
            st.caption(f"检测标题风格：**{style_name}**")

            # Warnings
            warnings = result.get("warnings", [])
            if warnings:
                with st.expander(f"⚠️ {len(warnings)} 条提醒", expanded=True):
                    for w in warnings:
                        st.info(w)
            else:
                st.caption("✅ 无格式警告")

            # ── Download button ──
            base_name = os.path.splitext(uploaded_file.name)[0]
            download_name = f"{base_name}_规范.docx"

            st.divider()

            st.warning(
                "⚠️ **下载后请务必使用 Word 打开，全选 (Ctrl+A) 并按 F9 键"
                "以更新目录和页码！**",
                icon="⚠️",
            )

            st.download_button(
                label="📥 下载格式化后的论文",
                data=output_bytes,
                file_name=download_name,
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                use_container_width=True,
            )

    except Exception as exc:
        st.error(f"❌ 处理异常：{exc}")

    finally:
        # ── CRITICAL: always delete temp files ──
        if tmp_in_path and os.path.exists(tmp_in_path):
            os.remove(tmp_in_path)
        if tmp_out_path and os.path.exists(tmp_out_path):
            os.remove(tmp_out_path)

        # Double-check: no leftover bytes in memory
        del uploaded_file


# ── Footer ──────────────────────────────────────────────────────
st.divider()
st.caption(
    "Powered by python-docx + lxml | "
    "陕西理工大学毕业论文格式规范 (教〔2025〕24号附件1)"
)
