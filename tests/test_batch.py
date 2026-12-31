import converter


def test_recursive_batch_preserves_subdirectories(tmp_path):
    src = tmp_path / "docs"
    dst = tmp_path / "out"
    for name in ("a", "b"):
        (src / name).mkdir(parents=True)
        (src / name / "note.txt").write_text(f"{name}\n", encoding="utf-8")

    assert converter.main([str(src), "--batch", "--recursive", "--to", "md", "-o", str(dst)]) == 0
    assert (dst / "a" / "note.md").read_text(encoding="utf-8") == "a\n"
    assert (dst / "b" / "note.md").read_text(encoding="utf-8") == "b\n"
