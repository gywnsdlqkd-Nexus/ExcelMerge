# -*- coding: utf-8 -*-
"""폴더 병합 순수 복사 로직(copy_pairs) 테스트 — 비동기 워커에서 분리된 부분."""
import os

from excelmerge.workers import copy_pairs


def test_copies_creating_dirs(tmp_path):
    src = tmp_path / "src.txt"
    src.write_text("new", encoding="utf-8")
    dst = tmp_path / "out" / "dst.txt"          # 아직 없는 대상(디렉터리도 없음)

    done, fails, merged = copy_pairs([(str(src), str(dst), "out/dst.txt")])

    assert done == 1 and not fails
    assert merged == ["out/dst.txt"]
    assert dst.read_text(encoding="utf-8") == "new"
    assert not os.path.exists(str(dst) + ".bak")   # 백업 비활성


def test_overwrite_no_bak(tmp_path):
    """기존 대상을 덮어쓸 때 .bak 백업을 만들지 않는다(사용자 요청으로 제거)."""
    src = tmp_path / "src.txt"; src.write_text("new", encoding="utf-8")
    dst = tmp_path / "dst.txt"; dst.write_text("old", encoding="utf-8")

    done, fails, merged = copy_pairs([(str(src), str(dst), "dst.txt")])

    assert done == 1 and not fails
    assert dst.read_text(encoding="utf-8") == "new"
    assert not os.path.exists(str(dst) + ".bak"), ".bak 를 만들면 안 됨(백업 비활성)"


def test_skips_empty_src_and_collects_fails(tmp_path):
    ok_src = tmp_path / "ok.txt"; ok_src.write_text("x", encoding="utf-8")
    pairs = [
        ("", str(tmp_path / "skip.txt"), "skip.txt"),           # 빈 src → 스킵
        (str(tmp_path / "missing.txt"), str(tmp_path / "d.txt"), "d.txt"),  # 없는 src → 실패
        (str(ok_src), str(tmp_path / "ok_copy.txt"), "ok_copy.txt"),
    ]
    done, fails, merged = copy_pairs(pairs)

    assert done == 1
    assert merged == ["ok_copy.txt"]
    assert len(fails) == 1 and fails[0].startswith("d.txt:")
    assert not os.path.exists(str(tmp_path / "skip.txt"))


def test_progress_callback(tmp_path):
    srcs = []
    for i in range(3):
        p = tmp_path / f"s{i}.txt"; p.write_text(str(i), encoding="utf-8"); srcs.append(p)
    pairs = [(str(p), str(tmp_path / f"o{i}.txt"), f"o{i}.txt") for i, p in enumerate(srcs)]
    seen = []
    copy_pairs(pairs, progress=lambda d, t: seen.append((d, t)))
    assert seen and seen[-1] == (3, 3)


# ── 읽기 전용 원본(P4 동기화만 된 파일) — 속성이 대상으로 옮겨지면 안 된다(검수 folder-01) ──

import stat

import pytest


def _make_ro(p):
    os.chmod(str(p), stat.S_IREAD)


@pytest.fixture
def _restore_writable():
    """tmp_path 정리가 읽기 전용 파일에서 막히지 않도록 끝나면 쓰기 가능으로 되돌린다."""
    paths = []
    yield paths
    for p in paths:
        try:
            os.chmod(str(p), stat.S_IREAD | stat.S_IWRITE)
        except OSError:
            pass


def test_readonly_src_keeps_existing_dst_writable(tmp_path, _restore_writable):
    """원본이 읽기 전용이어도, 쓰기 가능하던 대상은 병합 뒤에도 쓰기 가능하다."""
    src = tmp_path / "A" / "t.xlsx"; src.parent.mkdir(); src.write_bytes(b"new")
    dst = tmp_path / "B" / "t.xlsx"; dst.parent.mkdir(); dst.write_bytes(b"old")
    _make_ro(src); _restore_writable.append(src)

    done, fails, merged = copy_pairs([(str(src), str(dst), "t.xlsx")])

    assert done == 1 and not fails
    assert dst.read_bytes() == b"new"
    assert os.access(str(dst), os.W_OK), "대상이 원본의 읽기 전용 속성을 물려받음"
    assert not os.access(str(src), os.W_OK)    # 원본 속성은 그대로


def test_readonly_src_new_dst_is_writable(tmp_path, _restore_writable):
    """대상에 없던 파일을 새로 만들 때도 쓰기 가능으로 생긴다."""
    src = tmp_path / "A" / "newA.xlsx"; src.parent.mkdir(); src.write_bytes(b"x")
    _make_ro(src); _restore_writable.append(src)
    dst = tmp_path / "B" / "sub" / "newA.xlsx"

    done, fails, _ = copy_pairs([(str(src), str(dst), "sub/newA.xlsx")])

    assert done == 1 and not fails
    assert os.access(str(dst), os.W_OK)


def test_readonly_src_second_merge_not_blocked(tmp_path, _restore_writable):
    """같은 파일을 두 번 병합해도(원본 수정 후 재병합) 두 번째가 권한 오류로 막히지 않는다."""
    src = tmp_path / "A" / "t.xlsx"; src.parent.mkdir(); src.write_bytes(b"v1")
    dst = tmp_path / "B" / "t.xlsx"; dst.parent.mkdir(); dst.write_bytes(b"old")
    _make_ro(src); _restore_writable.append(src)
    copy_pairs([(str(src), str(dst), "t.xlsx")])

    os.chmod(str(src), stat.S_IREAD | stat.S_IWRITE)
    src.write_bytes(b"v2")
    _make_ro(src)
    done, fails, _ = copy_pairs([(str(src), str(dst), "t.xlsx")])

    assert done == 1 and not fails, fails
    assert dst.read_bytes() == b"v2"


def test_readonly_dst_fails_without_touching_content(tmp_path, _restore_writable):
    """대상이 읽기 전용(P4 미체크아웃)이면 기존처럼 실패 목록에 들어가고 내용 · 속성은 그대로다."""
    src = tmp_path / "s.txt"; src.write_bytes(b"new")
    dst = tmp_path / "d.txt"; dst.write_bytes(b"old")
    _make_ro(dst); _restore_writable.append(dst)

    done, fails, merged = copy_pairs([(str(src), str(dst), "d.txt")])

    assert done == 0 and merged == []
    assert len(fails) == 1 and fails[0].startswith("d.txt:")
    assert dst.read_bytes() == b"old"
    assert not os.access(str(dst), os.W_OK)
