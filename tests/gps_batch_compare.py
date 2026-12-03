"""Compare the two GPS batch probes (same projects and device configuration)."""
import argparse
import csv
import math
from pathlib import Path

SYNC_PATHS = {
    "路面相机": "RoadImg/SYN/trigger.txt",
    "路面相机 / SYN_ERROR": "RoadImg/SYN_ERROR/trigger.txt",
    "景观相机": "StreetImg/SYN/trigger.txt",
    "景观相机 / SYN_ERROR": "StreetImg/SYN_ERROR/trigger.txt",
}


def manifest(folder):
    with (folder / "results.tsv").open(encoding="utf-8-sig") as stream:
        rows = list(csv.DictReader(stream, delimiter="\t"))
    result = {row["Project"]: row for row in rows}
    if not rows or len(result) != len(rows):
        raise ValueError(f"{folder}: missing or duplicate project rows")
    return result


def gps_rows(folder, name):
    return [line.split() for line in (folder / (name + ".txt")).read_text(encoding="utf-8-sig").splitlines()]


def compare(left, right, expected):
    two_d, qt = manifest(left), manifest(right)
    if set(two_d) != set(qt) or (expected is not None and len(two_d) != expected):
        raise ValueError(f"wrong project coverage: 2D={len(two_d)}, Qt={len(qt)}, expected={expected}")
    for name, a in two_d.items():
        b = qt[name]
        problems = []
        xy, height = 0.0, 0.0
        if (a["Success"], a["Pending"]) != (b["Success"], b["Pending"]):
            problems.append("状态不同")
        elif a["Success"] == "1":
            if SYNC_PATHS.get(a["Sync"], a["Sync"]) != b["Sync"] or a["Gps"].replace("\\", "/") != b["Gps"]:
                problems.append("采用来源不同")
            x, y = gps_rows(left, name), gps_rows(right, name)
            if len(x) != len(y) or len(x) != int(a["Rows"]) or len(y) != int(b["Rows"]):
                problems.append("匹配条数不同")
            else:
                for c, d in zip(x, y):
                    if len(c) != 6 or len(d) != 6:
                        problems.append("成果格式异常")
                        break
                    if c[0] != d[0] or list(map(float, c[4:])) != list(map(float, d[4:])):
                        problems.append("时间、里程或桩号不同")
                        break
                    coords_a, coords_b = list(map(float, c[1:4])), list(map(float, d[1:4]))
                    if not all(map(math.isfinite, coords_a + coords_b)):
                        problems.append("坐标无效")
                        break
                    delta = [abs(i - j) for i, j in zip(coords_a, coords_b)]
                    xy = max(xy, *delta[:2])
                    height = max(height, delta[2])
                # Permit one least-significant output digit of rounding difference.
                if xy > 1.0001e-7 or height > 0.010001:
                    problems.append("坐标差超过末位舍入容差")
        yield {
            "工程": name, "二维常规成功": a["Success"], "二三维常规成功": b["Success"],
            "二维待确认": a["Pending"], "二三维待确认": b["Pending"],
            "同步文件": b["Sync"], "GPS 文件": b["Gps"], "匹配条数": a["Rows"],
            "起点桩号": a["First"], "终点桩号": a["Last"],
            "最大经纬度差（度）": f"{xy:.7f}",
            "最大高程差（米）": f"{height:.2f}",
            "对照结论": "、".join(problems) if problems else "通过",
        }


if __name__ == "__main__":
    cli = argparse.ArgumentParser(description=__doc__)
    cli.add_argument("two_d", type=Path)
    cli.add_argument("qt", type=Path)
    cli.add_argument("report", type=Path)
    cli.add_argument("--expect", type=int)
    cli.add_argument("--require-regular", action="store_true")
    args = cli.parse_args()
    result = list(compare(args.two_d, args.qt, args.expect))
    with args.report.open("w", newline="", encoding="utf-8-sig") as out:
        writer = csv.DictWriter(out, fieldnames=list(result[0]))
        writer.writeheader()
        writer.writerows(result)
    failed = sum(row["对照结论"] != "通过" for row in result)
    matched = sum(row["二维常规成功"] == row["二三维常规成功"] == "1" for row in result)
    points = sum(int(row["匹配条数"]) for row in result if row["二维常规成功"] == "1")
    print(f"Projects: {len(result)}; both regular matches: {matched}; rows: {points}; parity failures: {failed}")
    raise SystemExit(int(failed > 0 or (args.require_regular and matched != len(result))))
