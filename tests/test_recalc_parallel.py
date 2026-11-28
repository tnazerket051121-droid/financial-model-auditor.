"""recalc_many: параллельный режим даёт те же результаты в том же порядке."""
import time

import pytest

import recalc


@pytest.mark.slow
def test_parallel_equals_serial(info, by_label, model_path):
    sc = info["scenario"]["cell"]
    brent = by_label["Scenario multiplier"]
    cases = [{sc: "Base", brent["target"]: {"mode": "mult", "value": 0.7 + 0.025 * i}} for i in range(24)]
    out = info["outputs"] | {"discount": info["discount"]["cell"]}

    t = time.time(); par = recalc.recalc_many(cases, model_path, outputs=out, workers=4); t_par = time.time() - t
    t = time.time(); ser = recalc.recalc_many(cases, model_path, outputs=out, workers=1); t_ser = time.time() - t
    print(f"\n24 прогона: последовательно {t_ser:.0f} с, параллельно (4) {t_par:.0f} с, "
          f"ускорение ×{t_ser / t_par:.1f}")
    assert [r["npv"] for r in par] == pytest.approx([r["npv"] for r in ser], abs=1e-9)
    npv = [r["npv"] for r in par]
    assert npv == sorted(npv)                    # Brent растёт -> NPV растёт: порядок сохранён
