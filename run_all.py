"""Run the full pipeline end to end.

    python run_all.py            # everything (~45 min on a laptop: Layer 2 and Layer 3 dominate)
    python run_all.py --skip-dl  # skip the deep-learning forecasting layer

Then rebuild the report and deck: see the Quick start in README.md
"""
import sys

from src import (data_download, build_dataset, curves_pca, layer1_linear, layer3_rl, extensions,
                 futures_check, power, rl_lab, stability, sign_restriction, figures)

if __name__ == "__main__":
    data_download.download_all()
    build_dataset.build()
    curves_pca.build()
    layer1_linear.main()
    if "--skip-dl" not in sys.argv:
        from src import layer2_deep, layer2_utility
        layer2_deep.main()
        layer2_utility.main()       # network trained on the Sharpe ratio (with/without mirror)
    else:
        print("WARNING: --skip-dl reuses the existing results/layer2_*.csv files. They were NOT rebuilt from\n"
              "         the panel just built; extensions, stability and figures will read them as they are.")
    layer3_rl.main()
    sign_restriction.main()        # economic sign restrictions (Campbell-Thompson); before the variant count
    extensions.main()
    futures_check.main()
    power.main()                    # statistical power and the look-ahead test
    rl_lab.main()                   # synthetic-data laboratory for the RL agents
    stability.main()                # stability of the signal-return relationship; what the models learned
    figures.main()
