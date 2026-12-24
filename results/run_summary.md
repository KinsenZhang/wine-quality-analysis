# Run summary

- samples: 6497 (red 1599, white 4898)
- exact duplicate feature rows: 1179
- random-split test RMSE (RandomForest): 0.6117
- binary good-wine ROC-AUC: 0.9253, PR-AUC: 0.8053
- cross-type red->white RMSE: 0.8553
- cross-type white->red RMSE: 1.0520
- random vs group split RMSE: {'group': 0.6851, 'random': 0.6043}
- top feature: alcohol (0.2464)
- ablation: [{'feature_set': 'physical features only', 'n_features': 12, 'rmse_mean': 0.6112402659504529, 'rmse_std': 0.004072969070823439}, {'feature_set': '+ domain ratio features', 'n_features': 16, 'rmse_mean': 0.6093385294862578, 'rmse_std': 0.00571053455474103}]
- dedup: {'n_rows_after_dedup': 5320, 'removed_rows': 1177, 'rmse_mean': 0.6848444582186897, 'rmse_std': 0.014490767223202788}
- seed robustness: {'HistGradientBoosting': 0.6336, 'RandomForest': 0.6123, 'Ridge': 0.7343}
