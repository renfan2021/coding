import pandas as pd
import numpy as np
import warnings

warnings.filterwarnings('ignore')


class MomentumBacktest:
    """转债价格动量策略回测。

    策略信号：基础筛选后，按转债自身收盘价 close 的近 momentum_window 日
    涨跌幅排序，取动量最高的前 top_pct 比例（至少 1 只）等权持有。
    转债自身价格不除权，因此该信号不受正股送转/除息造成的假跌影响。

    交易口径：每 rebalance_period 个交易日在【收盘】按策略条件筛选产生信号，
    但当日不交易，于【次日开盘】换仓（卖出旧组合 + 等权买入新组合），
    以模拟理想状态下的真实执行，避免用当日收盘价选券又赚当日收益的前视偏差。
    信号日之间的间隔严格为 rebalance_period 个交易日；若当日筛不出组合，
    则次日继续尝试，不消耗调仓周期。执行日剔除买不到的券（停牌/无开盘价/
    零成交），在可买券中重新等权；若全部买不到则顺延一日、旧组合继续持有。
    """

    # 动量取自转债自身收盘价；结果文件统一前缀
    SIGNAL_COL = 'close'
    OUTPUT_PREFIX = 'cb_momentum'

    def __init__(self, data_path, start_date='2018-01-01', end_date=None,
                 rebalance_period=20, momentum_window=20, top_pct=0.1):
        self.data_path = data_path
        self.start_date = pd.to_datetime(start_date)
        self.end_date = pd.to_datetime(end_date) if end_date else None
        self.rebalance_period = rebalance_period
        self.momentum_window = momentum_window
        self.top_pct = top_pct
        self.data = self._load_data(data_path)

        self.trade_dates = sorted(self.data['trade_date'].unique())
        self.trade_dates = [d for d in self.trade_dates if d >= self.start_date]
        if self.end_date:
            self.trade_dates = [d for d in self.trade_dates if d <= self.end_date]

        # ---- 预切片 + 索引映射，避免主循环重复全表扫描 ----
        # 每个交易日一张以 code 为索引的表（drop=False 保留 code 列供筛选）
        self.data_by_date = {
            d: g.set_index('code', drop=False)
            for d, g in self.data.groupby('trade_date')
        }
        self.date_to_idx = {d: i for i, d in enumerate(self.trade_dates)}
        # code -> name 映射，归因导出时取名用
        self.code_name = (
            self.data.drop_duplicates('code').set_index('code')['name'].to_dict()
        )

        print(f"策略: {self.strategy_name()}")
        print(f"回测区间: {self.trade_dates[0].strftime('%Y-%m-%d')} 至 "
              f"{self.trade_dates[-1].strftime('%Y-%m-%d')}")
        print(f"交易日数量: {len(self.trade_dates)}")

    def strategy_name(self):
        return (f"转债价格动量策略 (近{self.momentum_window}日涨跌幅 "
                f"Top {self.top_pct:.0%}, 等权)")

    def _load_data(self, data_path):
        print("加载数据...")
        df = pd.read_csv(data_path)
        df['trade_date'] = pd.to_datetime(df['trade_date'])
        numeric_cols = ['pre_close', 'open', 'high', 'low', 'close', 'pct_chg',
                        'vol', 'amount', 'remain_size', 'list_days', 'conv_value',
                        'conv_prem', 'dblow', 'ytm', 'turnover']
        for col in numeric_cols:
            if col in df.columns:
                df[col] = pd.to_numeric(df[col], errors='coerce')

        # 动量信号：转债自身收盘价近 momentum_window 日涨跌幅
        #（信号日收盘即可得，无前视）
        if self.SIGNAL_COL not in df.columns:
            raise KeyError(f"计算动量需要数据列 '{self.SIGNAL_COL}'，"
                           f"但 {data_path} 中不存在")
        df = df.sort_values(['code', 'trade_date'])
        df['momentum'] = df.groupby('code')[self.SIGNAL_COL].transform(
            lambda x: x / x.shift(self.momentum_window) - 1
        )
        print(f"数据加载完成，共{df['code'].nunique()}只转债，"
              f"{df['trade_date'].nunique()}个交易日")
        return df

    # ------------------------------------------------------------------ #
    #  样本筛选                                                           #
    # ------------------------------------------------------------------ #
    def _filter_universe(self, df_date):
        """按策略条件筛选样本（在【信号日收盘】数据上执行）"""
        valid_ratings = ['AAA', 'AA+', 'AA', 'AA-', 'A+']
        mask = df_date['rating'].isin(valid_ratings)
        mask &= df_date['remain_size'] >= 1
        mask &= ~df_date['name_stk'].str.contains('ST', na=False)
        mask &= ~df_date['is_call'].isin(['公告到期赎回', '公告实施强赎'])
        mask &= df_date['list_days'] > 10
        mask &= df_date['close'] >= 80
        return df_date[mask]

    def _select_portfolio(self, df_filtered):
        """筛选后取动量最高的前 top_pct 作为组合成分。

        dropna 保证入选券的 momentum_window 窗口数据完整，因此上市天数不足的
        次新券即使通过了 list_days 筛选也不会入选。
        """
        df_valid = df_filtered.dropna(subset=['momentum'])
        if len(df_valid) == 0:
            return df_valid
        n_select = max(1, int(np.ceil(len(df_valid) * self.top_pct)))
        return df_valid.nlargest(n_select, 'momentum')

    # ------------------------------------------------------------------ #
    #  价格取数（NaN安全；停牌/退市当日无成交即延续，收益记0）            #
    # ------------------------------------------------------------------ #
    def _val(self, df_date, code, col):
        if df_date is None or code not in df_date.index:
            return np.nan
        return df_date.at[code, col]

    def _pct(self, df_date, code):
        """普通持有日：收盘到收盘涨跌幅"""
        v = self._val(df_date, code, 'pct_chg')
        return v if pd.notna(v) else 0.0

    def _overnight(self, df_date, code):
        """隔夜段：上一收盘 -> 当日开盘（旧组合开盘卖出）"""
        o = self._val(df_date, code, 'open')
        pc = self._val(df_date, code, 'pre_close')
        if pd.notna(o) and pd.notna(pc) and pc != 0:
            return o / pc - 1
        return 0.0

    def _intraday(self, df_date, code):
        """日内段：当日开盘 -> 当日收盘（新组合开盘买入）"""
        o = self._val(df_date, code, 'open')
        c = self._val(df_date, code, 'close')
        if pd.notna(o) and pd.notna(c) and o != 0:
            return c / o - 1
        # 开盘缺失则以上一收盘近似买入价（退化为全天涨跌）
        pc = self._val(df_date, code, 'pre_close')
        if pd.notna(pc) and pd.notna(c) and pc != 0:
            return c / pc - 1
        return 0.0

    def _is_tradable(self, df_date, code):
        """执行日能否按开盘价买入：需有当日行情、有效开盘价、当日有成交。

        用于换仓时剔除停牌/无行情的入选券，避免把资金分配给一只买不到的
        标的（其收益会被记为 0，等价于隐性持有现金）。
        """
        if df_date is None or code not in df_date.index:
            return False
        o = self._val(df_date, code, 'open')
        if not pd.notna(o) or o <= 0:
            return False
        # vol 缺失时不作判断，避免误杀；仅在明确为 0 时判定不可交易
        if 'vol' in df_date.columns:
            v = df_date.at[code, 'vol']
            if pd.notna(v) and v <= 0:
                return False
        return True

    # ------------------------------------------------------------------ #
    #  回测主循环                                                         #
    # ------------------------------------------------------------------ #
    def run(self):
        print("\n开始回测...")
        nav_records = []
        rebalance_records = []
        daily_holdings = []
        contrib_records = []          # 逐日逐券贡献明细，用于归因（按构造严格对账）

        positions = {}                # {code: market_value}，以NAV为单位，估值于上一收盘
        pending_codes = None          # 信号日产生、待次日开盘执行的目标持仓
        pending_record = None         # 与 pending_codes 对应的调仓记录，执行时回填
        last_signal_idx = None        # 上一次成功产生信号的交易日序号（调仓时钟锚点）
        period_id = 0                 # 持仓周期编号（每次开盘换仓 +1）
        nav = 1.0

        n_days = len(self.trade_dates)

        for i, date in enumerate(self.trade_dates):
            df_date = self.data_by_date.get(date)
            prev_nav = nav

            # ---- (1) 若昨日有信号，今日开盘执行换仓 ----
            # 剔除执行日买不到的券（停牌/无开盘价/零成交），在可买券中重新等权，
            # 否则这部分资金收益记 0，相当于回测里凭空持有了现金
            tradable, skipped = [], set()
            if pending_codes is not None:
                tradable = [c for c in pending_codes
                            if self._is_tradable(df_date, c)]
                skipped = set(pending_codes) - set(tradable)

            if tradable:
                # (a) 旧组合隔夜收益后于开盘卖出
                old_period = period_id
                nav_open = 0.0
                for code, mv in positions.items():
                    ov = self._overnight(df_date, code)
                    contrib_records.append({
                        'date': date, 'code': code, 'period_id': old_period,
                        'ret': ov, 'contrib': mv * ov
                    })
                    nav_open += mv * (1 + ov)
                if not positions:
                    nav_open = prev_nav

                # (b) 开盘等权买入新组合，吃日内收益至收盘
                period_id += 1
                per_w = nav_open / len(tradable)
                new_positions = {}
                for code in tradable:
                    intr = self._intraday(df_date, code)
                    contrib_records.append({
                        'date': date, 'code': code, 'period_id': period_id,
                        'ret': intr, 'contrib': per_w * intr
                    })
                    new_positions[code] = per_w * (1 + intr)

                positions = new_positions
                nav = sum(positions.values())

                if pending_record is not None:
                    pending_record['exec_date'] = date      # 回填实际执行日
                    pending_record['n_executed'] = len(tradable)
                    pending_record['codes_skipped'] = skipped
                pending_codes = None
                pending_record = None

            # ---- (2) 普通持有日：收盘到收盘，权重自然漂移 ----
            # 入选券全部不可交易时（极端情况）不换仓，旧组合照常持有，
            # pending_codes 保留至下一交易日重试
            elif positions:
                new_positions = {}
                for code, mv in positions.items():
                    pct = self._pct(df_date, code)
                    contrib_records.append({
                        'date': date, 'code': code, 'period_id': period_id,
                        'ret': pct, 'contrib': mv * pct
                    })
                    new_positions[code] = mv * (1 + pct)
                positions = new_positions
                nav = sum(positions.values())
            # else: 空仓（如首日），nav 不变

            # ---- (3) 信号日收盘筛选，标记次日开盘执行 ----
            # 调仓时钟以「上一次成功产生信号的交易日」为锚，信号间隔严格等于
            # rebalance_period 个交易日（旧的计数器写法会多出 1 天）
            need_signal = (last_signal_idx is None) or \
                          (i - last_signal_idx >= self.rebalance_period)
            if need_signal and (i + 1 < n_days):
                filtered = self._filter_universe(df_date)
                selected = self._select_portfolio(filtered)
                if len(selected) > 0:
                    old_codes = set(positions.keys())
                    new_codes = list(selected.index)
                    pending_codes = new_codes
                    pending_record = {
                        'signal_date': date,
                        'exec_date': self.trade_dates[i + 1],
                        'n_universe': len(df_date),
                        'n_filtered': len(filtered),
                        'n_selected': len(selected),
                        'n_executed': 0,
                        'codes_in': set(new_codes) - old_codes,
                        'codes_out': old_codes - set(new_codes),
                        'codes_skipped': set(),
                        'turnover': len(
                            (set(new_codes) - old_codes) | (old_codes - set(new_codes))
                        ) / max(len(set(new_codes) | old_codes), 1)
                    }
                    rebalance_records.append(pending_record)
                    # 仅在成功选出组合时推进调仓时钟；选券为空则次日继续尝试，
                    # 不再白白消耗一整个调仓周期
                    last_signal_idx = i

            nav_records.append({
                'date': date,
                'nav': nav,
                'daily_return': nav / prev_nav - 1,
                'n_holdings': len(positions)
            })
            daily_holdings.append({
                'date': date,
                'codes': list(positions.keys()) if positions else []
            })

        self.nav_df = pd.DataFrame(nav_records)
        self.nav_df['date'] = pd.to_datetime(self.nav_df['date'])
        self.nav_df.set_index('date', inplace=True)
        self.rebalance_records = rebalance_records
        self.daily_holdings = daily_holdings
        self.contrib_df = pd.DataFrame(contrib_records)

        print(f"回测完成，最终净值: {nav:.4f}")
        print(f"调仓次数: {len(rebalance_records)}")
        return self.nav_df

    # ------------------------------------------------------------------ #
    #  绩效指标                                                           #
    # ------------------------------------------------------------------ #
    def calc_metrics(self):
        df = self.nav_df.copy()
        returns = df['daily_return']

        metrics = {}
        metrics['总收益率'] = df['nav'].iloc[-1] / df['nav'].iloc[0] - 1
        n_years = len(df) / 252
        metrics['年化收益率'] = (1 + metrics['总收益率']) ** (1 / n_years) - 1
        metrics['年化波动率'] = returns.std() * np.sqrt(252)
        rf_daily = 0.03 / 252
        metrics['夏普比率'] = (returns.mean() - rf_daily) / returns.std() * np.sqrt(252) \
            if returns.std() > 0 else 0
        metrics['胜率'] = (returns > 0).sum() / (returns != 0).sum() \
            if (returns != 0).sum() > 0 else 0

        cummax = df['nav'].cummax()
        drawdown = (df['nav'] - cummax) / cummax
        metrics['最大回撤'] = drawdown.min()
        metrics['收益回撤比'] = metrics['年化收益率'] / abs(metrics['最大回撤']) \
            if metrics['最大回撤'] != 0 else 0

        max_dd_end = drawdown.idxmin()
        max_dd_start = df['nav'].loc[:max_dd_end].idxmax()
        metrics['最大回撤起始'] = max_dd_start
        metrics['最大回撤结束'] = max_dd_end

        metrics['平均持仓数'] = df['n_holdings'].mean()
        metrics['调仓次数'] = len(self.rebalance_records)

        self.metrics = metrics
        return metrics

    def calc_yearly_metrics(self):
        df = self.nav_df.copy()
        df['year'] = df.index.year
        years = sorted(df['year'].unique())

        yearly_results = []
        for year in years:
            year_data = df[df['year'] == year]
            returns = year_data['daily_return']

            year_return = year_data['nav'].iloc[-1] / year_data['nav'].iloc[0] - 1
            volatility = returns.std() * np.sqrt(252)
            rf_daily = 0.03 / 252
            sharpe = (returns.mean() - rf_daily) / returns.std() * np.sqrt(252) \
                if returns.std() > 0 else 0
            win_rate = (returns > 0).sum() / (returns != 0).sum() \
                if (returns != 0).sum() > 0 else 0

            cummax = year_data['nav'].cummax()
            drawdown = (year_data['nav'] - cummax) / cummax
            max_dd = drawdown.min()

            yearly_results.append({
                '年份': year,
                '收益率': year_return,
                '年化波动率': volatility,
                '夏普比率': sharpe,
                '最大回撤': max_dd,
                '胜率': win_rate,
                '收益回撤比': year_return / abs(max_dd) if max_dd != 0 else 0,
                '平均持仓数': year_data['n_holdings'].mean(),
                '交易天数': len(year_data)
            })

        self.yearly_df = pd.DataFrame(yearly_results)
        return self.yearly_df

    # ------------------------------------------------------------------ #
    #  报告打印                                                           #
    # ------------------------------------------------------------------ #
    def print_report(self):
        metrics = self.calc_metrics()
        yearly = self.calc_yearly_metrics()

        print("\n" + "=" * 60)
        print("               策略回测报告")
        print("=" * 60)
        print(f"\n策略: {self.strategy_name()}")
        print("执行: 信号日收盘筛选，次日开盘换仓")
        print(f"回测区间: {self.nav_df.index[0].strftime('%Y-%m-%d')} 至 "
              f"{self.nav_df.index[-1].strftime('%Y-%m-%d')}")
        print(f"调仓周期: 每{self.rebalance_period}个交易日")

        print("\n" + "-" * 60)
        print("【整体绩效指标】")
        print("-" * 60)
        print(f"  总收益率:       {metrics['总收益率']:>10.2%}")
        print(f"  年化收益率:     {metrics['年化收益率']:>10.2%}")
        print(f"  年化波动率:     {metrics['年化波动率']:>10.2%}")
        print(f"  夏普比率:       {metrics['夏普比率']:>10.2f}")
        print(f"  最大回撤:       {metrics['最大回撤']:>10.2%}")
        print(f"  收益回撤比:     {metrics['收益回撤比']:>10.2f}")
        print(f"  胜率:           {metrics['胜率']:>10.2%}")
        print(f"  平均持仓数:     {metrics['平均持仓数']:>10.1f}")
        print(f"  调仓次数:       {metrics['调仓次数']:>10d}")
        print(f"  最大回撤区间:   {metrics['最大回撤起始'].strftime('%Y-%m-%d')} ~ "
              f"{metrics['最大回撤结束'].strftime('%Y-%m-%d')}")

        print("\n" + "-" * 60)
        print("【分年度绩效】")
        print("-" * 60)
        print(f"{'年份':>6} {'收益率':>8} {'波动率':>8} {'夏普':>6} {'最大回撤':>8} "
              f"{'胜率':>6} {'收益回撤比':>8} {'持仓数':>6}")
        print("-" * 60)
        for _, row in yearly.iterrows():
            print(f"{int(row['年份']):>6} {row['收益率']:>8.2%} {row['年化波动率']:>8.2%} "
                  f"{row['夏普比率']:>6.2f} {row['最大回撤']:>8.2%} {row['胜率']:>6.2%} "
                  f"{row['收益回撤比']:>8.2f} {row['平均持仓数']:>6.1f}")
        print("=" * 60)

    def print_rebalance_log(self, last_n=None):
        records = self.rebalance_records
        if last_n:
            records = records[-last_n:]

        print("\n" + "=" * 60)
        print("               调仓记录")
        print("=" * 60)
        for rec in records:
            print(f"\n信号日: {rec['signal_date'].strftime('%Y-%m-%d')} → "
                  f"执行日: {rec['exec_date'].strftime('%Y-%m-%d')}")
            print(f"  全市场: {rec['n_universe']}只 → 筛选后: {rec['n_filtered']}只 → "
                  f"入选: {rec['n_selected']}只 → 实际买入: {rec['n_executed']}只")
            print(f"  换手率: {rec['turnover']:.2%}")
            if rec['codes_skipped']:
                print(f"  执行日不可交易被剔除: {len(rec['codes_skipped'])}只 "
                      f"({';'.join(str(c) for c in rec['codes_skipped'])})")
            if rec['codes_in']:
                print(f"  新增: {len(rec['codes_in'])}只")
            if rec['codes_out']:
                print(f"  剔除: {len(rec['codes_out'])}只")

    # ------------------------------------------------------------------ #
    #  导出                                                               #
    # ------------------------------------------------------------------ #
    def export_daily_holdings(self, output_path=None):
        """导出每日持仓明细，每行一个交易日，各列为持仓代码"""
        rows = []
        for record in self.daily_holdings:
            row = {'date': record['date']}
            for j, code in enumerate(record['codes'], 1):
                row[f'code_{j}'] = code
            rows.append(row)

        holdings_df = pd.DataFrame(rows).fillna('')
        if output_path:
            holdings_df.to_csv(output_path, index=False, encoding='utf-8-sig')
            print(f"每日持仓已导出至: {output_path}")
        return holdings_df

    def export_bond_contribution(self, output_path=None):
        """导出每只转债的持仓周期、各周期涨跌幅、累计涨跌幅、对组合净值的贡献。

        直接基于主回测逐日逐券贡献聚合：Σ净值贡献 ≡ 最终净值-1，严格对账。
        """
        total_pnl = self.nav_df['nav'].iloc[-1] - 1.0
        cdf = self.contrib_df

        rows = []
        for code, g in cdf.groupby('code'):
            name = self.code_name.get(code, '')
            total_contrib = g['contrib'].sum()

            period_details = []
            cumulative_return = 1.0
            for pid, gp in g.sort_values('date').groupby('period_id'):
                pret = (1 + gp['ret']).prod() - 1
                cumulative_return *= (1 + pret)
                p_start = gp['date'].min().strftime('%Y-%m-%d')
                p_end = gp['date'].max().strftime('%Y-%m-%d')
                period_details.append(f"{p_start}~{p_end}:{pret:.2%}")

            rows.append({
                'code': code,
                'name': name,
                '持仓次数': g['period_id'].nunique(),
                '持仓周期': ' | '.join(period_details),
                '累计涨跌幅': cumulative_return - 1,
                '净值贡献': total_contrib,
                '贡献占比': total_contrib / total_pnl if total_pnl != 0 else 0
            })

        result_df = pd.DataFrame(rows).sort_values(
            '贡献占比', ascending=False).reset_index(drop=True)

        if output_path:
            result_df.to_csv(output_path, index=False, encoding='utf-8-sig')
            print(f"个券贡献明细已导出: {output_path}")
        return result_df

    def save_results(self, output_dir=None):
        import os
        if output_dir is None:
            output_dir = os.path.dirname(self.data_path)
        os.makedirs(output_dir, exist_ok=True)

        # 1. 每日净值
        nav_path = os.path.join(output_dir, f'{self.OUTPUT_PREFIX}_nav.csv')
        self.nav_df.to_csv(nav_path, encoding='utf-8-sig')
        print(f"每日净值已保存: {nav_path}")

        # 2. 绩效指标（整体+分年度）+ 调仓记录 -> 一个Excel
        metrics = self.calc_metrics()
        metrics_export = {k: v for k, v in metrics.items()
                          if not isinstance(v, pd.Timestamp)}
        metrics_export['最大回撤起始'] = metrics['最大回撤起始'].strftime('%Y-%m-%d')
        metrics_export['最大回撤结束'] = metrics['最大回撤结束'].strftime('%Y-%m-%d')
        metrics_df = pd.DataFrame([metrics_export])
        yearly = self.calc_yearly_metrics()

        rebalance_rows = []
        for rec in self.rebalance_records:
            rebalance_rows.append({
                'signal_date': rec['signal_date'].strftime('%Y-%m-%d'),
                'exec_date': rec['exec_date'].strftime('%Y-%m-%d'),
                'n_universe': rec['n_universe'],
                'n_filtered': rec['n_filtered'],
                'n_selected': rec['n_selected'],
                'n_executed': rec['n_executed'],
                'turnover': rec['turnover'],
                'n_codes_in': len(rec['codes_in']),
                'n_codes_out': len(rec['codes_out']),
                'n_codes_skipped': len(rec['codes_skipped']),
                'codes_in': ';'.join(str(c) for c in rec['codes_in']),
                'codes_out': ';'.join(str(c) for c in rec['codes_out']),
                'codes_skipped': ';'.join(str(c) for c in rec['codes_skipped'])
            })
        rebalance_df = pd.DataFrame(rebalance_rows)

        metrics_path = os.path.join(output_dir, f'{self.OUTPUT_PREFIX}_metrics.xlsx')
        with pd.ExcelWriter(metrics_path, engine='openpyxl') as writer:
            metrics_df.to_excel(writer, sheet_name='整体指标', index=False)
            yearly.to_excel(writer, sheet_name='分年度指标', index=False)
            rebalance_df.to_excel(writer, sheet_name='调仓记录', index=False)
        print(f"绩效指标及调仓记录已保存: {metrics_path}")

        # 3. 每日持仓
        holdings_df = self.export_daily_holdings()
        holdings_path = os.path.join(output_dir, f'{self.OUTPUT_PREFIX}_daily_holdings.csv')
        holdings_df.to_csv(holdings_path, index=False, encoding='utf-8-sig')
        print(f"每日持仓已保存: {holdings_path}")

        # 4. 个券持仓贡献明细
        contrib_path = os.path.join(output_dir, f'{self.OUTPUT_PREFIX}_contribution.csv')
        self.export_bond_contribution(contrib_path)

        print(f"\n所有结果已保存至目录: {output_dir}")


if __name__ == '__main__':
    bt = MomentumBacktest(
        data_path=r"D:\Desktop\转债PPT\cb_data.csv",
        start_date='2018-01-01',
        end_date=None,
        rebalance_period=20,
        momentum_window=20,
        top_pct=0.1
    )

    bt.run()
    bt.print_report()
    bt.print_rebalance_log(last_n=5)
    bt.save_results()
