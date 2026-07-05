import pandas as pd
import numpy as np
import warnings

warnings.filterwarnings('ignore')


class MomentumBacktest:
    """正股动量/反转双模式转债策略回测。

    策略信号：基础筛选后，按正股近 momentum_window 日涨跌幅排序，
    取 top_pct 比例（至少 1 只）等权持有。方向由外部择时信号决定：
    signal_path 文件（两列：日期、0/1）中，信号日取该日期（或其前最近
    日期）对应的值——0 买动量最高的前 top_pct（动量策略），
    1 买动量最低的后 top_pct（反转策略）；无信号文件或日期早于
    首条记录时按 0（动量）处理。

    交易口径：每 rebalance_period 个交易日在【收盘】按策略条件筛选产生信号，
    但当日不交易，于【次日开盘】换仓（卖出旧组合 + 等权买入新组合），
    以模拟理想状态下的真实执行，避免用当日收盘价选券又赚当日收益的前视偏差。
    """

    def __init__(self, data_path, signal_path=None, start_date='2018-01-01',
                 end_date=None, rebalance_period=20, momentum_window=20,
                 top_pct=0.2):
        self.data_path = data_path
        self.signal_path = signal_path
        self.start_date = pd.to_datetime(start_date)
        self.end_date = pd.to_datetime(end_date) if end_date else None
        self.rebalance_period = rebalance_period
        self.momentum_window = momentum_window
        self.top_pct = top_pct
        self.data = self._load_data(data_path)
        self.flag_series = self._load_signal(signal_path)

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

        print(f"回测区间: {self.trade_dates[0].strftime('%Y-%m-%d')} 至 "
              f"{self.trade_dates[-1].strftime('%Y-%m-%d')}")
        print(f"交易日数量: {len(self.trade_dates)}")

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

        # 动量信号：正股近 momentum_window 日涨跌幅（信号日收盘可得，无前视）
        df = df.sort_values(['code', 'trade_date'])
        df['close_stk'] = pd.to_numeric(df['close_stk'], errors='coerce')
        df['momentum'] = df.groupby('code')['close_stk'].transform(
            lambda x: x / x.shift(self.momentum_window) - 1
        )
        print(f"数据加载完成，共{df['code'].nunique()}只转债，"
              f"{df['trade_date'].nunique()}个交易日")
        return df

    def _load_signal(self, signal_path):
        """读取择时信号文件（两列：日期、0/1），返回以日期为索引的Series。

        兼容有/无表头：首列解析不出日期的行（如表头行）会被丢弃。
        """
        if signal_path is None:
            print("未提供择时信号文件，全程执行动量策略")
            return None
        raw = pd.read_excel(signal_path, header=None)
        dates = pd.to_datetime(raw.iloc[:, 0], errors='coerce')
        flags = pd.to_numeric(raw.iloc[:, 1], errors='coerce')
        valid = dates.notna() & flags.notna()
        s = pd.Series(flags[valid].astype(int).values,
                      index=dates[valid]).sort_index()
        print(f"择时信号加载完成，共{len(s)}条，区间 "
              f"{s.index[0].strftime('%Y-%m-%d')} 至 "
              f"{s.index[-1].strftime('%Y-%m-%d')}，"
              f"其中反转(1)信号 {int((s == 1).sum())} 条")
        return s

    def _get_flag(self, date):
        """取信号日对应的择时标志：该日期或其前最近日期的值；缺失按0（动量）"""
        if self.flag_series is None:
            return 0
        v = self.flag_series.asof(date)
        return int(v) if pd.notna(v) else 0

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

    def _select_portfolio(self, df_filtered, flag=0):
        """筛选后按正股动量取 top_pct 作为组合成分。

        flag=0 取动量最高的前 top_pct（动量策略）；
        flag=1 取动量最低的后 top_pct（反转策略）。
        """
        df_valid = df_filtered.dropna(subset=['momentum'])
        if len(df_valid) == 0:
            return df_valid
        n_select = max(1, int(np.ceil(len(df_valid) * self.top_pct)))
        if flag == 1:
            return df_valid.nsmallest(n_select, 'momentum')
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
        rebalance_counter = 0
        period_id = 0                 # 持仓周期编号（每次开盘换仓 +1）
        nav = 1.0

        n_days = len(self.trade_dates)

        for i, date in enumerate(self.trade_dates):
            df_date = self.data_by_date.get(date)
            prev_nav = nav
            executed_today = False

            # ---- (1) 若昨日有信号，今日开盘执行换仓 ----
            if pending_codes is not None:
                executed_today = True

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
                n = len(pending_codes)
                per_w = nav_open / n
                new_positions = {}
                for code in pending_codes:
                    intr = self._intraday(df_date, code)
                    contrib_records.append({
                        'date': date, 'code': code, 'period_id': period_id,
                        'ret': intr, 'contrib': per_w * intr
                    })
                    new_positions[code] = per_w * (1 + intr)

                positions = new_positions
                nav = sum(positions.values())
                pending_codes = None

            # ---- (2) 普通持有日：收盘到收盘，权重自然漂移 ----
            elif positions:
                total_mv = sum(positions.values())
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
            need_signal = (i == 0) or (rebalance_counter >= self.rebalance_period)
            if need_signal and (i + 1 < n_days):
                flag = self._get_flag(date)
                filtered = self._filter_universe(df_date)
                selected = self._select_portfolio(filtered, flag)
                if len(selected) > 0:
                    old_codes = set(positions.keys())
                    new_codes = list(selected.index)
                    pending_codes = new_codes
                    rebalance_records.append({
                        'signal_date': date,
                        'exec_date': self.trade_dates[i + 1],
                        'flag': flag,
                        'mode': '反转' if flag == 1 else '动量',
                        'n_universe': len(df_date),
                        'n_filtered': len(filtered),
                        'n_selected': len(selected),
                        'codes_in': set(new_codes) - old_codes,
                        'codes_out': old_codes - set(new_codes),
                        'turnover': len(
                            (set(new_codes) - old_codes) | (old_codes - set(new_codes))
                        ) / max(len(set(new_codes) | old_codes), 1)
                    })
                rebalance_counter = 0
            else:
                rebalance_counter += 1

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
        print(f"\n策略: 正股动量/反转双模式 (近{self.momentum_window}日涨跌幅, "
              f"{self.top_pct:.0%}比例, 等权)")
        print(f"择时: 信号0买动量前{self.top_pct:.0%}，信号1买动量后{self.top_pct:.0%}")
        n_rev = sum(1 for r in self.rebalance_records if r['flag'] == 1)
        print(f"调仓模式分布: 动量 {len(self.rebalance_records) - n_rev} 次, "
              f"反转 {n_rev} 次")
        print(f"执行: 信号日收盘筛选，次日开盘换仓")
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
                  f"执行日: {rec['exec_date'].strftime('%Y-%m-%d')} "
                  f"[{rec['mode']}]")
            print(f"  全市场: {rec['n_universe']}只 → 筛选后: {rec['n_filtered']}只 → "
                  f"入选: {rec['n_selected']}只")
            print(f"  换手率: {rec['turnover']:.2%}")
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
        nav_path = os.path.join(output_dir, 'momentum_nav.csv')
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
                'flag': rec['flag'],
                'mode': rec['mode'],
                'n_universe': rec['n_universe'],
                'n_filtered': rec['n_filtered'],
                'n_selected': rec['n_selected'],
                'turnover': rec['turnover'],
                'n_codes_in': len(rec['codes_in']),
                'n_codes_out': len(rec['codes_out']),
                'codes_in': ';'.join(str(c) for c in rec['codes_in']),
                'codes_out': ';'.join(str(c) for c in rec['codes_out'])
            })
        rebalance_df = pd.DataFrame(rebalance_rows)

        metrics_path = os.path.join(output_dir, 'momentum_metrics.xlsx')
        with pd.ExcelWriter(metrics_path, engine='openpyxl') as writer:
            metrics_df.to_excel(writer, sheet_name='整体指标', index=False)
            yearly.to_excel(writer, sheet_name='分年度指标', index=False)
            rebalance_df.to_excel(writer, sheet_name='调仓记录', index=False)
        print(f"绩效指标及调仓记录已保存: {metrics_path}")

        # 3. 每日持仓
        holdings_df = self.export_daily_holdings()
        holdings_path = os.path.join(output_dir, 'momentum_daily_holdings.csv')
        holdings_df.to_csv(holdings_path, index=False, encoding='utf-8-sig')
        print(f"每日持仓已保存: {holdings_path}")

        # 4. 个券持仓贡献明细
        contrib_path = os.path.join(output_dir, 'momentum_bond_contribution.csv')
        self.export_bond_contribution(contrib_path)

        print(f"\n所有结果已保存至目录: {output_dir}")


if __name__ == '__main__':
    bt = MomentumBacktest(
        data_path=r"D:\Desktop\转债PPT\cb_data.csv",
        signal_path=r"D:\Desktop\转债PPT\date.xlsx",
        start_date='2018-01-01',
        end_date=None,
        rebalance_period=20,
        momentum_window=20,
        top_pct=0.2
    )

    bt.run()
    bt.print_report()
    bt.print_rebalance_log(last_n=5)
    bt.save_results()
