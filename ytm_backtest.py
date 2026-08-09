import os
import time
import pandas as pd
import numpy as np
import warnings

warnings.filterwarnings('ignore')


class LudeBacktest:
    def __init__(self, data_path, start_date='2018-01-01', end_date=None,
                 rebalance_period=20):
        self.data_path = data_path
        self.start_date = pd.to_datetime(start_date)
        self.end_date = pd.to_datetime(end_date) if end_date else None
        self.rebalance_period = rebalance_period
        self.top_pct = 0.1
        self.data = self._load_data(data_path)
        self.trade_dates = [pd.Timestamp(d)
                            for d in sorted(self.data['trade_date'].unique())]
        self.trade_dates = [d for d in self.trade_dates if d >= self.start_date]
        if self.end_date:
            self.trade_dates = [d for d in self.trade_dates if d <= self.end_date]

        # ---- 预切片 + 索引映射 ----
        # 每个交易日一张以 code 为索引的表（drop=False 保留 code 列供筛选使用），
        # 回测主循环与归因导出都按日直接取表，避免对全表反复做布尔扫描。
        self.data_by_date = {
            pd.Timestamp(d): g.set_index('code', drop=False)
            for d, g in self.data.groupby('trade_date')
        }
        # 交易日 -> 下标，替代 list.index() 的线性查找
        self.date_to_idx = {d: i for i, d in enumerate(self.trade_dates)}
        # code -> name 映射，归因导出时取名用
        self.code_name = (
            self.data.drop_duplicates('code').set_index('code')['name'].to_dict()
            if 'name' in self.data.columns else {}
        )

        print(f"回测区间: {self.trade_dates[0].strftime('%Y-%m-%d')} 至 {self.trade_dates[-1].strftime('%Y-%m-%d')}")
        print(f"交易日数量: {len(self.trade_dates)}")

    def _load_data(self, data_path):
        print("加载数据...")
        df = pd.read_csv(data_path)
        df['trade_date'] = pd.to_datetime(df['trade_date'])
        numeric_cols = ['close', 'pct_chg', 'remain_size', 'list_days', 'ytm',
                        'close_stk']
        for col in numeric_cols:
            if col in df.columns:
                df[col] = pd.to_numeric(df[col], errors='coerce')
        print(f"数据加载完成，共{df['code'].nunique()}只转债，{df['trade_date'].nunique()}个交易日")
        return df

    def _filter_universe(self, df_date):
        """按策略条件筛选样本"""
        valid_ratings = ['AAA', 'AA+', 'AA', 'AA-', 'A+']
        mask = df_date['rating'].isin(valid_ratings)
        mask &= df_date['remain_size'] >= 1
        mask &= ~df_date['name_stk'].str.contains('ST', na=False)
        mask &= ~df_date['is_call'].isin(['公告到期赎回', '公告实施强赎'])
        mask &= df_date['list_days'] > 10
        mask &= df_date['close'] >= 80
        mask &= df_date['close_stk'] >= 2
        return df_date[mask]

    def _select_portfolio(self, df_filtered):
        """在筛选后的样本中选择ytm最高的前top_pct作为组合成分"""
        df_valid = df_filtered.dropna(subset=['ytm'])
        n_select = max(1, int(len(df_valid) * self.top_pct))
        return df_valid.nlargest(n_select, 'ytm')

    def run(self):
        """运行回测"""
        print("\n开始回测...")
        nav_records = []
        rebalance_records = []
        daily_holdings = []
        # positions: {code: market_value}，追踪每只券的实际市值
        positions = {}
        nav = 1.0

        for i, date in enumerate(self.trade_dates):
            df_date = self.data_by_date[date]

            # 先用上一交易日收盘后确定的持仓计算当日收益，
            # 避免使用当日收盘数据选券后又计入当日已经发生的涨跌幅。
            if positions:
                total_mv = sum(positions.values())
                portfolio_return = 0.0
                today_index = df_date.index

                new_positions = {}
                for code, mv in positions.items():
                    if code in today_index:
                        pct = df_date.at[code, 'pct_chg']
                        if pd.notna(pct):
                            w = mv / total_mv
                            portfolio_return += w * pct
                            new_positions[code] = mv * (1 + pct)
                        else:
                            new_positions[code] = mv
                    else:
                        new_positions[code] = mv

                positions = new_positions
            else:
                portfolio_return = 0.0

            # 首日尚无持仓，portfolio_return 为0；所有日期统一更新净值，
            # 确保净值与daily_return序列完全一致。
            nav = nav * (1 + portfolio_return)

            # 每rebalance_period个交易日生成一次收盘信号；
            # 当日收盘后完成调仓，新持仓从下一交易日起贡献收益。
            need_rebalance = (i % self.rebalance_period == 0)
            if need_rebalance:
                filtered = self._filter_universe(df_date)
                selected = self._select_portfolio(filtered)

                if len(selected) > 0:
                    old_codes = set(positions.keys())
                    new_codes = set(selected['code'].tolist())

                    # 调仓：等权分配当日收盘后的组合净值
                    n = len(selected)
                    per_weight = nav / n
                    positions = {code: per_weight for code in new_codes}

                    rebalance_records.append({
                        'date': date,
                        'n_universe': len(df_date),
                        'n_filtered': len(filtered),
                        'n_selected': len(selected),
                        'codes_in': new_codes - old_codes,
                        'codes_out': old_codes - new_codes,
                        'turnover': len((new_codes - old_codes) | (old_codes - new_codes)) / max(len(new_codes | old_codes), 1)
                    })

            nav_records.append({
                'date': date,
                'nav': nav,
                'daily_return': portfolio_return,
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

        print(f"回测完成，最终净值: {nav:.4f}")
        print(f"调仓次数: {len(rebalance_records)}")
        return self.nav_df

    def calc_metrics(self):
        """计算绩效指标"""
        df = self.nav_df.copy()
        returns = df['daily_return']

        metrics = {}
        metrics['总收益率'] = df['nav'].iloc[-1] / df['nav'].iloc[0] - 1
        n_years = len(df) / 252
        metrics['年化收益率'] = (1 + metrics['总收益率']) ** (1 / n_years) - 1
        metrics['年化波动率'] = returns.std() * np.sqrt(252)
        rf_daily = 0.03 / 252
        metrics['夏普比率'] = (returns.mean() - rf_daily) / returns.std() * np.sqrt(252) if returns.std() > 0 else 0
        metrics['胜率'] = (returns > 0).sum() / (returns != 0).sum() if (returns != 0).sum() > 0 else 0

        cummax = df['nav'].cummax()
        drawdown = (df['nav'] - cummax) / cummax
        metrics['最大回撤'] = drawdown.min()
        metrics['收益回撤比'] = metrics['年化收益率'] / abs(metrics['最大回撤']) if metrics['最大回撤'] != 0 else 0

        max_dd_end = drawdown.idxmin()
        max_dd_start = df['nav'].loc[:max_dd_end].idxmax()
        metrics['最大回撤起始'] = max_dd_start
        metrics['最大回撤结束'] = max_dd_end

        metrics['平均持仓数'] = df['n_holdings'].mean()
        metrics['调仓次数'] = len(self.rebalance_records)

        self.metrics = metrics
        return metrics

    def calc_yearly_metrics(self):
        """计算每年的绩效指标。

        当年收益率与回撤均以【上一年末净值】为基期：year_data['nav'].iloc[0]
        是当年首个交易日【收盘后】的净值，已含当天涨跌，用它作分母会把每年
        第一天的收益漏掉（而该收益又计入了当年的波动率/夏普/胜率），并导致
        各年收益率连乘对不上总收益率。
        """
        df = self.nav_df.copy()
        df['year'] = df.index.year
        years = sorted(df['year'].unique())

        yearly_results = []
        prev_year_end_nav = 1.0
        for year in years:
            year_data = df[df['year'] == year]
            returns = year_data['daily_return']

            year_end_nav = year_data['nav'].iloc[-1]
            year_return = year_end_nav / prev_year_end_nav - 1
            volatility = returns.std() * np.sqrt(252)
            rf_daily = 0.03 / 252
            sharpe = (returns.mean() - rf_daily) / returns.std() * np.sqrt(252) if returns.std() > 0 else 0
            win_rate = (returns > 0).sum() / (returns != 0).sum() if (returns != 0).sum() > 0 else 0

            # 回撤的峰值同样从上一年末净值起算，年初即回落的情形不会被漏记
            cummax = year_data['nav'].cummax().clip(lower=prev_year_end_nav)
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

            prev_year_end_nav = year_end_nav

        self.yearly_df = pd.DataFrame(yearly_results)
        return self.yearly_df

    def print_report(self):
        """打印回测报告"""
        metrics = self.calc_metrics()
        yearly = self.calc_yearly_metrics()

        print("\n" + "=" * 60)
        print("               策略回测报告")
        print("=" * 60)
        print(f"\n策略: 高YTM转债策略 (基础筛选后按ytm取前{self.top_pct:.0%}, 等权)")
        print(f"筛选: 评级≥A+ / 余额≥1亿 / 正股非ST / 未公告赎回 / 上市>10日 / 转债价≥80 / 正股价≥2")
        print(f"执行: 信号日收盘筛选，按当日收盘价换仓")
        print(f"回测区间: {self.nav_df.index[0].strftime('%Y-%m-%d')} 至 {self.nav_df.index[-1].strftime('%Y-%m-%d')}")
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
        print(f"  最大回撤区间:   {metrics['最大回撤起始'].strftime('%Y-%m-%d')} ~ {metrics['最大回撤结束'].strftime('%Y-%m-%d')}")

        print("\n" + "-" * 60)
        print("【分年度绩效】")
        print("-" * 60)
        print(f"{'年份':>6} {'收益率':>8} {'波动率':>8} {'夏普':>6} {'最大回撤':>8} {'胜率':>6} {'收益回撤比':>8} {'持仓数':>6}")
        print("-" * 60)
        for _, row in yearly.iterrows():
            print(f"{int(row['年份']):>6} {row['收益率']:>8.2%} {row['年化波动率']:>8.2%} "
                  f"{row['夏普比率']:>6.2f} {row['最大回撤']:>8.2%} {row['胜率']:>6.2%} "
                  f"{row['收益回撤比']:>8.2f} {row['平均持仓数']:>6.1f}")
        print("=" * 60)

    def print_rebalance_log(self, last_n=None):
        """打印调仓记录"""
        records = self.rebalance_records
        if last_n:
            records = records[-last_n:]

        print("\n" + "=" * 60)
        print("               调仓记录")
        print("=" * 60)
        for rec in records:
            print(f"\n调仓日期: {rec['date'].strftime('%Y-%m-%d')}")
            print(f"  全市场: {rec['n_universe']}只 → 筛选后: {rec['n_filtered']}只 → 入选: {rec['n_selected']}只")
            print(f"  换手率: {rec['turnover']:.2%}")
            if rec['codes_in']:
                print(f"  新增: {len(rec['codes_in'])}只")
            if rec['codes_out']:
                print(f"  剔除: {len(rec['codes_out'])}只")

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
        """导出每只转债的持仓周期、各周期涨跌幅、累计涨跌幅、对组合净值的贡献"""
        # 确定每次调仓的周期区间
        rebalance_dates = [rec['date'] for rec in self.rebalance_records]

        # 构建每个周期的持仓信息: (period_start, period_end, codes)
        # 调仓日使用收盘数据生成信号，因此收益区间从下一交易日开始，
        # 并延续到下一次调仓日（该日收益仍由旧持仓贡献）。
        periods = []
        for k, rb_date in enumerate(rebalance_dates):
            signal_idx = self.date_to_idx[rb_date]
            start_idx = signal_idx + 1
            if start_idx >= len(self.trade_dates):
                continue
            if k + 1 < len(rebalance_dates):
                end_idx = self.date_to_idx[rebalance_dates[k + 1]]
            else:
                end_idx = len(self.trade_dates) - 1
            period_start = self.trade_dates[start_idx]
            period_end = self.trade_dates[end_idx]
            codes = self.daily_holdings[signal_idx]['codes']
            periods.append((period_start, period_end, codes))

        # 重新模拟持仓市值变化，计算每只券的真实贡献
        final_nav = self.nav_df['nav'].iloc[-1]
        total_pnl = final_nav - 1.0
        # 净值序列下标与 trade_dates 对齐，供逐日贡献换算
        nav_values = self.nav_df['nav'].to_numpy()

        bond_stats = {}

        for period_idx, (p_start, p_end, codes) in enumerate(periods):
            n_holdings = len(codes)
            if n_holdings == 0:
                continue

            start_idx = self.date_to_idx[p_start]
            end_idx = self.date_to_idx[p_end]

            # 周期初等权分配
            init_mv = 1.0 / n_holdings  # 归一化，周期初每只券市值占比
            pos_mv = {code: init_mv for code in codes}

            # 记录每只券在本周期的累计贡献
            period_contrib = {code: 0.0 for code in codes}
            # 记录周期内复合收益
            period_cum_return = {code: 1.0 for code in codes}

            for td_idx in range(start_idx, end_idx + 1):
                td_data = self.data_by_date[self.trade_dates[td_idx]]
                td_index = td_data.index
                total_mv = sum(pos_mv.values())
                # 前日净值只与交易日有关，与个券无关，提到个券循环外计算
                prev_nav = nav_values[td_idx - 1] if td_idx > 0 else 1.0

                for code in codes:
                    if code in td_index:
                        daily_pct = td_data.at[code, 'pct_chg']
                        if pd.notna(daily_pct):
                            # 该券当日对组合净值的贡献 = 实际权重 * 日涨跌幅 * 前日组合净值
                            actual_weight = pos_mv[code] / total_mv if total_mv > 0 else 0
                            period_contrib[code] += actual_weight * daily_pct * prev_nav
                            pos_mv[code] = pos_mv[code] * (1 + daily_pct)
                            period_cum_return[code] *= (1 + daily_pct)

            for code in codes:
                if code not in bond_stats:
                    bond_stats[code] = {
                        'code': code,
                        'name': self.code_name.get(code, ''),
                        'periods': [],
                    }
                bond_stats[code]['periods'].append({
                    'period_idx': period_idx + 1,
                    'start': p_start.strftime('%Y-%m-%d'),
                    'end': p_end.strftime('%Y-%m-%d'),
                    'return': period_cum_return[code] - 1,
                    'daily_contrib': period_contrib[code]
                })

        # 整理成DataFrame
        rows = []
        for code, info in bond_stats.items():
            row = {'code': info['code'], 'name': info['name']}
            cumulative_return = 1.0
            total_daily_contrib = 0.0
            period_details = []

            for p in info['periods']:
                cumulative_return *= (1 + p['return'])
                total_daily_contrib += p['daily_contrib']
                period_details.append(
                    f"{p['start']}~{p['end']}:{p['return']:.2%}"
                )

            row['持仓次数'] = len(info['periods'])
            row['持仓周期'] = ' | '.join(period_details)
            row['累计涨跌幅'] = cumulative_return - 1
            row['净值贡献'] = total_daily_contrib
            row['贡献占比'] = total_daily_contrib / total_pnl if total_pnl != 0 else 0
            rows.append(row)

        result_df = pd.DataFrame(rows)
        result_df = result_df.sort_values('贡献占比', ascending=False).reset_index(drop=True)

        if output_path:
            result_df.to_csv(output_path, index=False, encoding='utf-8-sig')
            print(f"个券贡献明细已导出: {output_path}")
        return result_df

    def _write_with_fallback(self, path, write_fn, label):
        """写出单个结果文件，失败不中断其余导出。

        目标文件正被 Excel/WPS 打开时，Windows 会独占锁定它，to_csv/to_excel
        直接抛 PermissionError。回测本身可能已经跑了几分钟，不该因为一个文件
        写不进去就把整轮结果全丢掉，因此这里退回到带时间戳的备用文件名；
        备用名仍失败（如整个目录不可写）则跳过并继续写下一个。
        """
        try:
            write_fn(path)
            print(f"{label}已保存: {path}")
            return path
        except PermissionError:
            base, ext = os.path.splitext(path)
            alt = f"{base}_{time.strftime('%Y%m%d_%H%M%S')}{ext}"
            try:
                write_fn(alt)
                print(f"[警告] {path} 被占用（通常是已在 Excel/WPS 中打开），"
                      f"{label}改存为: {alt}")
                return alt
            except OSError as e:
                print(f"[错误] {label}写入失败，已跳过: {e}")
                return None
        except OSError as e:
            print(f"[错误] {label}写入失败，已跳过: {e}")
            return None

    def save_results(self, output_dir=None, prefix='ytm'):
        """将所有指标和结果保存到指定目录。

        output_dir 默认取数据文件所在目录；prefix 决定输出文件名前缀，
        不同策略跑进同一目录时不会互相覆盖。
        """
        if output_dir is None:
            output_dir = os.path.dirname(os.path.abspath(self.data_path))

        os.makedirs(output_dir, exist_ok=True)
        written = []

        # 1. 保存每日净值
        written.append(self._write_with_fallback(
            os.path.join(output_dir, f'{prefix}_nav.csv'),
            lambda p: self.nav_df.to_csv(p, encoding='utf-8-sig'),
            '每日净值'))

        # 2. 绩效指标（整体+分年度）合并为一个Excel
        metrics = self.calc_metrics()
        metrics_export = {k: v for k, v in metrics.items()
                         if not isinstance(v, pd.Timestamp)}
        metrics_export['最大回撤起始'] = metrics['最大回撤起始'].strftime('%Y-%m-%d')
        metrics_export['最大回撤结束'] = metrics['最大回撤结束'].strftime('%Y-%m-%d')
        metrics_df = pd.DataFrame([metrics_export])
        yearly = self.calc_yearly_metrics()

        # 3. 调仓记录
        rebalance_rows = []
        for rec in self.rebalance_records:
            rebalance_rows.append({
                'date': rec['date'].strftime('%Y-%m-%d'),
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

        # 整体指标+分年度指标+调仓记录 合并写入一个Excel
        def _write_metrics(p):
            with pd.ExcelWriter(p, engine='openpyxl') as writer:
                metrics_df.to_excel(writer, sheet_name='整体指标', index=False)
                yearly.to_excel(writer, sheet_name='分年度指标', index=False)
                rebalance_df.to_excel(writer, sheet_name='调仓记录', index=False)

        written.append(self._write_with_fallback(
            os.path.join(output_dir, f'{prefix}_metrics.xlsx'),
            _write_metrics, '绩效指标及调仓记录'))

        # 4. 每日持仓数据量大，直接保存为csv
        holdings_df = self.export_daily_holdings()
        written.append(self._write_with_fallback(
            os.path.join(output_dir, f'{prefix}_daily_holdings.csv'),
            lambda p: holdings_df.to_csv(p, index=False, encoding='utf-8-sig'),
            '每日持仓'))

        # 5. 个券持仓贡献明细
        contrib_df = self.export_bond_contribution()
        written.append(self._write_with_fallback(
            os.path.join(output_dir, f'{prefix}_bond_contribution.csv'),
            lambda p: contrib_df.to_csv(p, index=False, encoding='utf-8-sig'),
            '个券贡献明细'))

        n_ok = sum(1 for p in written if p)
        print(f"\n{n_ok}/{len(written)} 个结果文件已保存至目录: {output_dir}")
        if n_ok < len(written):
            print("提示: 失败的文件请关闭占用它的程序（Excel/WPS）后重新执行 "
                  "bt.save_results()，无需重跑回测")
        return written


if __name__ == '__main__':
    bt = LudeBacktest(
        data_path=r"D:\Desktop\低价策略\cb_data.csv",
        start_date='2018-01-01',
        end_date=None,
        rebalance_period=20
    )

    bt.run()
    bt.print_report()
    bt.print_rebalance_log(last_n=5)
    bt.save_results()
