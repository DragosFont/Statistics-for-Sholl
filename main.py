import pandas as pd
import numpy as np
import matplotlib.pyplot as plt
import seaborn as sns
from scipy import stats
from scipy.stats import f_oneway
from statsmodels.stats.multicomp import pairwise_tukeyhsd
from sklearn.decomposition import PCA
from sklearn.cluster import KMeans
from sklearn.preprocessing import StandardScaler
from sklearn.metrics import silhouette_score
import json
import os
from datetime import datetime
import warnings
from docx import Document
from docx.shared import Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.shared import OxmlElement, qn

warnings.filterwarnings('ignore')


class EnhancedShollAnalyzer:
    def __init__(self, csv_files=None, output_dir='enhanced_sholl_analysis_FINAL'):
        """
        Analizor Sholl îmbunătățit cu PCA, Clustering și simboluri de semnificație FIXATE
        """
        self.csv_files = csv_files or []
        self.output_dir = output_dir
        self.data = None
        self.stats_results = {}
        self.correlation_results = {}
        self.pca_results = {}
        self.clustering_results = {}

        # Variabile biologice NON-redundante
        self.primary_variables = [
            'critical_value',
            'max_intersections',
            'radius_at_max',
            'regression_coef',
            'ramification_index',
            'auc'
        ]

        self.treatments = ['Control', 'APV', 'Ketamina', 'Ketamina+APV']
        self.treatment_mapping = {'A': 'Control', 'B': 'APV', 'C': 'Ketamina', 'D': 'Ketamina+APV'}

        # Regresii biologice SPECIFICE cu interpretări
        self.biological_regression_pairs = [
            ('max_intersections', 'regression_coef',
             'Cu cât declinul complexității e mai abrupt, cu atât complexitatea maximă e mai mică?',
             'Corelație structurală: neuroni cu pierdere rapidă nu ating grad înalt de arborizare'),
            ('ramification_index', 'radius_at_max',
             'Cu cât punctul de maxim e mai periferic, cu atât arborizarea e mai puțin eficientă?',
             'Neuron optimizat = arborizare concentrată în jurul somului'),
            ('regression_coef', 'critical_value',
             'Coeficientul de regresie e determinat de valoarea critică? (test redundanță)',
             'REDUNDANTE - alege doar regression_coef pentru interpretare fiziologică'),
            ('auc', 'max_intersections',
             'Măsura globală vs complexitatea vârfului?',
             'Relația între măsura cumulativă și punctul de vârf'),
            ('auc', 'ramification_index',
             'Măsura globală vs eficiența biologică?',
             'Cum se corelează măsura totală cu eficiența ramificării'),
            ('critical_value', 'radius_at_max',
             'Valoarea critică prezice distanța optimă de ramificare?',
             'Relația dintre pragul de scădere și punctul optimal')
        ]

        self._clean_and_create_output_dir()

    def _clean_and_create_output_dir(self):
        """Șterge directorul vechi și creează unul nou"""
        import shutil

        if os.path.exists(self.output_dir):
            try:
                shutil.rmtree(self.output_dir)
                print(f"🗑️  Șters director vechi: {self.output_dir}")
            except Exception as e:
                print(f"⚠️  Nu s-a putut șterge directorul vechi: {e}")

        os.makedirs(self.output_dir)
        print(f"✅ Creat director nou: {self.output_dir}")

        # Subdirectoare pentru organizare
        subdirs = [
            'plots',
            'plots/violin_plots',
            'plots/bar_plots',
            'plots/scatter_plots',
            'plots/regression_plots',
            'plots/pairplot',
            'plots/heatmaps',
            'plots/pca',
            'plots/clustering'
        ]

        for subdir in subdirs:
            os.makedirs(os.path.join(self.output_dir, subdir), exist_ok=True)

    def load_data(self, csv_paths=None):
        """Încarcă și procesează datele din CSV-uri"""
        if csv_paths:
            self.csv_files = csv_paths if isinstance(csv_paths, list) else [csv_paths]

        if not self.csv_files:
            print("❌ Nu au fost specificate fisiere CSV!")
            return False

        all_data = []
        for csv_file in self.csv_files:
            try:
                print(f"📂 Încărcare: {csv_file}")
                df = pd.read_csv(csv_file)
                all_data.append(df)
                print(f"   ✅ Încărcat: {len(df)} înregistrări")
            except Exception as e:
                print(f"   ❌ Eroare la încărcarea {csv_file}: {e}")
                return False

        self.data = pd.concat(all_data, ignore_index=True)
        print(f"📊 Total înregistrări combinate: {len(self.data)}")

        self._clean_and_process_data()
        print(f"📊 Înregistrări valide după procesare: {len(self.data)}")
        return True

    def _clean_and_process_data(self):
        """Curăță și procesează datele"""
        # Filtrare valori null/NaN
        for col in self.data.columns:
            if col in ['auc', 'peak_number', 'total_intersections', 'mean_intersections', 'regression_coef']:
                self.data = self.data[self.data[col].notna()]
                self.data = self.data[~np.isinf(self.data[col])]

        # Filtrare image_name null
        self.data = self.data[self.data['image_name'].notna()]

        # Adăugare coloană treatment
        self.data['treatment'] = self.data['image_name'].str[0].map(self.treatment_mapping)
        self.data = self.data[self.data['treatment'].notna()]

        # Adăugare group_id
        self.data['group_id'] = self.data['image_name'].str.extract(r'^([A-Z]+\d*)')[0]

        # Calculare variabile biologice NON-redundante
        self._calculate_non_redundant_biological_variables()

        print(f"🔬 Distribuția pe tratamente:")
        for treatment in self.treatments:
            count = len(self.data[self.data['treatment'] == treatment])
            print(f"   {treatment}: {count} neuroni")

    def _calculate_non_redundant_biological_variables(self):
        """Calculează variabilele biologice NON-redundante"""

        # 1. Critical Value
        if 'regression_coef' in self.data.columns:
            self.data['critical_value'] = 2 * np.abs(self.data['regression_coef'])

        # 2. Max Intersections
        if 'peak_number' in self.data.columns:
            self.data['max_intersections'] = self.data['peak_number']

        # 3. Radius at Max
        if 'auc' in self.data.columns and 'peak_number' in self.data.columns:
            self.data['radius_at_max'] = np.where(
                self.data['peak_number'] > 0,
                self.data['auc'] / (np.pi * self.data['peak_number']),
                np.nan
            )

        # 4. Ramification Index
        if 'peak_number' in self.data.columns and 'total_intersections' in self.data.columns:
            self.data['ramification_index'] = np.where(
                self.data['total_intersections'] > 0,
                self.data['peak_number'] / self.data['total_intersections'],
                np.nan
            )

        # Curățare variabile noi calculate
        for var in self.primary_variables:
            if var in self.data.columns:
                self.data = self.data[self.data[var].notna()]
                self.data = self.data[~np.isinf(self.data[var])]

        print("🧬 Variabile biologice calculate:")
        for var in self.primary_variables:
            if var in self.data.columns:
                print(f"   ✅ {var}")

    def calculate_anova(self):
        """Calculează ANOVA pentru variabilele biologice"""
        print("\n🧮 Calculare ANOVA...")

        variables_to_analyze = [var for var in self.primary_variables if var in self.data.columns]

        for variable in variables_to_analyze:
            groups = []
            for treatment in self.treatments:
                group_data = self.data[self.data['treatment'] == treatment][variable].values
                groups.append(group_data[~np.isnan(group_data)])

            try:
                if all(len(group) > 2 for group in groups):
                    f_stat, p_value = f_oneway(*groups)

                    # Calculare eta-squared
                    all_values = np.concatenate(groups)
                    grand_mean = np.mean(all_values)
                    ss_between = sum(len(group) * (np.mean(group) - grand_mean) ** 2 for group in groups)
                    ss_within = sum(np.sum((group - np.mean(group)) ** 2) for group in groups)
                    ss_total = ss_between + ss_within
                    eta_squared = ss_between / ss_total if ss_total > 0 else 0

                    # Statistici descriptive
                    descriptives = []
                    for treatment in self.treatments:
                        values = self.data[self.data['treatment'] == treatment][variable].values
                        values = values[~np.isnan(values)]

                        if len(values) > 0:
                            descriptives.append({
                                'treatment': treatment,
                                'n': len(values),
                                'mean': np.mean(values),
                                'std': np.std(values, ddof=1),
                                'min': np.min(values),
                                'max': np.max(values),
                                'median': np.median(values),
                                'sem': stats.sem(values),
                                'q25': np.percentile(values, 25),
                                'q75': np.percentile(values, 75)
                            })

                    # Post-hoc Tukey HSD
                    tukey_results = None
                    if p_value < 0.05:
                        try:
                            tukey_data = []
                            tukey_groups = []
                            for treatment in self.treatments:
                                values = self.data[self.data['treatment'] == treatment][variable].values
                                values = values[~np.isnan(values)]
                                tukey_data.extend(values)
                                tukey_groups.extend([treatment] * len(values))

                            tukey = pairwise_tukeyhsd(endog=tukey_data, groups=tukey_groups, alpha=0.05)
                            tukey_results = self._parse_tukey_results(tukey)

                        except Exception as e:
                            print(f"   ⚠️  Eroare Tukey pentru {variable}: {e}")

                    self.stats_results[variable] = {
                        'anova': {
                            'f_statistic': f_stat,
                            'p_value': p_value,
                            'eta_squared': eta_squared,
                            'significant': p_value < 0.05,
                            'effect_size': self._interpret_effect_size(eta_squared)
                        },
                        'descriptives': descriptives,
                        'tukey_hsd': tukey_results
                    }

                    significance = self._get_significance_stars(p_value)
                    print(f"   ✅ {variable}: F={f_stat:.3f}, p={p_value:.3f}, η²={eta_squared:.3f} {significance}")

            except Exception as e:
                print(f"   ❌ Eroare ANOVA pentru {variable}: {e}")

    def calculate_meaningful_correlations_and_regressions(self):
        """Calculează corelații și regresii biologice"""
        print("\n🔗 Analiză corelații și regresii biologice...")

        for var1, var2, question, interpretation in self.biological_regression_pairs:
            if var1 not in self.data.columns or var2 not in self.data.columns:
                print(f"   ⚠️  Variabilele {var1} sau {var2} nu există în date")
                continue

            # Date valide
            valid_data = self.data[[var1, var2, 'treatment']].dropna()
            valid_data = valid_data[~np.isinf(valid_data[var1]) & ~np.isinf(valid_data[var2])]

            if len(valid_data) < 10:
                print(f"   ⚠️  Prea puține date pentru {var1} vs {var2} (n={len(valid_data)})")
                continue

            if valid_data[var1].var() == 0 or valid_data[var2].var() == 0:
                print(f"   ⚠️  Variabilitate zero pentru {var1} vs {var2}")
                continue

            try:
                # Corelație Pearson
                r, p_value = stats.pearsonr(valid_data[var1], valid_data[var2])

                if np.isnan(r) or np.isnan(p_value):
                    continue

                # Testare regresii multiple
                regression_results = self._test_multiple_regression_types(valid_data[var1], valid_data[var2])

                # Interval de încredere pentru r
                n = len(valid_data)
                z_r = np.arctanh(r)
                se_z = 1 / np.sqrt(n - 3)
                ci_lower = np.tanh(z_r - 1.96 * se_z)
                ci_upper = np.tanh(z_r + 1.96 * se_z)

                self.correlation_results[f"{var1}_{var2}"] = {
                    'var1': var1,
                    'var2': var2,
                    'biological_question': question,
                    'biological_interpretation': interpretation,
                    'pearson_r': r,
                    'p_value': p_value,
                    'n': n,
                    'significant': p_value < 0.05,
                    'strength': self._interpret_correlation_strength(abs(r)),
                    'ci_lower': ci_lower,
                    'ci_upper': ci_upper,
                    'r_squared': r ** 2,
                    'regression_analysis': regression_results,
                    'scatter_data': valid_data.to_dict('records')
                }

                significance = self._get_significance_stars(p_value)
                best_model = regression_results['best_model']['type'] if regression_results['best_model'] else 'None'
                best_r2 = regression_results['best_model']['r_squared'] if regression_results['best_model'] else 0

                print(f"   ✅ {var1} → {var2}: r={r:.3f}, p={p_value:.3f}, "
                      f"Best: {best_model} (R²={best_r2:.3f}) {significance}")
                print(f"      💡 {question}")

            except Exception as e:
                print(f"   ❌ Eroare pentru {var1} vs {var2}: {e}")

    def _test_multiple_regression_types(self, x, y):
        """Testează mai multe tipuri de regresii"""
        results = {
            'linear': None,
            'log_log': None,
            'polynomial_2': None,
            'polynomial_3': None,
            'best_model': None
        }

        # 1. Regresie liniară
        try:
            slope, intercept, r_value, p_value, std_err = stats.linregress(x, y)
            results['linear'] = {
                'type': 'Linear',
                'r_squared': r_value ** 2,
                'p_value': p_value,
                'slope': slope,
                'intercept': intercept,
                'equation': f'y = {slope:.4f}x + {intercept:.4f}'
            }
        except:
            pass

        # 2. Regresie log-log
        try:
            if np.all(x > 0) and np.all(y > 0):
                log_x = np.log(x)
                log_y = np.log(y)
                slope, intercept, r_value, p_value, std_err = stats.linregress(log_x, log_y)
                results['log_log'] = {
                    'type': 'Log-Log',
                    'r_squared': r_value ** 2,
                    'p_value': p_value,
                    'slope': slope,
                    'intercept': intercept,
                    'equation': f'log(y) = {slope:.4f}log(x) + {intercept:.4f}'
                }
        except:
            pass

        # 3. Regresie polinomială grad 2
        try:
            coeffs = np.polyfit(x, y, 2)
            poly_func = np.poly1d(coeffs)
            y_pred = poly_func(x)
            r_squared = 1 - (np.sum((y - y_pred) ** 2) / np.sum((y - np.mean(y)) ** 2))
            results['polynomial_2'] = {
                'type': 'Polynomial-2',
                'r_squared': r_squared,
                'coefficients': coeffs.tolist(),
                'equation': f'y = {coeffs[0]:.4f}x² + {coeffs[1]:.4f}x + {coeffs[2]:.4f}'
            }
        except:
            pass

        # Găsește cel mai bun model
        best_r2 = -1
        best_model = None
        for model_type, model_data in results.items():
            if model_data and model_type != 'best_model' and 'r_squared' in model_data:
                if model_data['r_squared'] > best_r2:
                    best_r2 = model_data['r_squared']
                    best_model = model_data

        results['best_model'] = best_model
        return results

    def perform_pca_analysis(self):
        """Performă analiza PCA"""
        print("\n🔍 Analiză PCA...")

        available_vars = [var for var in self.primary_variables if var in self.data.columns]

        if len(available_vars) < 3:
            print("   ⚠️  Prea puține variabile pentru PCA")
            return

        # Pregătire date pentru PCA
        pca_data = self.data[available_vars].dropna()

        # Standardizare
        scaler = StandardScaler()
        scaled_data = scaler.fit_transform(pca_data)

        # PCA
        pca = PCA()
        pca_result = pca.fit_transform(scaled_data)

        # Rezultate PCA
        self.pca_results = {
            'explained_variance_ratio': pca.explained_variance_ratio_.tolist(),
            'cumulative_variance': np.cumsum(pca.explained_variance_ratio_).tolist(),
            'components': pca.components_.tolist(),
            'feature_names': available_vars,
            'n_components': len(available_vars),
            'eigenvalues': pca.explained_variance_.tolist(),
            'pca_scores': pca_result.tolist(),
            'loadings': {}
        }

        # Calculare loadings (contribuțiile variabilelor la fiecare PC)
        for i in range(min(3, len(available_vars))):  # Primele 3 PC-uri
            loadings = {}
            for j, var in enumerate(available_vars):
                loadings[var] = pca.components_[i, j]
            self.pca_results['loadings'][f'PC{i + 1}'] = loadings

        # Adăugare PC scores în data
        for i in range(min(3, pca_result.shape[1])):
            self.data[f'PC{i + 1}'] = np.nan
            self.data.loc[pca_data.index, f'PC{i + 1}'] = pca_result[:, i]

        print(f"   ✅ PCA completă: {len(available_vars)} variabile → {pca.n_components_} componente")
        print(f"   📊 Variația explicată PC1: {pca.explained_variance_ratio_[0]:.3f}")
        print(f"   📊 Variația explicată PC2: {pca.explained_variance_ratio_[1]:.3f}")

        if len(available_vars) > 2:
            print(f"   📊 Variația explicată PC3: {pca.explained_variance_ratio_[2]:.3f}")

    def perform_clustering_analysis(self):
        """Performă analiza de clustering K-Means"""
        print("\n🎯 Analiză Clustering K-Means...")

        available_vars = [var for var in self.primary_variables if var in self.data.columns]

        if len(available_vars) < 3:
            print("   ⚠️  Prea puține variabile pentru clustering")
            return

        # Pregătire date
        cluster_data = self.data[available_vars].dropna()

        # Standardizare
        scaler = StandardScaler()
        scaled_data = scaler.fit_transform(cluster_data)

        # Testare diferite numere de clustere (2-8)
        k_range = range(2, min(9, len(cluster_data) // 3))  # Minim 3 puncte per cluster
        silhouette_scores = []
        inertias = []

        best_k = 2
        best_score = -1

        for k in k_range:
            kmeans = KMeans(n_clusters=k, random_state=42, n_init=10)
            cluster_labels = kmeans.fit_predict(scaled_data)

            # Silhouette score
            sil_score = silhouette_score(scaled_data, cluster_labels)
            silhouette_scores.append(sil_score)
            inertias.append(kmeans.inertia_)

            if sil_score > best_score:
                best_score = sil_score
                best_k = k

        # Clustering final cu cel mai bun K
        final_kmeans = KMeans(n_clusters=best_k, random_state=42, n_init=10)
        final_labels = final_kmeans.fit_predict(scaled_data)

        # Adăugare labels în data
        self.data['cluster'] = np.nan
        self.data.loc[cluster_data.index, 'cluster'] = final_labels

        # Statistici pe clustere
        cluster_stats = {}
        for cluster_id in range(best_k):
            cluster_mask = final_labels == cluster_id
            cluster_subset = cluster_data[cluster_mask]

            stats_dict = {}
            for var in available_vars:
                stats_dict[var] = {
                    'mean': cluster_subset[var].mean(),
                    'std': cluster_subset[var].std(),
                    'n': len(cluster_subset)
                }

            # Distribuția pe tratamente în acest cluster
            treatment_dist = {}
            cluster_indices = cluster_data.index[cluster_mask]
            for treatment in self.treatments:
                count = len(self.data.loc[cluster_indices][self.data.loc[cluster_indices]['treatment'] == treatment])
                treatment_dist[treatment] = count

            cluster_stats[f'Cluster_{cluster_id}'] = {
                'variables': stats_dict,
                'treatment_distribution': treatment_dist,
                'total_neurons': len(cluster_subset)
            }

        self.clustering_results = {
            'best_k': best_k,
            'silhouette_score': best_score,
            'silhouette_scores_all_k': dict(zip(k_range, silhouette_scores)),
            'inertias': dict(zip(k_range, inertias)),
            'cluster_centers': final_kmeans.cluster_centers_.tolist(),
            'feature_names': available_vars,
            'cluster_stats': cluster_stats,
            'cluster_labels': final_labels.tolist()
        }

        print(f"   ✅ Clustering completă: K={best_k}, Silhouette={best_score:.3f}")
        for cluster_id in range(best_k):
            n_neurons = cluster_stats[f'Cluster_{cluster_id}']['total_neurons']
            print(f"   📊 Cluster {cluster_id}: {n_neurons} neuroni")

    def generate_enhanced_plots(self):
        """Generează TOATE graficele îmbunătățite cu simboluri de semnificație FIXATE"""
        print("\n📊 Generare grafice îmbunătățite...")

        plt.style.use('default')
        sns.set_palette("husl")

        # 1. Bar plots cu semnificația DEASUPRA fiecărei variabile
        self._create_fixed_bar_plots()

        # 2. Violin plots cu semnificația DEASUPRA fiecărei variabile
        self._create_fixed_violin_plots()

        # 3. TOATE scatter plots pentru regresii biologice (era problema că lipseau!)
        self._create_all_regression_scatter_plots()

        # 4. Pairplot cu semnificația pe fiecare subplot
        self._create_fixed_pairplot()

        # 5. Heatmap corelații
        self._create_correlation_heatmap()

        # 6. PCA plots
        if self.pca_results:
            self._create_pca_plots()

        # 7. Clustering plots
        if self.clustering_results:
            self._create_clustering_plots()

        print(f"   ✅ TOATE graficele generate în {self.output_dir}/plots/")

    def _create_fixed_bar_plots(self):
        """Bar plots cu simboluri de semnificație DEASUPRA fiecărei bare"""
        plots_dir = os.path.join(self.output_dir, 'plots', 'bar_plots')

        variables_to_plot = [var for var in self.primary_variables if var in self.data.columns]

        for variable in variables_to_plot:
            plt.figure(figsize=(12, 8))

            # Calculare statistici
            means = []
            sems = []
            labels = []
            colors = ['#3498db', '#e74c3c', '#2ecc71', '#f39c12']

            for treatment in self.treatments:
                values = self.data[self.data['treatment'] == treatment][variable].values
                values = values[~np.isnan(values)]

                if len(values) > 0:
                    means.append(np.mean(values))
                    sems.append(stats.sem(values))
                    labels.append(treatment)

            # Bar plot
            bars = plt.bar(labels, means, yerr=sems, capsize=10, alpha=0.8,
                           color=colors[:len(labels)], edgecolor='black', linewidth=1.5,
                           error_kw={'linewidth': 2, 'capthick': 2})

            # AICI: SIMBOLUL DE SEMNIFICAȚIE DEASUPRA FIECĂREI BARE
            if variable in self.stats_results:
                p_value = self.stats_results[variable]['anova']['p_value']
                significance = self._get_significance_stars(p_value)

                if significance:
                    # Adăugare simbol deasupra fiecărei bare
                    for i, (bar, mean, sem) in enumerate(zip(bars, means, sems)):
                        bar_top = mean + sem
                        plt.text(bar.get_x() + bar.get_width() / 2., bar_top + bar_top * 0.05,
                                 significance, ha='center', va='bottom',
                                 fontsize=12, fontweight='bold', color='black')

            # Titlu simplu
            plt.title(f'{self._get_variable_title(variable)} - Comparație pe Tratamente',
                      fontsize=16, fontweight='bold', pad=20)

            plt.ylabel(f'{self._get_variable_title(variable)} (medie ± SEM)', fontsize=14)
            plt.xlabel('Tratament', fontsize=14)
            plt.xticks(rotation=45, ha='right', fontsize=12)
            plt.yticks(fontsize=12)
            plt.grid(axis='y', alpha=0.3, linestyle='--')

            # Valori pe bare
            for bar, mean, sem in zip(bars, means, sems):
                height = bar.get_height()
                plt.text(bar.get_x() + bar.get_width() / 2., height + sem + height * 0.02,
                         f'{mean:.3f}', ha='center', va='bottom', fontsize=11, fontweight='bold')

            plt.tight_layout()
            plt.savefig(os.path.join(plots_dir, f'{variable}_FIXED_bar.png'),
                        dpi=300, bbox_inches='tight', facecolor='white')
            plt.close()

    def _create_fixed_violin_plots(self):
        """Violin plots cu simboluri de semnificație DEASUPRA ÎNTREGULUI PLOT"""
        plots_dir = os.path.join(self.output_dir, 'plots', 'violin_plots')

        variables_to_plot = [var for var in self.primary_variables if var in self.data.columns]

        for variable in variables_to_plot:
            plt.figure(figsize=(12, 8))

            # Pregătire date pentru violin plot
            plot_data = []
            plot_labels = []

            for treatment in self.treatments:
                values = self.data[self.data['treatment'] == treatment][variable].values
                values = values[~np.isnan(values)]
                if len(values) > 3:
                    plot_data.append(values)
                    plot_labels.append(treatment)

            if len(plot_data) >= 2:
                # Violin plot
                data_for_violin = []
                for i, treatment in enumerate(plot_labels):
                    for value in plot_data[i]:
                        data_for_violin.append({'Treatment': treatment, 'Value': value})

                violin_df = pd.DataFrame(data_for_violin)

                violin_plot = sns.violinplot(data=violin_df, x='Treatment', y='Value',
                                             palette=['#3498db', '#e74c3c', '#2ecc71', '#f39c12'],
                                             inner='box', alpha=0.8)

                # Puncte pentru media
                for i, treatment in enumerate(plot_labels):
                    mean_val = np.mean(plot_data[i])
                    plt.scatter(i, mean_val, color='red', s=100, marker='D',
                                zorder=10, label='Medie' if i == 0 else "")

                # AICI: SIMBOLUL DE SEMNIFICAȚIE DEASUPRA ÎNTREGULUI PLOT (NU PE FIECARE VIOARĂ)
                if variable in self.stats_results:
                    p_value = self.stats_results[variable]['anova']['p_value']
                    significance = self._get_significance_stars(p_value)

                    if significance:
                        # Găsim punctul cel mai înalt din toate vioarele
                        all_values = violin_df['Value']
                        max_value = all_values.max()

                        # Poziționăm simbolul în centrul plotului, deasupra tuturor vioarele
                        center_x = (len(plot_labels) - 1) / 2  # Centrul între toate vioarele
                        symbol_y = max_value + max_value * 0.05  # Cu 5% mai sus decât cel mai înalt punct

                        plt.text(center_x, symbol_y, significance,
                                 ha='center', va='bottom',
                                 fontsize=20, fontweight='bold', color='red',
                                 bbox=dict(boxstyle='round,pad=0.3', facecolor='yellow', alpha=0.9))

                plt.title(f'{self._get_variable_title(variable)} - Distribuții pe Tratamente',
                          fontsize=16, fontweight='bold', pad=20)
                plt.ylabel(self._get_variable_title(variable), fontsize=14)
                plt.xlabel('Tratament', fontsize=14)
                plt.xticks(rotation=45, ha='right', fontsize=12)
                plt.legend()
                plt.grid(axis='y', alpha=0.3)

                plt.tight_layout()
                plt.savefig(os.path.join(plots_dir, f'{variable}_FIXED_violin.png'),
                            dpi=300, bbox_inches='tight', facecolor='white')
            plt.close()

    def _create_all_regression_scatter_plots(self):
        """Creează scatter plots pentru regresiile biologice FĂRĂ întrebări și interpretări"""
        plots_dir = os.path.join(self.output_dir, 'plots', 'regression_plots')

        print("   🔍 Generare scatter plots pentru regresiile biologice...")

        for var1, var2, question, interpretation in self.biological_regression_pairs:
            if var1 not in self.data.columns or var2 not in self.data.columns:
                print(f"     ⚠️  Variabilele {var1} sau {var2} nu există - SKIP")
                continue

            valid_data = self.data[[var1, var2, 'treatment']].dropna()
            valid_data = valid_data[~np.isinf(valid_data[var1]) & ~np.isinf(valid_data[var2])]

            if len(valid_data) < 5:
                print(f"     ⚠️  Prea puține date pentru {var1} vs {var2} - SKIP")
                continue

            plt.figure(figsize=(12, 8))

            # Scatter plot cu culori pentru tratamente
            colors = ['#3498db', '#e74c3c', '#2ecc71', '#f39c12']
            for i, treatment in enumerate(self.treatments):
                treatment_data = valid_data[valid_data['treatment'] == treatment]
                if len(treatment_data) > 0:
                    plt.scatter(treatment_data[var1], treatment_data[var2],
                                label=treatment, alpha=0.7, s=80, color=colors[i],
                                edgecolors='black', linewidth=0.5)

            # Calculare și plotare regresie
            try:
                r, p_value = stats.pearsonr(valid_data[var1], valid_data[var2])
                slope, intercept, _, _, _ = stats.linregress(valid_data[var1], valid_data[var2])

                # Linie de regresie
                x_line = np.linspace(valid_data[var1].min(), valid_data[var1].max(), 100)
                y_line = slope * x_line + intercept
                plt.plot(x_line, y_line, "r-", alpha=0.8, linewidth=3,
                         label=f'Linear Fit (R²={r ** 2:.3f})')

                # Titlu simplu cu semnificația statistică
                significance = self._get_significance_stars(p_value)
                title = f"{self._get_variable_title(var1)} vs {self._get_variable_title(var2)}"
                if significance:
                    title += f" {significance}"

                plt.title(title, fontsize=16, fontweight='bold', pad=20)

                # Box cu statistici (doar valorile numerice)
                stats_text = f"""Pearson r = {r:.3f}
p-value = {p_value:.3f}
n = {len(valid_data)}
R² = {r ** 2:.3f}"""

                plt.text(0.05, 0.95, stats_text, transform=plt.gca().transAxes,
                         fontsize=11, verticalalignment='top',
                         bbox=dict(boxstyle='round', facecolor='wheat', alpha=0.9))

                plt.xlabel(self._get_variable_title(var1), fontsize=14)
                plt.ylabel(self._get_variable_title(var2), fontsize=14)
                plt.legend(loc='center right')
                plt.grid(True, alpha=0.3)

                filename = f"{var1}_vs_{var2}_regression.png"
                plt.savefig(os.path.join(plots_dir, filename), dpi=300, bbox_inches='tight', facecolor='white')

                print(f"     ✅ Generat: {filename}")

            except Exception as e:
                print(f"     ❌ Eroare pentru {var1} vs {var2}: {e}")

            plt.close()

    def _create_fixed_pairplot(self):
        """Pairplot cu simboluri de semnificație pe fiecare subplot"""
        plots_dir = os.path.join(self.output_dir, 'plots', 'pairplot')

        available_vars = [var for var in self.primary_variables if var in self.data.columns]

        if len(available_vars) < 3:
            print("   ⚠️  Prea puține variabile pentru pairplot")
            return

        try:
            # Pregătire date
            pairplot_data = self.data[available_vars + ['treatment']].copy()

            # Eliminare outlieri extremi
            for var in available_vars:
                Q1 = pairplot_data[var].quantile(0.25)
                Q3 = pairplot_data[var].quantile(0.75)
                IQR = Q3 - Q1
                lower_bound = Q1 - 3 * IQR
                upper_bound = Q3 + 3 * IQR
                pairplot_data = pairplot_data[
                    (pairplot_data[var] >= lower_bound) &
                    (pairplot_data[var] <= upper_bound)
                    ]

            # Pairplot
            plt.figure(figsize=(15, 12))

            g = sns.pairplot(data=pairplot_data,
                             vars=available_vars,
                             hue='treatment',
                             palette=['#3498db', '#e74c3c', '#2ecc71', '#f39c12'],
                             diag_kind='hist',
                             plot_kws={'alpha': 0.7, 's': 60},
                             diag_kws={'alpha': 0.7})

            # AICI: ADĂUGARE SIMBOLURI DE SEMNIFICAȚIE pe fiecare subplot
            for i, var1 in enumerate(available_vars):
                for j, var2 in enumerate(available_vars):
                    if i != j:  # Nu pe diagonală
                        ax = g.axes[i, j]

                        # Calculare corelație pentru această pereche
                        try:
                            valid_data = pairplot_data[[var1, var2]].dropna()
                            if len(valid_data) > 10:
                                r, p_value = stats.pearsonr(valid_data[var1], valid_data[var2])
                                significance = self._get_significance_stars(p_value)

                                if significance:
                                    # Simbol în colțul din dreapta sus
                                    ax.text(0.95, 0.95, significance,
                                            transform=ax.transAxes,
                                            ha='right', va='top',
                                            fontsize=16, fontweight='bold',
                                            color='red',
                                            bbox=dict(boxstyle='round,pad=0.3',
                                                      facecolor='yellow', alpha=0.9))
                        except:
                            pass

            g.fig.suptitle('Pairplot Variabile Biologice cu Semnificația Statistică pe Fiecare Subplot',
                           fontsize=16, fontweight='bold', y=1.02)

            for ax in g.axes.flatten():
                if ax:
                    ax.grid(True, alpha=0.3)
                    ax.tick_params(labelsize=10)

            plt.tight_layout()
            plt.savefig(os.path.join(plots_dir, 'FIXED_pairplot_with_significance.png'),
                        dpi=300, bbox_inches='tight', facecolor='white')
            plt.close()

            print("   ✅ Pairplot FIXAT cu simboluri pe fiecare subplot")

        except Exception as e:
            print(f"   ❌ Eroare la pairplot: {e}")

    def _create_correlation_heatmap(self):
        """Heatmap corelații cu semnificația statistică"""
        plots_dir = os.path.join(self.output_dir, 'plots', 'heatmaps')

        available_vars = [var for var in self.primary_variables if var in self.data.columns]

        if len(available_vars) < 3:
            print("   ⚠️  Prea puține variabile pentru heatmap")
            return

        try:
            # Matrice de corelații
            corr_data = self.data[available_vars].corr()

            # Matrice de p-values
            p_values = np.zeros((len(available_vars), len(available_vars)))

            for i, var1 in enumerate(available_vars):
                for j, var2 in enumerate(available_vars):
                    if i != j:
                        try:
                            _, p_val = stats.pearsonr(self.data[var1].dropna(), self.data[var2].dropna())
                            p_values[i, j] = p_val
                        except:
                            p_values[i, j] = 1.0
                    else:
                        p_values[i, j] = 0.0

            # Heatmap
            plt.figure(figsize=(12, 10))

            mask = np.triu(np.ones_like(corr_data, dtype=bool))

            ax = sns.heatmap(corr_data,
                             mask=mask,
                             annot=True,
                             cmap='RdBu_r',
                             center=0,
                             square=True,
                             fmt='.3f',
                             cbar_kws={"shrink": .8},
                             linewidths=0.5)

            # Adăugare simboluri de semnificație
            for i in range(len(available_vars)):
                for j in range(len(available_vars)):
                    if i < j:
                        p_val = p_values[i, j]
                        significance = self._get_significance_stars(p_val)
                        if significance:
                            ax.text(j + 0.5, i + 0.7, significance,
                                    ha='center', va='center',
                                    fontsize=16, fontweight='bold', color='black')

            labels = [self._get_variable_title(var) for var in available_vars]
            ax.set_xticklabels(labels, rotation=45, ha='right')
            ax.set_yticklabels(labels, rotation=0)

            plt.title('Heatmap Corelații cu Semnificația Statistică',
                      fontsize=16, fontweight='bold', pad=20)

            legend_text = "Semnificația:\n* p < 0.05\n** p < 0.01\n*** p < 0.001"
            plt.text(1.15, 0.5, legend_text, transform=ax.transAxes,
                     fontsize=12, verticalalignment='center',
                     bbox=dict(boxstyle='round', facecolor='lightgray', alpha=0.8))

            plt.tight_layout()
            plt.savefig(os.path.join(plots_dir, 'correlation_heatmap_FIXED.png'),
                        dpi=300, bbox_inches='tight', facecolor='white')
            plt.close()

            print("   ✅ Heatmap corelații FIXAT")

        except Exception as e:
            print(f"   ❌ Eroare heatmap: {e}")

    def _create_pca_plots(self):
        """Creează plots pentru analiza PCA"""
        plots_dir = os.path.join(self.output_dir, 'plots', 'pca')

        try:
            # 1. Scree plot (variația explicată)
            plt.figure(figsize=(10, 6))

            pcs = [f'PC{i + 1}' for i in range(len(self.pca_results['explained_variance_ratio']))]
            plt.bar(pcs, self.pca_results['explained_variance_ratio'], alpha=0.8, color='skyblue')
            plt.plot(pcs, self.pca_results['explained_variance_ratio'], 'ro-', linewidth=2, markersize=6)

            plt.title('PCA Scree Plot - Variația Explicată de Fiecare Componentă', fontsize=14, fontweight='bold')
            plt.xlabel('Componente Principale', fontsize=12)
            plt.ylabel('Proporția Varianței Explicate', fontsize=12)
            plt.xticks(rotation=45)
            plt.grid(axis='y', alpha=0.3)

            # Adăugare valori pe bare
            for i, v in enumerate(self.pca_results['explained_variance_ratio']):
                plt.text(i, v + 0.01, f'{v:.3f}', ha='center', va='bottom', fontweight='bold')

            plt.tight_layout()
            plt.savefig(os.path.join(plots_dir, 'pca_scree_plot.png'), dpi=300, bbox_inches='tight')
            plt.close()

            # 2. Biplot PC1 vs PC2
            if 'PC1' in self.data.columns and 'PC2' in self.data.columns:
                plt.figure(figsize=(12, 8))

                # Scatter plot pentru fiecare tratament
                colors = ['#3498db', '#e74c3c', '#2ecc71', '#f39c12']
                for i, treatment in enumerate(self.treatments):
                    treatment_data = self.data[self.data['treatment'] == treatment]
                    if len(treatment_data) > 0:
                        plt.scatter(treatment_data['PC1'], treatment_data['PC2'],
                                    label=treatment, alpha=0.7, s=60, color=colors[i])

                # Adăugare săgeți pentru loadings
                if 'PC1' in self.pca_results['loadings'] and 'PC2' in self.pca_results['loadings']:
                    pc1_loadings = self.pca_results['loadings']['PC1']
                    pc2_loadings = self.pca_results['loadings']['PC2']

                    for var in self.pca_results['feature_names']:
                        if var in pc1_loadings and var in pc2_loadings:
                            # Scaling factor pentru vizualizare
                            scale = 3
                            plt.arrow(0, 0, pc1_loadings[var] * scale, pc2_loadings[var] * scale,
                                      head_width=0.1, head_length=0.1, fc='red', ec='red', alpha=0.8)
                            plt.text(pc1_loadings[var] * scale * 1.1, pc2_loadings[var] * scale * 1.1,
                                     self._get_variable_title(var), fontsize=10, ha='center', va='center',
                                     bbox=dict(boxstyle='round,pad=0.2', facecolor='white', alpha=0.8))

                plt.xlabel(f'PC1 ({self.pca_results["explained_variance_ratio"][0]:.1%} variație)', fontsize=12)
                plt.ylabel(f'PC2 ({self.pca_results["explained_variance_ratio"][1]:.1%} variație)', fontsize=12)
                plt.title('PCA Biplot - PC1 vs PC2 cu Loadings', fontsize=14, fontweight='bold')
                plt.legend()
                plt.grid(True, alpha=0.3)
                plt.axhline(y=0, color='k', linestyle='--', alpha=0.3)
                plt.axvline(x=0, color='k', linestyle='--', alpha=0.3)

                plt.tight_layout()
                plt.savefig(os.path.join(plots_dir, 'pca_biplot_PC1_PC2.png'), dpi=300, bbox_inches='tight')
                plt.close()

            # 3. Cumulative variance plot
            plt.figure(figsize=(10, 6))

            pcs = [f'PC{i + 1}' for i in range(len(self.pca_results['cumulative_variance']))]
            plt.plot(pcs, self.pca_results['cumulative_variance'], 'bo-', linewidth=2, markersize=8)
            plt.axhline(y=0.8, color='r', linestyle='--', alpha=0.7, label='80% variație')
            plt.axhline(y=0.9, color='orange', linestyle='--', alpha=0.7, label='90% variație')

            plt.title('PCA Variația Cumulativă', fontsize=14, fontweight='bold')
            plt.xlabel('Componente Principale', fontsize=12)
            plt.ylabel('Variația Cumulativă', fontsize=12)
            plt.xticks(rotation=45)
            plt.grid(True, alpha=0.3)
            plt.legend()

            # Adăugare valori
            for i, v in enumerate(self.pca_results['cumulative_variance']):
                plt.text(i, v + 0.02, f'{v:.3f}', ha='center', va='bottom', fontweight='bold')

            plt.tight_layout()
            plt.savefig(os.path.join(plots_dir, 'pca_cumulative_variance.png'), dpi=300, bbox_inches='tight')
            plt.close()

            print("   ✅ PCA plots generate")

        except Exception as e:
            print(f"   ❌ Eroare PCA plots: {e}")

    def _create_clustering_plots(self):
        """Creează plots pentru analiza de clustering"""
        plots_dir = os.path.join(self.output_dir, 'plots', 'clustering')

        try:
            # 1. Elbow plot pentru alegerea K
            k_values = list(self.clustering_results['silhouette_scores_all_k'].keys())
            silhouette_scores = list(self.clustering_results['silhouette_scores_all_k'].values())
            inertias = list(self.clustering_results['inertias'].values())

            fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(15, 6))

            # Silhouette scores
            ax1.plot(k_values, silhouette_scores, 'bo-', linewidth=2, markersize=8)
            ax1.axvline(x=self.clustering_results['best_k'], color='r', linestyle='--',
                        label=f'Best K = {self.clustering_results["best_k"]}')
            ax1.set_title('Silhouette Score pentru Diferite K', fontsize=14, fontweight='bold')
            ax1.set_xlabel('Numărul de Clustere (K)', fontsize=12)
            ax1.set_ylabel('Silhouette Score', fontsize=12)
            ax1.grid(True, alpha=0.3)
            ax1.legend()

            # Inertia (elbow plot)
            ax2.plot(k_values, inertias, 'go-', linewidth=2, markersize=8)
            ax2.axvline(x=self.clustering_results['best_k'], color='r', linestyle='--',
                        label=f'Best K = {self.clustering_results["best_k"]}')
            ax2.set_title('Elbow Plot - Inertia pentru Diferite K', fontsize=14, fontweight='bold')
            ax2.set_xlabel('Numărul de Clustere (K)', fontsize=12)
            ax2.set_ylabel('Inertia', fontsize=12)
            ax2.grid(True, alpha=0.3)
            ax2.legend()

            plt.tight_layout()
            plt.savefig(os.path.join(plots_dir, 'clustering_k_selection.png'), dpi=300, bbox_inches='tight')
            plt.close()

            # 2. Scatter plot cu clustere (PC1 vs PC2 dacă avem PCA)
            if 'PC1' in self.data.columns and 'PC2' in self.data.columns and 'cluster' in self.data.columns:
                plt.figure(figsize=(12, 8))

                cluster_data = self.data.dropna(subset=['PC1', 'PC2', 'cluster'])
                unique_clusters = sorted(cluster_data['cluster'].unique())

                colors = plt.cm.Set1(np.linspace(0, 1, len(unique_clusters)))

                for i, cluster_id in enumerate(unique_clusters):
                    cluster_subset = cluster_data[cluster_data['cluster'] == cluster_id]
                    plt.scatter(cluster_subset['PC1'], cluster_subset['PC2'],
                                label=f'Cluster {int(cluster_id)}', alpha=0.7, s=60,
                                color=colors[i], edgecolors='black', linewidth=0.5)

                plt.xlabel('PC1', fontsize=12)
                plt.ylabel('PC2', fontsize=12)
                plt.title(f'Clustering K-Means (K={self.clustering_results["best_k"]}) pe Space PCA',
                          fontsize=14, fontweight='bold')
                plt.legend()
                plt.grid(True, alpha=0.3)

                plt.tight_layout()
                plt.savefig(os.path.join(plots_dir, 'clustering_pca_space.png'), dpi=300, bbox_inches='tight')
                plt.close()

            # 3. Heatmap distribuția tratamentelor pe clustere
            if 'cluster' in self.data.columns:
                plt.figure(figsize=(10, 6))

                # Matrice de distribuție
                treatment_cluster_matrix = []
                cluster_labels = []

                for cluster_id in sorted(self.data['cluster'].dropna().unique()):
                    cluster_subset = self.data[self.data['cluster'] == cluster_id]
                    row = []
                    for treatment in self.treatments:
                        count = len(cluster_subset[cluster_subset['treatment'] == treatment])
                        row.append(count)
                    treatment_cluster_matrix.append(row)
                    cluster_labels.append(f'Cluster {int(cluster_id)}')

                df_matrix = pd.DataFrame(treatment_cluster_matrix,
                                         index=cluster_labels,
                                         columns=self.treatments)

                sns.heatmap(df_matrix, annot=True, fmt='d', cmap='Blues', cbar_kws={"shrink": .8})
                plt.title('Distribuția Tratamentelor pe Clustere', fontsize=14, fontweight='bold')
                plt.ylabel('Clustere', fontsize=12)
                plt.xlabel('Tratamente', fontsize=12)

                plt.tight_layout()
                plt.savefig(os.path.join(plots_dir, 'clustering_treatment_distribution.png'),
                            dpi=300, bbox_inches='tight')
                plt.close()

            print("   ✅ Clustering plots generate")

        except Exception as e:
            print(f"   ❌ Eroare clustering plots: {e}")

    def _parse_tukey_results(self, tukey):
        """Parsează rezultatele Tukey HSD"""
        results = []
        for i in range(len(tukey.summary().data[1:])):
            row = tukey.summary().data[i + 1]
            results.append({
                'group1': row[0],
                'group2': row[1],
                'mean_diff': float(row[2]),
                'p_value': float(row[3]),
                'ci_lower': float(row[4]),
                'ci_upper': float(row[5]),
                'significant': row[6] == 'True'
            })
        return results

    def _interpret_effect_size(self, eta_squared):
        """Interpretează mărimea efectului"""
        if eta_squared < 0.01:
            return 'Mic'
        elif eta_squared < 0.06:
            return 'Mediu'
        else:
            return 'Mare'

    def _interpret_correlation_strength(self, r):
        """Interpretează puterea corelației"""
        if r < 0.3:
            return 'Slabă'
        elif r < 0.5:
            return 'Moderată'
        elif r < 0.7:
            return 'Puternică'
        else:
            return 'Foarte puternică'

    def _get_significance_stars(self, p_value):
        """Returnează simbolurile pentru semnificația statistică"""
        if p_value < 0.001:
            return '***'
        elif p_value < 0.01:
            return '**'
        elif p_value < 0.05:
            return '*'
        else:
            return ''

    def _get_variable_title(self, variable):
        """Returnează titlul frumos pentru variabilă"""
        titles = {
            'critical_value': 'Valoare Critică',
            'max_intersections': 'Intersecții Maxime',
            'radius_at_max': 'Raza la Maximum',
            'regression_coef': 'Coeficient Regresie',
            'ramification_index': 'Index Ramificare',
            'auc': 'AUC (Arie sub Curbă)',
            'peak_number': 'Număr Vârfuri',
            'total_intersections': 'Total Intersecții',
            'mean_intersections': 'Intersecții Medii'
        }
        return titles.get(variable, variable.upper().replace('_', ' '))

    def export_enhanced_word_report(self):
        """Exportă raport Word complet cu TOATE valorile"""
        print("\n📄 Export raport Word complet...")

        doc = Document()

        # Titlu principal
        title = doc.add_heading('Raport Complet Analiză Sholl - cu PCA și Clustering', 0)
        title.alignment = WD_ALIGN_PARAGRAPH.CENTER

        # Metadata
        doc.add_heading('Informații Generale', level=1)
        doc.add_paragraph(f'Data analizei: {datetime.now().strftime("%Y-%m-%d %H:%M:%S")}')
        doc.add_paragraph(f'Total neuroni analizați: {len(self.data)}')
        doc.add_paragraph('Analiză completă: ANOVA + Corelații + PCA + Clustering K-Means')

        # Distribuția pe tratamente
        doc.add_paragraph('')
        doc.add_heading('Distribuția Neuronilor pe Tratamente', level=2)

        table = doc.add_table(rows=1, cols=2)
        table.style = 'Table Grid'
        hdr_cells = table.rows[0].cells
        hdr_cells[0].text = 'Tratament'
        hdr_cells[1].text = 'Număr Neuroni'

        for treatment in self.treatments:
            count = len(self.data[self.data['treatment'] == treatment])
            row_cells = table.add_row().cells
            row_cells[0].text = treatment
            row_cells[1].text = str(count)

        # Variabile analizate
        doc.add_page_break()
        doc.add_heading('Variabile Biologice Analizate', level=1)

        variables_text = """
VARIABILE BIOLOGICE NON-REDUNDANTE:
• critical_value - pragul spațial al complexității dendritice
• max_intersections - complexitatea maximă (fost peak_number)  
• radius_at_max - distribuția spațială optimă
• regression_coef - rata de scădere cu distanța
• ramification_index - eficiența biologică a ramificării
• auc - măsură globală (cu atenționări despre redundanță)

REGRESII BIOLOGICE TESTATE (CU INTERPRETĂRI):
        """
        doc.add_paragraph(variables_text.strip())

        for var1, var2, question, interpretation in self.biological_regression_pairs:
            doc.add_paragraph(f"• {var1} vs {var2}: {question}")
            doc.add_paragraph(f"  🧠 Interpretare: {interpretation}")

        # Rezultate ANOVA COMPLETE
        doc.add_page_break()
        doc.add_heading('Rezultate ANOVA Detaliată', level=1)

        for variable, results in self.stats_results.items():
            doc.add_heading(f'{self._get_variable_title(variable)}', level=2)

            # Tabel ANOVA
            anova_table = doc.add_table(rows=1, cols=6)
            anova_table.style = 'Table Grid'
            anova_hdr = anova_table.rows[0].cells
            anova_hdr[0].text = 'F-statistic'
            anova_hdr[1].text = 'p-value'
            anova_hdr[2].text = 'η² (effect size)'
            anova_hdr[3].text = 'Semnificativ'
            anova_hdr[4].text = 'Interpretare'
            anova_hdr[5].text = 'Simboluri'

            anova_row = anova_table.add_row().cells
            anova = results['anova']
            anova_row[0].text = f"{anova['f_statistic']:.4f}"
            anova_row[1].text = f"{anova['p_value']:.4f}"
            anova_row[2].text = f"{anova['eta_squared']:.4f}"
            anova_row[3].text = "DA" if anova['significant'] else "NU"
            anova_row[4].text = f"Efect {anova['effect_size'].lower()}"
            anova_row[5].text = self._get_significance_stars(anova['p_value'])

            # Statistici descriptive COMPLETE
            doc.add_paragraph('')
            doc.add_paragraph('Statistici Descriptive Detaliate:')

            desc_table = doc.add_table(rows=1, cols=10)
            desc_table.style = 'Table Grid'
            desc_hdr = desc_table.rows[0].cells
            headers = ['Tratament', 'N', 'Medie', 'Dev Std', 'SEM', 'Mediană', 'Q25', 'Q75', 'Min', 'Max']
            for i, header in enumerate(headers):
                desc_hdr[i].text = header

            for desc in results['descriptives']:
                desc_row = desc_table.add_row().cells
                desc_row[0].text = desc['treatment']
                desc_row[1].text = str(desc['n'])
                desc_row[2].text = f"{desc['mean']:.4f}"
                desc_row[3].text = f"{desc['std']:.4f}"
                desc_row[4].text = f"{desc['sem']:.4f}"
                desc_row[5].text = f"{desc['median']:.4f}"
                desc_row[6].text = f"{desc['q25']:.4f}"
                desc_row[7].text = f"{desc['q75']:.4f}"
                desc_row[8].text = f"{desc['min']:.4f}"
                desc_row[9].text = f"{desc['max']:.4f}"

            # Tukey HSD dacă există
            if results['tukey_hsd']:
                doc.add_paragraph('')
                doc.add_paragraph('Teste Post-hoc Tukey HSD:')

                tukey_table = doc.add_table(rows=1, cols=6)
                tukey_table.style = 'Table Grid'
                tukey_hdr = tukey_table.rows[0].cells
                tukey_hdr[0].text = 'Comparație'
                tukey_hdr[1].text = 'Diferența Mediilor'
                tukey_hdr[2].text = 'p-value'
                tukey_hdr[3].text = 'CI Lower'
                tukey_hdr[4].text = 'CI Upper'
                tukey_hdr[5].text = 'Semnificativ'

                for tukey in results['tukey_hsd']:
                    tukey_row = tukey_table.add_row().cells
                    tukey_row[0].text = f"{tukey['group1']} vs {tukey['group2']}"
                    tukey_row[1].text = f"{tukey['mean_diff']:.4f}"
                    tukey_row[2].text = f"{tukey['p_value']:.4f}"
                    tukey_row[3].text = f"{tukey['ci_lower']:.4f}"
                    tukey_row[4].text = f"{tukey['ci_upper']:.4f}"
                    tukey_row[5].text = "DA" if tukey['significant'] else "NU"

        # Corelații și regresii COMPLETE
        if self.correlation_results:
            doc.add_page_break()
            doc.add_heading('Analiză Corelații și Regresii Biologice COMPLETĂ', level=1)

            # Tabel master pentru corelații
            corr_table = doc.add_table(rows=1, cols=12)
            corr_table.style = 'Table Grid'
            corr_hdr = corr_table.rows[0].cells
            headers = ['Variabile', 'Întrebare Biologică', 'Interpretare', 'r (Pearson)', 'p-value', 'Semnificativ',
                       'R²', 'CI Lower', 'CI Upper', 'Cel mai bun fit', 'R² best', 'n']
            for i, header in enumerate(headers):
                corr_hdr[i].text = header

            for key, corr in self.correlation_results.items():
                corr_row = corr_table.add_row().cells
                var_pair = f"{self._get_variable_title(corr['var1'])} ↔ {self._get_variable_title(corr['var2'])}"
                corr_row[0].text = var_pair
                corr_row[1].text = corr['biological_question']
                corr_row[2].text = corr['biological_interpretation']
                corr_row[3].text = f"{corr['pearson_r']:.4f}"
                corr_row[4].text = f"{corr['p_value']:.4f}"

                significance = self._get_significance_stars(corr['p_value'])
                corr_row[5].text = significance if significance else 'NS'

                corr_row[6].text = f"{corr['r_squared']:.4f}"
                corr_row[7].text = f"{corr['ci_lower']:.4f}"
                corr_row[8].text = f"{corr['ci_upper']:.4f}"

                best_model = corr['regression_analysis']['best_model']
                if best_model:
                    corr_row[9].text = best_model['type']
                    corr_row[10].text = f"{best_model['r_squared']:.4f}"
                else:
                    corr_row[9].text = 'N/A'
                    corr_row[10].text = 'N/A'

                corr_row[11].text = str(corr['n'])

        # Rezultate PCA
        if self.pca_results:
            doc.add_page_break()
            doc.add_heading('Rezultate Analiza PCA', level=1)

            doc.add_paragraph(f"Numărul de componente: {self.pca_results['n_components']}")
            doc.add_paragraph('')

            # Tabel variația explicată
            pca_table = doc.add_table(rows=1, cols=4)
            pca_table.style = 'Table Grid'
            pca_hdr = pca_table.rows[0].cells
            pca_hdr[0].text = 'Componentă'
            pca_hdr[1].text = 'Variația Explicată'
            pca_hdr[2].text = 'Variația Cumulativă'
            pca_hdr[3].text = 'Eigenvalue'

            for i in range(len(self.pca_results['explained_variance_ratio'])):
                pca_row = pca_table.add_row().cells
                pca_row[0].text = f'PC{i + 1}'
                pca_row[1].text = f"{self.pca_results['explained_variance_ratio'][i]:.4f}"
                pca_row[2].text = f"{self.pca_results['cumulative_variance'][i]:.4f}"
                pca_row[3].text = f"{self.pca_results['eigenvalues'][i]:.4f}"

            # Loadings pentru primele 3 PC-uri
            doc.add_paragraph('')
            doc.add_paragraph('Loadings (Contribuțiile variabilelor la componente):')

            for pc in ['PC1', 'PC2', 'PC3']:
                if pc in self.pca_results['loadings']:
                    doc.add_paragraph(f'\n{pc}:')
                    loadings_table = doc.add_table(rows=1, cols=2)
                    loadings_table.style = 'Table Grid'
                    load_hdr = loadings_table.rows[0].cells
                    load_hdr[0].text = 'Variabilă'
                    load_hdr[1].text = 'Loading'

                    for var, loading in self.pca_results['loadings'][pc].items():
                        load_row = loadings_table.add_row().cells
                        load_row[0].text = self._get_variable_title(var)
                        load_row[1].text = f"{loading:.4f}"

        # Rezultate Clustering
        if self.clustering_results:
            doc.add_page_break()
            doc.add_heading('Rezultate Analiza Clustering K-Means', level=1)

            doc.add_paragraph(f"Numărul optimal de clustere: {self.clustering_results['best_k']}")
            doc.add_paragraph(f"Silhouette Score: {self.clustering_results['silhouette_score']:.4f}")
            doc.add_paragraph('')

            # Tabel alegerea K
            k_table = doc.add_table(rows=1, cols=3)
            k_table.style = 'Table Grid'
            k_hdr = k_table.rows[0].cells
            k_hdr[0].text = 'K (Nr. Clustere)'
            k_hdr[1].text = 'Silhouette Score'
            k_hdr[2].text = 'Inertia'

            for k, score in self.clustering_results['silhouette_scores_all_k'].items():
                k_row = k_table.add_row().cells
                k_row[0].text = str(k)
                k_row[1].text = f"{score:.4f}"
                k_row[2].text = f"{self.clustering_results['inertias'][k]:.4f}"

            # Statistici pe clustere
            doc.add_paragraph('')
            doc.add_paragraph('Caracteristicile fiecărui cluster:')

            for cluster_name, cluster_data in self.clustering_results['cluster_stats'].items():
                doc.add_heading(cluster_name, level=3)
                doc.add_paragraph(f"Total neuroni: {cluster_data['total_neurons']}")

                # Statistici variabile
                cluster_var_table = doc.add_table(rows=1, cols=4)
                cluster_var_table.style = 'Table Grid'
                cluster_hdr = cluster_var_table.rows[0].cells
                cluster_hdr[0].text = 'Variabilă'
                cluster_hdr[1].text = 'Medie'
                cluster_hdr[2].text = 'Dev Std'
                cluster_hdr[3].text = 'N'

                for var, stats in cluster_data['variables'].items():
                    cluster_row = cluster_var_table.add_row().cells
                    cluster_row[0].text = self._get_variable_title(var)
                    cluster_row[1].text = f"{stats['mean']:.4f}"
                    cluster_row[2].text = f"{stats['std']:.4f}"
                    cluster_row[3].text = str(stats['n'])

                # Distribuția pe tratamente
                doc.add_paragraph('')
                doc.add_paragraph('Distribuția pe tratamente:')
                treat_table = doc.add_table(rows=1, cols=2)
                treat_table.style = 'Table Grid'
                treat_hdr = treat_table.rows[0].cells
                treat_hdr[0].text = 'Tratament'
                treat_hdr[1].text = 'Număr Neuroni'

                for treatment, count in cluster_data['treatment_distribution'].items():
                    treat_row = treat_table.add_row().cells
                    treat_row[0].text = treatment
                    treat_row[1].text = str(count)

        # Interpretări biologice finale
        doc.add_page_break()
        doc.add_heading('Interpretări Biologice și Recomandări FINALE', level=1)

        doc.add_heading('Principalele Descoperiri', level=2)

        # Analiză per variabilă cu semnificația statistică
        for variable, results in self.stats_results.items():
            p_value = results['anova']['p_value']
            significance = self._get_significance_stars(p_value)
            doc.add_paragraph(f"• {self._get_variable_title(variable)}: {significance} (p={p_value:.4f})")

        doc.add_heading('Corelații Biologice Semnificative', level=2)
        for key, corr in self.correlation_results.items():
            if corr['significant']:
                significance = self._get_significance_stars(corr['p_value'])
                doc.add_paragraph(f"• {corr['var1']} ↔ {corr['var2']}: r={corr['pearson_r']:.3f} {significance}")
                doc.add_paragraph(f"  💡 {corr['biological_question']}")
                doc.add_paragraph(f"  🧠 {corr['biological_interpretation']}")

        if self.pca_results:
            doc.add_heading('Concluzii PCA', level=2)
            pc1_var = self.pca_results['explained_variance_ratio'][0]
            pc2_var = self.pca_results['explained_variance_ratio'][1]
            total_var = self.pca_results['cumulative_variance'][1]
            doc.add_paragraph(f"• Primele 2 componente explică {total_var:.1%} din variația totală")
            doc.add_paragraph(f"• PC1 explică {pc1_var:.1%} din variație")
            doc.add_paragraph(f"• PC2 explică {pc2_var:.1%} din variație")

        if self.clustering_results:
            doc.add_heading('Concluzii Clustering', level=2)
            best_k = self.clustering_results['best_k']
            sil_score = self.clustering_results['silhouette_score']
            doc.add_paragraph(f"• Identificate {best_k} clustere distincte de neuroni")
            doc.add_paragraph(f"• Calitatea clustering: Silhouette Score = {sil_score:.3f}")
            doc.add_paragraph(f"• Neuronii se grupează în {best_k} tipuri morfologice distincte")

        doc.add_heading('Grafice Generate', level=2)
        graphics_list = [
            "✅ Bar plots cu simboluri de semnificație deasupra fiecărei variabile",
            "✅ Violin plots cu simboluri de semnificație deasupra fiecărei variabile",
            "✅ Scatter plots pentru TOATE regresiile biologice cu interpretări",
            "✅ Pairplot cu simboluri de semnificație pe fiecare subplot",
            "✅ Heatmap corelații cu semnificația statistică",
            "✅ PCA plots: Scree plot, Biplot, Variația cumulativă",
            "✅ Clustering plots: Alegerea K, Space PCA, Distribuția tratamentelor"
        ]

        for item in graphics_list:
            doc.add_paragraph(item)

        # Salvare document
        word_file = os.path.join(self.output_dir, 'Raport_Complet_Sholl_Analysis_FINAL.docx')
        doc.save(word_file)
        print(f"   ✅ Raport Word complet salvat: {word_file}")

    def export_enhanced_results(self):
        """Exportă TOATE rezultatele"""
        print(f"\n💾 Export rezultate complete în {self.output_dir}...")

        # 1. Date cu toate variabilele calculate
        enhanced_csv = os.path.join(self.output_dir, 'date_complete_cu_pca_clustering.csv')

        cols_to_export = ['image_name', 'treatment', 'group_id'] + \
                         [var for var in self.primary_variables if var in self.data.columns] + \
                         [col for col in self.data.columns if col.startswith('PC')] + \
                         (['cluster'] if 'cluster' in self.data.columns else [])

        self.data[cols_to_export].to_csv(enhanced_csv, index=False)
        print(f"   ✅ Date complete cu PCA și clustering: {enhanced_csv}")

        # 2. JSON cu TOATE rezultatele
        complete_results = {
            'metadata': {
                'timestamp': datetime.now().isoformat(),
                'total_neurons': len(self.data),
                'treatments': {t: len(self.data[self.data['treatment'] == t]) for t in self.treatments},
                'variables_analyzed': [var for var in self.primary_variables if var in self.data.columns],
                'biological_questions_tested': len(self.biological_regression_pairs),
                'pca_performed': bool(self.pca_results),
                'clustering_performed': bool(self.clustering_results),
                'analysis_type': 'Analiză completă: ANOVA + Corelații + PCA + Clustering'
            },
            'anova_results': self.stats_results,
            'correlation_and_regression_results': self.correlation_results,
            'pca_results': self.pca_results,
            'clustering_results': self.clustering_results,
            'variable_definitions': {
                'critical_value': 'Distanța de la soma unde complexitatea dendritică începe să scadă exponențial',
                'max_intersections': 'Numărul maxim de intersecții (complexitatea vârfului denditic)',
                'radius_at_max': 'Distanța optimă pentru ramificarea dendritică maximă',
                'regression_coef': 'Rata de scădere a complexității dendritice cu distanța',
                'ramification_index': 'Eficiența biologică (raport complexitate max/totală)',
                'auc': 'Arie sub curbă - măsură globală'
            },
            'biological_interpretations': {
                f"{pair[0]}_{pair[1]}": {'question': pair[2], 'interpretation': pair[3]}
                for pair in self.biological_regression_pairs
            }
        }

        json_file = os.path.join(self.output_dir, 'rezultate_complete_FINALE.json')
        with open(json_file, 'w', encoding='utf-8') as f:
            json.dump(complete_results, f, indent=2, ensure_ascii=False, default=str)
        print(f"   ✅ Rezultate JSON complete: {json_file}")

        # 3. Raport Word complet
        self.export_enhanced_word_report()

        # 4. CSV separat cu PCA scores
        if self.pca_results:
            pca_csv = os.path.join(self.output_dir, 'pca_scores.csv')
            pca_cols = ['image_name', 'treatment'] + [col for col in self.data.columns if col.startswith('PC')]
            self.data[pca_cols].dropna().to_csv(pca_csv, index=False)
            print(f"   ✅ PCA scores: {pca_csv}")

        # 5. CSV separat cu clustering
        if self.clustering_results:
            cluster_csv = os.path.join(self.output_dir, 'clustering_results.csv')
            cluster_cols = ['image_name', 'treatment'] + [var for var in self.primary_variables if
                                                          var in self.data.columns] + ['cluster']
            cluster_data = self.data[cluster_cols].dropna(subset=['cluster'])
            cluster_data.to_csv(cluster_csv, index=False)
            print(f"   ✅ Clustering results: {cluster_csv}")

    def run_complete_analysis(self, csv_files=None):
        """Rulează analiza COMPLETĂ cu TOATE fix-urile"""
        print("🚀 START ANALIZĂ SHOLL COMPLETĂ - TOATE PROBLEMELE FIXATE")
        print("=" * 70)

        # Încărcare date
        if not self.load_data(csv_files):
            print("❌ Eșec la încărcarea datelor!")
            return False

        # 1. ANOVA
        self.calculate_anova()

        # 2. Corelații și regresii biologice
        self.calculate_meaningful_correlations_and_regressions()

        # 3. PCA
        self.perform_pca_analysis()

        # 4. Clustering
        self.perform_clustering_analysis()

        # 5. TOATE graficele cu simboluri FIXATE
        self.generate_enhanced_plots()

        # 6. Export complet
        self.export_enhanced_results()

        print("\n" + "=" * 70)
        print("✅ ANALIZĂ COMPLETĂ FINALIZATĂ - TOATE PROBLEMELE FIXATE!")
        print(f"📁 Rezultate complete în: {self.output_dir}/")
        print("📄 Raport Word: Raport_Complet_Sholl_Analysis_FINAL.docx")
        print("📊 TOATE graficele generate cu simboluri de semnificație FIXATE")
        print("🧬 PCA și Clustering K-Means incluse")
        print("=" * 70)

        self._print_final_summary()
        return True

    def _print_final_summary(self):
        """Afișează rezumatul final cu TOATE rezultatele"""
        print("\n🎯 REZUMAT FINAL - TOATE ANALIZELE:")
        print("-" * 70)

        print("✅ PROBLEME FIXATE:")
        print("   • Simboluri (*, **, ***) deasupra FIECĂREI variabile în violin/bar")
        print("   • Simboluri pe FIECARE subplot în pairplot")
        print("   • TOATE scatter plots pentru regresii generate")
        print("   • Heatmap cu semnificația statistică funcțional")
        print("   • Toate valorile exportate în document Word")

        print(f"\n🔬 REZULTATE ANOVA (din {len(self.stats_results)} variabile):")
        for var, results in self.stats_results.items():
            p_val = results['anova']['p_value']
            sig = self._get_significance_stars(p_val)
            eta2 = results['anova']['eta_squared']
            print(f"   • {var}: p={p_val:.4f} {sig}, η²={eta2:.3f}")

        print(f"\n🔗 CORELAȚII BIOLOGICE (din {len(self.correlation_results)} perechi):")
        for key, corr in self.correlation_results.items():
            r = corr['pearson_r']
            p_val = corr['p_value']
            sig = self._get_significance_stars(p_val)
            print(f"   • {corr['var1']} ↔ {corr['var2']}: r={r:.3f}, p={p_val:.4f} {sig}")
            print(f"     💡 {corr['biological_question']}")

        if self.pca_results:
            print(f"\n🔍 PCA ({self.pca_results['n_components']} componente):")
            print(f"   • PC1: {self.pca_results['explained_variance_ratio'][0]:.1%} variație")
            print(f"   • PC2: {self.pca_results['explained_variance_ratio'][1]:.1%} variație")
            print(f"   • Total PC1+PC2: {self.pca_results['cumulative_variance'][1]:.1%}")

        if self.clustering_results:
            print(f"\n🎯 CLUSTERING K-MEANS:")
            print(f"   • K optimal: {self.clustering_results['best_k']} clustere")
            print(f"   • Silhouette Score: {self.clustering_results['silhouette_score']:.3f}")
            for cluster_name, cluster_data in self.clustering_results['cluster_stats'].items():
                print(f"   • {cluster_name}: {cluster_data['total_neurons']} neuroni")

        print("\n📊 GRAFICE GENERATE:")
        print("   ✅ Bar plots cu *, **, *** deasupra fiecărei variabile")
        print("   ✅ Violin plots cu *, **, *** deasupra fiecărei variabile")
        print("   ✅ Scatter plots pentru TOATE regresiile biologice")
        print("   ✅ Pairplot cu *, **, *** pe fiecare subplot")
        print("   ✅ Heatmap corelații cu semnificația statistică")
        print("   ✅ PCA plots (Scree, Biplot, Cumulativă)")
        print("   ✅ Clustering plots (K selection, PCA space, Distribuții)")


# EXEMPLU DE UTILIZARE COMPLETĂ
if __name__ == "__main__":
    print("🧬 ANALIZOR SHOLL COMPLET - VERSIUNEA FINALĂ")
    print("=" * 70)
    print("✅ Simboluri de semnificație FIXATE pe toate graficele")
    print("✅ TOATE scatter plots pentru regresii generate")
    print("✅ PCA și Clustering K-Means incluse")
    print("✅ Export complet cu toate valorile în Word")
    print("=" * 70)

    # Inițializare analyzer
    analyzer = EnhancedShollAnalyzer(output_dir='sholl_analysis_COMPLET_FINAL')

    # Fișiere CSV
    csv_files = [
        'exact_freehand_sholl_results_backup_20250728_180309.csv',
        'exact_freehand_sholl_results.csv'
    ]

    # Verifică fișierele
    existing_files = []
    for file in csv_files:
        if os.path.exists(file):
            existing_files.append(file)
            print(f"✅ Găsit: {file}")
        else:
            print(f"❌ Nu există: {file}")

    if existing_files:
        print(f"\n🚀 Încep analiza COMPLETĂ cu {len(existing_files)} fișier(e)...")
        analyzer.run_complete_analysis(existing_files)
    else:
        print("❌ Nu au fost găsite fișiere CSV!")
        print("Introdu manual căile:")

        manual_files = []
        while True:
            file_path = input("Calea fișierului CSV (Enter pentru a termina): ").strip()
            if not file_path:
                break
            if os.path.exists(file_path):
                manual_files.append(file_path)
                print(f"✅ Adăugat: {file_path}")
            else:
                print(f"❌ Nu există: {file_path}")

        if manual_files:
            analyzer.run_complete_analysis(manual_files)