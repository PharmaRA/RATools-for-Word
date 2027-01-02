# 标准化科学术语下标

**入口：宏列表 → 标准化科学术语下标。** 按内置规则，把常见药代动力学（PK/NCA，含 WinNonlin / CDISC 导出命名）、药理毒理、微生物、药效学与生物药剂学术语的数字或后缀改为 Word 字体下标，例如 `Cmax` 显示为 C<sub>max</sub>、`AUCINF_obs` 显示为 AUC<sub>INF_obs</sub>、`Cl_obs` 显示为 Cl<sub>_obs</sub>、`T1/2_z` 显示为 T<sub>1/2_z</sub>。

## 操作步骤

1. 只想处理部分内容时，选中完整术语所在的文字；没有选区、只有插入光标时，处理当前文档正文（含正文中的表格）。
2. 在宏列表运行“标准化科学术语下标”。
3. 查看完成提示。当前提示使用英文 `Formatted N scientific term(s).`，表示匹配并处理的术语次数。
4. 检查下标范围是否符合你的文稿规范，确认后保存；若需整体回退，一次 `Ctrl+Z` 即可撤销本次批量下标修改。

工具仅改变字体的下标属性，**不修改原文本字符，也不删除下划线或替换成 Unicode 下标字符**。例如 `AUCINF_obs`、`Cl_obs`、`T1/2_z`、`AUC_%Extrap_obs` 的底层文字保持不变，仅将后缀部分（含其中的下划线或百分号）设为下标。

## 当前支持的规则

以下写法**区分大小写**。主干保持普通基线，列出的后缀成为下标；涉及区间连字符时同时兼容 `-`、短破折号 `–`、减号 `−` 与 `_`；半衰期同时兼容 `1/2` 与 `½`。

| 术语系列 | 支持的写法示例 | 下标部分 |
| --- | --- | --- |
| 暴露量曲线 `AUC` | `AUC0-t`、`AUC0-tlast`、`AUC0-inf`、`AUC0-last`、`AUC0-24h`、`AUC0-24`、`AUC0-1.5h`、`AUC4-8h`、`AUCt1-t2`、`AUC0-∞`、`AUC0-τ`、`AUC0-tau`、`AUCss,0-tau`、`AUClast`、`AUClast_D`、`AUCall`、`AUCinf`、`AUCINF_obs`、`AUCINF_pred`、`AUCINF_D_obs`、`AUCtau`、`AUC_TAU`、`AUC_TAU_D`、`AUC_TAU_%Extrap`、`AUC_%Extrap_obs`、`AUC_%Extrap_pred`、`AUC_%Back_Ext_obs`、`%AUCextrap`、`%AUCex`、`AUC0-24h,u`、`AUClast,u`、`AUC_u` 等 | `AUC` 之后的全部后缀 |
| 矩曲线 / 效应曲线 / 尿排泄曲线 | `AUMC`、`AUEC`、`AURC` 对应的上述区间、WinNonlin 与外推写法（如 `AUMClast`、`AUMCINF_obs`、`AUMC_%Extrap_obs`、`AUMC_TAU`、`AUEC0-24h`、`AUECINF_obs`、`AURClast`、`AURCINF_obs`、`AURC_%Extrap_obs`） | 4 字母主干之后的全部后缀 |
| 平均滞留时间 `MRT` | `MRTlast`、`MRTinf`、`MRTINF_obs`、`MRTINF_pred`、`MRTtau`、`MRT_TAU`、`MRT0-t`、`MRT0-inf`、`MRT0-∞`、`MRTiv`、`MRTpo`、`MRT_po`、`MRTss` 等 | `MRT` 之后的全部后缀 |
| 血药浓度 `C` | `Cmax`、`Cmin`、`Cmax,ss`、`Cmin,ss`、`Cmax_ss`、`Cmax_D`、`Cmax,u`、`Cmax_tau`、`C_max`、`C0`、`Ct`、`Css`、`Css,max`、`Css,min`、`Css,avg`、`Cavg`、`Cave`、`Cav`、`Cav,ss`、`Ctrough`、`Ctrough_ss`、`Clast`、`Clast_pred`、`Ctau`、`C_TAU`、`Cpre`、`Cpred`、`Cobs`、`Cpeak`、`C24h`、`C0.5h`、`C_u` 等（`Cmax/D` 仅下标 `max`） | `C` 之后的全部后缀 |
| 半衰期 `t1/2` / `T1/2` / `HL` | `t1/2`、`T1/2`、`t½`、`T½`、`T1/2_z`、`t1/2_z`、`T1/2_Z`、`T1/2z`、`t1/2z`、`T1/2,z`、`t1/2,z,ss`、`T1/2_λz`、`t1/2λz`、`T1/2_Lambda_z`、`t1/2α`、`t1/2β`、`t1/2γ`、`t1/2eff`、`t1/2_el`、`t1/2_term`、`HL_Lambda_z` 等 | `t`/`T`（或 `HL`）之后的全部后缀 |
| 达峰与其他时间 `T` / `t` | `Tmax`、`Tmin`、`Tlast`、`Tlag`、`Tinf`、`tmax`、`tmin`、`tlast`、`tlag`、`tinf`，以及 `,ss`/`_ss`/`_obs`/`_pred`/`_tau`/`_Rate` 等组合（如 `Tmax,ss`、`tmax,ss`、`Tmax_Rate`）；热稳定性参数 `Tm`、`Tm1`、`Tm2`、`Tonset`、`Tagg`、`T_g` | `T`/`t` 之后的全部后缀 |
| 清除率 `CL` / `Cl` | `Cl_obs`、`Cl_pred`、`CL_obs`、`CL_pred`、`Cl_F_obs`、`Cl_F_pred`、`CL_F_obs`、`Cl_ss`、`CL_ss`、`Cl_ss_F`、`CL_ss_F`、`CLz`、`Clz`、`CLr`、`CL_R`、`Cl_R`、`CLh`、`CL_H`、`CLnr`、`CL_NR`、`CLint`、`CLint,u`、`CLint,h`、`CLu,int`、`CLtot`、`CLcr`、`CLp`、`CLu` 等；`CLz/F`、`Clz/F`、`CLss/F` 仅下标 `/F` 前的后缀；`CL/F_obs`、`Cl/F_obs` 仅下标 `_obs`；裸 `CL/F`、`Cl/F` 保持不变 | `CL`/`Cl`（或 `CL/F`）之后的后缀 |
| 表观分布容积 `V` | `Vz`、`Vz_obs`、`Vz_pred`、`Vz_F_obs`、`Vz_F_pred`、`Vss`、`Vss_obs`、`Vss_pred`、`Vss_F_obs`、`Vd`、`Vd_ss`、`Vd,ss`、`Vd_obs`、`Vd,area`、`Vd,β`、`Varea`、`Vbeta`、`Vc`、`Vp`、`Vp1`、`Vp2`、`V0`、`V1`、`V2`、`V3`、`Vmax` 等；`Vz/F`、`Vd/F`、`Vss/F` 仅下标 `/F` 前的后缀；`V/F_obs` 仅下标 `_obs`；裸 `V/F` 保持不变 | `V`（或 `V/F`）之后的后缀 |
| 末端消除速率常数 `λ` / `Lambda` | `λz`、`λ_z`、`λ1`、`λ2`、`λ3`、`λmax`、`λem`、`λex`、`Lambda_z`、`lambda_z`、`Lambda_z_lower`、`Lambda_z_upper`、`Lambda_z_intercept` 等 | `λ` 或 `Lambda`/`lambda` 之后的后缀 |
| 速率与结合常数 `k` / `K` / `pK` / `pA` | `kon`、`koff`、`kel`、`ka`、`ke`、`ke0`、`kcat`、`kdeg`、`ksyn`、`kinact`、`kobs`、`ktr`、`k_in`、`k_d`、`k10`、`k12`、`k21`、`k01`；`Kd`、`Ki`、`Ka`、`Kb`、`Km`、`Keq`、`Kp`、`Kpu`、`Kpuu`、`Kp,uu`、`Kinact`、`K0.5`、`Ki,u`、`K_D`；`pKa`、`pKa1`、`pKb`、`pKd`、`pKi`、`pKw`；`pA2`、`pD2`、`pA10`；`pIC50`、`pEC50` 等 | 主干（`k`/`K`/`pK`/`pA`/`pD`/`pIC` 等）之后的后缀 |
| 药效 / 毒理 / 微生物 / 病毒滴度终点 | `IC`/`EC`/`ED`/`ID`/`LD`/`LC`/`CC`/`TC`/`TD`/`GI` 后接数字（含 `_50`、`,u`、`_u`、`,app`、`,free` 变体，如 `IC50`、`IC50,u`、`EC50_u`）；`AC`/`DC`/`SC` 常见百分位（如 `AC50`、`DC50`、`DC90`、`SC50`）；`STD`/`MIC`/`MBC`/`MFC`/`MEC`/`MPC`/`BMD`/`EID`/`MID`/`TGI` 后接数字（如 `STD10`、`MIC90`、`MBC50`、`BMD10`）；`TCID`/`CCID`/`BMDL`/`BMDU` 后接数字（如 `TCID50`、`CCID50`、`BMDL10`） | 字母主干之后的数字及限定后缀 |
| 药效 / 蓄积 / 生物利用度 / 渗透 / 排泄 / 粒径 | `Emax`、`Emin`、`E0`、`Emax,ss`、`Eavg`、`Imax`、`Imax,u`、`Imax,gut`、`Imax,ss`、`Bmax`、`Smax`、`Rmax`、`R0`、`Rac`、`R_ac`、`Rac,AUC`、`Rac_Cmax`、`R_AUC`、`Dmax`；`Fabs`、`Frel`、`Fbio`、`Foral`、`F_a`；`Papp`、`Peff`；`Ae0-24h`、`Ae0-inf`、`Aelast`、`Ae_last`；`fu`、`f_u`、`fu,p`、`fu,b`、`fu,mic`、`fu,hep`、`fup`、`fub`、`f_m`、`fe0-24h`、`fe_last`；粒径 `Dv10`、`Dv50`、`Dv90`、`Dx50`、`Dn50`、`dv50` 等 | 首字母之后的全部后缀 |

## 匹配边界与限制

术语需要作为独立标记出现。左右紧邻其他英文字母、数字、下划线或相关希腊字母（`α`/`β`/`γ`/`λ`/`τ`）时，不按完整术语匹配，避免误伤代码标识符或普通英文单词（如 `MYSTD20`、`Cmaxed`、`Cmax,ssed`、`Tmax,ssed`、`T1/2,zed`、`EC50like`）；紧邻中文字符（如 `给药后Cmax与T1/2_z`）或英文标点（如 `AUCINF_obs,AUClast,Cl_obs`）可正常识别。

为避免药政申报文档中的常见误报，以下高碰撞符号**默认不处理**：普通化学式（如 `H2O`、`CO2`、`O2`、`Cl2`、`Fe`、`Cu`、`Ca`、`KI`）、色谱柱/周期/分期/天数/四分位数/纸张与常见缩写（如 `C18`、`C8`、`C12`、`T0`–`T4`、`Tg`、`D10`–`D90`、`CD50`、`PD1`、`AC2`、`DC1`、`F1`、`F2`、`Q1`–`Q3`、`R1`、`R2`、`Rsq`、`A4`、`AE`、`QTcF`、`CLR`、`Clint`、`kin`、`kDa`、`fg`、`fm`）。

工具按段落与单元格精确映射位置，自动跳过 Word 域代码（如交叉引用、题注编号域）以防坐标偏移或损坏域，并支持表格与含隐藏文本段落；但仍不处理 Word 公式对象中的数学结构，也不自动设置斜体。

重复运行具有幂等性，提示数量包含已经具备下标格式的匹配项。宏不自动保存或生成新文件，检查后自行保存。
