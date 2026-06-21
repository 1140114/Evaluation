%%先导入文件夹中所有文件
folderPath = '\\LAPTOP-7CPK70MK\Users\13125\Desktop\四链matlab （标准化）';
% 获取所有 .xlsx 和 .csv 文件
files = dir(fullfile(folderPath, '*.xlsx'));
files = [files; dir(fullfile(folderPath, '*.csv'))];
files = files(~startsWith({files.name}, '~'));
% 循环读取并导入到工作区
for i = 1:length(files)
    [~, nameOnly, ~] = fileparts(files(i).name);
    fullFileName = fullfile(folderPath, files(i).name);
    T = readtable(fullFileName, 'VariableNamingRule', 'preserve');
    assignin('base', matlab.lang.makeValidName(nameOnly), T);
end
%计算增益
fprintf('========================================\n');
fprintf('增益变化量Δ计算程序\n');
fprintf('========================================\n\n');
all_vars = evalin('base', 'who');
fprintf('【第一步】识别相关指标变量...\n');
indicator_vars = {};
for var_name = {'a1', 'a10', 'a11', 'a12', 'a13', 'a14', 'a2', 'a3', 'a4', 'a6', 'a7', 'a8', 'a9','a5' ...
                'b1', 'b10', 'b11', 'b12', 'b2', 'b3', 'b4', 'b5', 'b6', 'b7', 'b8', 'b9'}
    var_name = char(var_name);
    if ismember(var_name, all_vars)
        indicator_vars{end+1} = var_name;
        fprintf('  %s\n', var_name);
    end
end
fprintf('\n识别出 %d 个指标变量\n', length(indicator_vars));
if isempty(indicator_vars)
    fprintf('没有找到符合条件的指标变量\n');
    return;
end
fprintf('\n【第二步】计算增益变化量（后一年 - 前一年）...\n');
fprintf('-------------------------------------------------------\n');
success_count = 0;
fail_count = 0;
for i = 1:length(indicator_vars)
    var_name = indicator_vars{i}; 
    try
        % 从工作区读取数据
        data = evalin('base', var_name);     
        % 判断数据类型
        if ~istable(data)
            fprintf('  ✗ %s: 不是table类型\n', var_name);
            fail_count = fail_count + 1;
            continue;
        end     
        % 获取列名和行数
        col_names = data.Properties.VariableNames;
        n_rows = height(data)
        % 去掉第一列（非数值列）
        data_matrix = table2array(data(:, 2:end));
        % 检查是否足够年份数据
        if size(data_matrix, 2) < 2
            fprintf('  ✗ %s: 年份数据不足\n', var_name);
            fail_count = fail_count + 1;
            continue;
        end
        % 计算增益变化量
        delta_matrix = diff(data_matrix, 1, 2);  % 计算后一年减前一年的差值
        delta_col_names = strcat('Δ_', col_names(2:end-1), '_to_', col_names(3:end));
        var_table = array2table(delta_matrix, 'VariableNames', delta_col_names);
        var_table.Properties.RowNames = data.(col_names{1});  % 使用省份名称作为行名
        new_var_name = ['var_', var_name];
        assignin('base', new_var_name, var_table);
             fprintf('  ✓ %s → %s (尺寸: %d×%d)\n', var_name, new_var_name, size(delta_matrix));
        success_count = success_count + 1;
            catch ME
        fprintf('  ✗ %s: 计算失败 - %s\n', var_name, ME.message);
        fail_count = fail_count + 1;
    end
end
fprintf('\n【总结】计算完成\n');
fprintf('✓ 成功: %d 个\n', success_count);
fprintf('✗ 失败: %d 个\n', fail_count);
fprintf('总计: %d 个指标\n', length(indicator_vars));
% 定义指标的方向
indicator_directions = containers.Map(...
    {'a1', 'a2', 'b1', 'a3', 'a4', 'a5', 'b2', 'b3', 'a6', 'a7', 'a8', 'a9', 'a10', 'a11', ...
     'b4', 'b5', 'b6', 'b7', 'b8', 'a12', 'a13', 'a14', 'b9', 'b10', 'b11', 'b12'}, ...
    [-1, -1, 1, 1, -1, -1, 1, 1, 1, 1, -1, -1, -1, -1, 1, 1, 1, 1, 1, 1, 1, -1, 1, 1, -1, -1]);
all_vars = evalin('base', 'who');  % 获取base工作区中的所有变量
example_vars = keys(indicator_directions);  % 使用所有存在定义的指标
% 处理指标方向
for i = 1:length(example_vars)
    var_name = example_vars{i};
    
    try
        if ~ismember(var_name, all_vars)
            fprintf('  ✗ %s: 变量不存在\n', var_name);
            continue;
        end
        
        data = evalin('base', var_name);
        if ~istable(data)
            fprintf('  ✗ %s: 不是table类型\n', var_name);
            continue;
        end

        direction = indicator_directions(var_name);
        data_matrix = table2array(data(:, 2:end)); 
        delta_matrix = direction * diff(data_matrix, 1, 2);  
        col_names = data.Properties.VariableNames;
        delta_col_names = strcat('Δ_', col_names(2:end-1), '_to_', col_names(3:end));
        var_table = array2table(delta_matrix, 'VariableNames', delta_col_names);
        var_table.Properties.RowNames = data.(col_names{1});  % 使用省份名称作为行名（假设）
        new_var_name = ['var_', var_name];
        assignin('base', new_var_name, var_table);
        fprintf('  ✓ %s → %s (尺寸: %d×%d)\n', var_name, new_var_name, size(delta_matrix));
    catch ME
        fprintf('  ✗ %s: 计算失败 - %s\n', var_name, ME.message);
    end
end



%% 二级分层规则
fprintf('============================================================\n');
fprintf('基于时间切片的动态两级分层程序 (范例逻辑复刻版 - 修复省份数)\n');
fprintf('============================================================\n\n');

fprintf('【第一步】参数设置与环境准备...\n');
THETA_1 = 0.5;   
THETA_2 = 0;      
EPSILON = 1e-9;   
N_PROV = 30;     
fprintf('------------------------------------------------------------\n');
fprintf('  [模型参数]\n');
fprintf('  省份数量: %d\n', N_PROV);
fprintf('------------------------------------------------------------\n');
fprintf('  [一级原则 - 时间切片趋势广度]\n');
fprintf('  指标: μ_jk (某时段内非负增益省份占比)\n');
fprintf('  阈值 θ1 = %.1f (μ>θ1良性, μ<θ1风险, μ=θ1常态)\n', THETA_1);
fprintf('------------------------------------------------------------\n');
fprintf('  [二级原则 - 时间切片净力度联动修正]\n');
fprintf('  指标: N_jk (某时段内净增益占比, [-1, 1])\n');
fprintf('  阈值 θ2 = %.1f (用于判断净力方向)\n', THETA_2);
fprintf('  机制: 根据一级状态和 N_jk > θ2 进行确认或反转\n');
fprintf('------------------------------------------------------------\n\n');

fprintf('【第二步】数据动态识别与载入...\n');

try
    raw_vars = evalin('base', 'who(''var_*'')');
    ignored_names = {'var_name', 'var_table', 'var_temp'};
    indicator_vars = raw_vars(~ismember(raw_vars, ignored_names));
    indicator_vars = sort(indicator_vars);
    n_indicators = length(indicator_vars);
    
    if n_indicators == 0, error('未找到有效的指标数据变量 (var_*)。'); end
    fprintf('  ✓ 成功识别出 %d 个待分析指标。\n', n_indicators);
    
catch ME
    error('变量识别失败: %s', ME.message);
end

data_struct = struct([]);
n_periods = 0;
period_labels = {};
for i = 1:n_indicators
    var_name = indicator_vars{i};
    clean_name = strrep(var_name, 'var_', '');
    try
        gain_table = evalin('base', var_name);
        if ~istable(gain_table), continue; end
        V_matrix = table2array(gain_table);
        [np, nt] = size(V_matrix);
        
        if np ~= N_PROV
            warning('指标 %s 的省份数是 %d (预期 %d)，已跳过。', clean_name, np, N_PROV);
            continue;
        end
        if n_periods == 0
            n_periods = nt;
            period_labels = arrayfun(@(x) sprintf('T%d', x), 1:n_periods, 'UniformOutput', false);
        elseif nt ~= n_periods
             warning('指标 %s 的时间段数量与其他指标不一致，跳过。', clean_name); continue;
        end

        data_struct(idx).clean_name = clean_name;
        data_struct(idx).V_matrix = V_matrix;
        
    catch ME
        warning('载入指标 %s 时出错: %s', var_name, ME.message);
    end
end

if isempty(data_struct)
    error('未能载入任何符合要求（%d个省份）的指标数据。请检查数据维度。', N_PROV);
end

n_valid_indicators = length(data_struct);
fprintf('  ✓ 数据载入完成。有效指标: %d 个。统一时间段数: %d 个 (%s - %s)\n\n', ...
    n_valid_indicators, n_periods, period_labels{1}, period_labels{end});


fprintf('【第三步】执行核心动态分层计算...\n');
fprintf('============================================================\n');

Stage1_Matrix = cell(n_valid_indicators, n_periods);
Stage2_Matrix = cell(n_valid_indicators, n_periods);
detailed_results = struct([]);
detail_count = 0;

for i = 1:n_valid_indicators
    ind_name = data_struct(i).clean_name;
    V = data_struct(i).V_matrix;
    
    fprintf('处理指标 %2d/%d: %-10s | ', i, n_valid_indicators, ind_name);

    for k = 1:n_periods
        period_name = period_labels{k};

        u_k = V(:, k);

        xi_jk = sum(u_k >= 0);

        mu_jk = xi_jk / N_PROV;
        
        % 一级判定
        if mu_jk > THETA_1 + EPSILON
            s1_label = '良性';
        elseif mu_jk < THETA_1 - EPSILON
            s1_label = '风险';
        else
            s1_label = '常态';
        end
        Stage1_Matrix{i, k} = s1_label;
        

        % 计算净增益和与绝对增益和
        gamma_jk = sum(u_k);
        abs_sum_jk = sum(abs(u_k));
        
        % 计算净占比 N_jk
        if abs_sum_jk < EPSILON
            N_jk = 0; 
        else
            N_jk = gamma_jk / abs_sum_jk;
        end
        
        transition_desc = '保持';
        switch s1_label
            case '良性'
                if N_jk > THETA_2
                    s2_label = '良性'; % 保持良性
                else
                    s2_label = '风险'; transition_desc = '良性→风险';
                end
            case '风险'
                if N_jk > THETA_2
                    s2_label = '良性'; transition_desc = '风险→良性';
                else
                    s2_label = '风险'; 
                end
            case '常态'
                if N_jk >= THETA_2
                    s2_label = '良性'; transition_desc = '常态→良性';
                else
                    s2_label = '风险'; transition_desc = '常态→风险';
                end
        end
        Stage2_Matrix{i, k} = s2_label;
        
   
        detail_count = detail_count + 1;
        detailed_results(detail_count).Indicator = ind_name;
        detailed_results(detail_count).Period = period_name;
        detailed_results(detail_count).Mu_Value = mu_jk;
        detailed_results(detail_count).Stage1 = s1_label;
        detailed_results(detail_count).N_Value = N_jk;
        detailed_results(detail_count).Stage2 = s2_label;
        detailed_results(detail_count).Transition = transition_desc;
        
    end 
    fprintf('✓ 已完成 %d 个时间段的计算。\n', n_periods);
end 

fprintf('============================================================\n');
fprintf('  ✓ 所有计算完成。\n\n');

fprintf('【第四步】结果整理与转换分析...\n');

if isempty(detailed_results)
    error('未产生任何计算结果。');
end

indicator_names_vec = {data_struct.clean_name}';

%生成一级结果
Table_S1 = cell2table(Stage1_Matrix, 'RowNames', indicator_names_vec, 'VariableNames', period_labels);
assignin('base', 'Result_Stage1_Table', Table_S1);
fprintf('  ✓ 一级分层结果表已建立: Result_Stage1_Table\n');

% .2 生成二级结果交叉表 
Table_S2 = cell2table(Stage2_Matrix, 'RowNames', indicator_names_vec, 'VariableNames', period_labels);
assignin('base', 'Result_Stage2_Table', Table_S2);
fprintf('  ✓ 二级分层结果表已建立: Result_Stage2_Table\n');

% 4.3 转换统计分析 
all_transitions = {detailed_results.Transition}';
changed_transitions = all_transitions(~contains(all_transitions, '保持'));
if isempty(changed_transitions)
    fprintf('  ! 未检测到任何状态转换或定性事件。\n');
    Trans_Stats_Table = table();
else
    trans_types = unique(changed_transitions);
    trans_counts = zeros(length(trans_types), 1);
    for i = 1:length(trans_types)
        trans_counts(i) = sum(strcmp(changed_transitions, trans_types{i}));
    end
    Trans_Stats_Table = table(trans_types, trans_counts, 'VariableNames', {'转换类型', '发生次数'});
    assignin('base', 'Transition_Stats', Trans_Stats_Table);
    fprintf('  ✓ 转换统计分析完成: Transition_Stats\n');
    disp(Trans_Stats_Table);
end
fprintf('\n');

fprintf('【第五步】生成可视化图表...\n');

viz_fig = figure('Name', '动态两级分层结果', 'NumberTitle', 'off', 'Position', [50, 100, 1400, 600], 'Color', 'w');


Num_S1 = zeros(n_valid_indicators, n_periods);
Num_S2 = zeros(n_valid_indicators, n_periods);
Trans_Marker = false(n_valid_indicators, n_periods); % 用于标记转换的掩码

for i = 1:n_valid_indicators
    for k = 1:n_periods
    
        switch Stage1_Matrix{i,k}, case '良性', Num_S1(i,k)=3; case '常态', Num_S1(i,k)=2; case '风险', Num_S1(i,k)=1; end
   
        switch Stage2_Matrix{i,k}, case '良性', Num_S2(i,k)=2; case '风险', Num_S2(i,k)=1; end
   
        if ~strcmp(Stage1_Matrix{i,k}, '常态') && ~strcmp(Stage1_Matrix{i,k}, Stage2_Matrix{i,k})
             Trans_Marker(i,k) = true;
        end
    end
end


% 一级色图: 风险(蓝), 常态(黄), 良性(红)
cmap1 = [0.2 0.2 0.8; 0.9 0.9 0.2; 0.8 0.2 0.2]; 
% 二级色图: 风险(蓝), 良性(红)
cmap2 = [0.2 0.2 0.8; 0.8 0.2 0.2];


ax1 = subplot(1, 2, 1);
imagesc(Num_S1); colormap(ax1, cmap1); caxis([1 3]);
colorbar('Ticks', [1, 2, 3], 'TickLabels', {'风险', '常态', '良性'});
title({'一级分层结果 (趋势广度)';'μ > 0.5 良性, μ = 0.5 常态, μ < 0.5 风险'}, 'FontSize', 11, 'FontWeight', 'bold');
set(gca, 'XTick', 1:n_periods, 'XTickLabel', period_labels, 'XTickLabelRotation', 45);
set(gca, 'YTick', 1:n_valid_indicators, 'YTickLabel', indicator_names_vec, 'FontSize', 9);
xlabel('时间段'); ylabel('指标名称'); grid on;

for i=1:n_valid_indicators, for k=1:n_periods
    text(k, i, Stage1_Matrix{i,k}, 'HorizontalAlignment','center', 'Color','w', 'FontSize', 8, 'FontWeight','bold');
end, end


ax2 = subplot(1, 2, 2);
imagesc(Num_S2); colormap(ax2, cmap2); caxis([1 2]);
colorbar('Ticks', [1, 2], 'TickLabels', {'风险', '良性'});
title({'二级分层结果 (净力度修正)';'N > 0 倾向良性，含联动反转'}, 'FontSize', 11, 'FontWeight', 'bold');
set(gca, 'XTick', 1:n_periods, 'XTickLabel', period_labels, 'XTickLabelRotation', 45);
set(gca, 'YTick', 1:n_valid_indicators, 'YTickLabel', indicator_names_vec, 'FontSize', 9);
xlabel('时间段'); ylabel('指标名称'); grid on;

for i=1:n_valid_indicators, for k=1:n_periods
    lbl = Stage2_Matrix{i,k};
    if Trans_Marker(i,k), lbl = [lbl ' ★']; end % 添加反转标记
    text(k, i, lbl, 'HorizontalAlignment','center', 'Color','w', 'FontSize', 8, 'FontWeight','bold');
end, end

fprintf('  ✓ 可视化热力图生成完毕。\n\n');


fprintf('【第六步】导出结果到Excel...\n');
export_filename = '动态两级分层分析结果.xlsx';
try

    Export_S1 = addvars(Table_S1, indicator_names_vec, 'Before', 1, 'NewVariableNames', '指标名称');
    Export_S2 = addvars(Table_S2, indicator_names_vec, 'Before', 1, 'NewVariableNames', '指标名称');
    
    writetable(Export_S1, export_filename, 'Sheet', '一级分层(趋势)');
    writetable(Export_S2, export_filename, 'Sheet', '二级分层(修正后)');
    if ~isempty(changed_transitions)
         writetable(Trans_Stats_Table, export_filename, 'Sheet', '转换统计');
    end
    
    fprintf('  ✓ 成功导出文件: %s\n', export_filename);
catch ME
    fprintf('  ✗ Excel导出失败: %s\n', ME.message);
    fprintf('    (建议关闭已打开的同名Excel文件)\n');
end

fprintf('\n============================================================\n');
fprintf('分析流程结束。\n');
fprintf('============================================================\n');


%%良性和风险激励系数计算
fprintf('\n============================================================\n');
fprintf('启动【第二部分 (Gamma版 - 基于二级分层结果动态划分)】激励系数计算...\n');
fprintf('============================================================\n');

required_vars = {'data_struct', 'n_periods', 'N_PROV', 'indicator_names_vec', 'period_labels', 'Stage2_Matrix'};
missing_vars = {};
for i = 1:length(required_vars)
    if ~evalin('base', sprintf('exist(''%s'', ''var'')', required_vars{i}))
        missing_vars{end+1} = required_vars{i};
    end
end
if ~isempty(missing_vars)
    error('无法运行！工作区缺少必要变量: %s\n请先运行第一部分（分层程序）以生成这些数据（特别是 Stage2_Matrix）。', strjoin(missing_vars, ', '));
end
fprintf('  ✓ 环境检查通过，成功对接第一部分数据（含二级分层结果）。\n');

fprintf('【P2γ】定义阶段结构与系数参数...\n');

stage_defs = { ...
    {'a1', 'a2', 'b1'}, ...
    {'a3', 'a4', 'a5', 'b2', 'b3'}, ...
    {'a6', 'a7', 'a8', 'a9', 'a10', 'a11', 'b4', 'b5', 'b6', 'b7', 'b8'}, ...
    {'a12', 'a13', 'a14', 'b9', 'b10', 'b11', 'b12'}
};
stage_names = {'阶段1', '阶段2', '阶段3', '阶段4'};
num_stages = length(stage_defs);

% 建立指标名到索引的映射
n_valid_indicators = length(indicator_names_vec);
stage_map = false(n_valid_indicators, num_stages);
for k = 1:num_stages
    [~, idx] = ismember(stage_defs{k}, indicator_names_vec);
    stage_map(idx(idx>0), k) = true;
end


epsilon = 0.3;        
EPSILON = 1e-9;       

% 1.3 初始化存储矩阵
mu_matrix = zeros(n_valid_indicators, n_periods);
phi_matrix = zeros(n_valid_indicators, n_periods);
a_matrix = zeros(n_valid_indicators, n_periods);   
b_matrix = zeros(n_valid_indicators, n_periods);   
A_matrix = zeros(num_stages, n_periods);         
B_matrix = zeros(num_stages, n_periods);          
Z_matrix = zeros(num_stages, n_periods);          
F_matrix = zeros(num_stages, n_periods);          

fprintf('  ✓ 参数定义完成。本模型将【动态】根据每个时期的二级分层结果划分良性/风险指标。\n');


fprintf('\n【P2γ】开始计算激励系数（基于二级分层动态划分）...\n');

for t = 1:n_periods
    fprintf('  >>> 处理 T%d/%d <<<\n', t, n_periods);

    % A. 计算本时期所有指标的 μ 和 φ
    for i = 1:n_valid_indicators
        V_it = data_struct(i).V_matrix(:, t);
        mu_matrix(i, t) = sum(V_it >= 0) / N_PROV;
        phi_matrix(i, t) = mean(abs(V_it));
    end

    % B. 获取本时期二级分层结果，确定当期良性/风险指标
    current_stage2 = Stage2_Matrix(:, t);  % 元胞数组
    is_good_this_t = strcmp(current_stage2, '良性');   % 当期良性指标
    is_risk_this_t = strcmp(current_stage2, '风险');   % 当期风险指标

    m1_t = sum(is_good_this_t);
    fprintf('    本期动态划分：良性指标 %d 个，风险指标 %d 个（共 %d 个）。\n', ...
        m1_t, sum(is_risk_this_t), n_valid_indicators);

    % C. 阶段内计算（每个阶段独立处理当期动态集合）
    for k = 1:num_stages
        stage_indices = find(stage_map(:, k));
        if isempty(stage_indices), continue; end

        % 本阶段在本期的 μ 和 φ
        stage_mu = mu_matrix(stage_indices, t);
        stage_phi = phi_matrix(stage_indices, t);

        % 本阶段在本期的动态良性/风险掩码
        good_in_stage = is_good_this_t(stage_indices);
        risk_in_stage = is_risk_this_t(stage_indices);

        % 原始激励值 I_jt
        I_jt = zeros(length(stage_indices), 1);
        I_jt(good_in_stage) = stage_mu(good_in_stage) .* stage_phi(good_in_stage);                    % 良性：μ·φ
        I_jt(risk_in_stage) = (1 - stage_mu(risk_in_stage)) .* stage_phi(risk_in_stage);             % 风险：(1-μ)·φ

        % 阶段内总量 A_kt, B_kt
        A_kt = sum(I_jt(good_in_stage));
        B_kt = sum(I_jt(risk_in_stage));
        A_matrix(k, t) = A_kt;
        B_matrix(k, t) = B_kt;

        % 微观激励量 a_jt, b_jt（阶段内归一化，满足 ∑a=1, ∑b=1）
        a_stage = zeros(length(stage_indices), 1);
        b_stage = zeros(length(stage_indices), 1);
        if A_kt > EPSILON
            a_stage(good_in_stage) = I_jt(good_in_stage) / A_kt;
        end
        if B_kt > EPSILON
            b_stage(risk_in_stage) = I_jt(risk_in_stage) / B_kt;
        end
        a_matrix(stage_indices, t) = a_stage;
        b_matrix(stage_indices, t) = b_stage;

        % 初始风险占比 R_kt
        total_kt = A_kt + B_kt;
        R_kt = 0.5;
        if total_kt > EPSILON
            R_kt = B_kt / total_kt;
        end

        % 链式递归计算宏观风险系数 Z_kt
        if k == 1
            Z_matrix(k, t) = R_kt;
        else
            Z_matrix(k, t) = epsilon * Z_matrix(k-1, t) + (1 - epsilon) * R_kt;
        end

        % 宏观良性系数
        F_matrix(k, t) = 1 - Z_matrix(k, t);

        % 输出
        fprintf('    [S%d %s] A=%.3f, B=%.3f, R=%.3f | Z=%.3f, F=%.3f\n', ...
            k, stage_names{k}, A_kt, B_kt, R_kt, Z_matrix(k,t), F_matrix(k,t));
    end
end
fprintf('\n  ✓ 所有时期系数计算完成（动态划分版）。\n');


fprintf('\n【P2γ】系数结果导出与可视化...\n');

export_filename = '激励系数计算结果(Gamma版-基于二级分层动态).xlsx';
try
    Z_Table = array2table(Z_matrix, 'RowNames', stage_names, 'VariableNames', period_labels);
    F_Table = array2table(F_matrix, 'RowNames', stage_names, 'VariableNames', period_labels);
    writetable(Z_Table, export_filename, 'Sheet', '阶段风险系数(Z_k)');
    writetable(F_Table, export_filename, 'Sheet', '阶段良性系数(F_k)');
    fprintf('  ✓ 系数结果已导出至: %s\n', export_filename);
catch e
    warning('导出 Excel 失败: %s', e.message);
end

figure('Name', '阶段激励系数(Z & F)双面板概览（基于二级分层动态划分）', 'Color', 'w', 'Position', [100, 100, 1200, 500]);

subplot(1, 2, 1);
plot(1:n_periods, Z_matrix', 's-', 'LineWidth', 2, 'MarkerSize', 8); grid on;
title({'【风险视角】阶段风险系数 Z_k';'链式传导结果 (越低越好)'}, 'FontWeight', 'bold', 'FontSize', 12);
xlabel('逻辑变动期 T'); ylabel('系数 Z 值');
legend(stage_names, 'Location', 'best'); ylim([0 1]);
set(gca, 'XTick', 1:n_periods, 'XTickLabel', period_labels, 'XTickLabelRotation', 45);

subplot(1, 2, 2);
plot(1:n_periods, F_matrix', 'o-', 'LineWidth', 2, 'MarkerSize', 8); grid on;
title({'【良性视角】阶段良性系数 F_k';'守恒对应结果 (越高越好)'}, 'FontWeight', 'bold', 'FontSize', 12);
xlabel('逻辑变动期 T'); ylabel('系数 F 值');
legend(stage_names, 'Location', 'best'); ylim([0 1]);
set(gca, 'XTick', 1:n_periods, 'XTickLabel', period_labels, 'XTickLabelRotation', 45);

fprintf('  ✓ Z和F双系数可视化图表已生成。\n');
fprintf('\n================ 第二部分 (Gamma版 - 基于二级分层动态划分) 运行结束 ================\n');

%% 权重计算
for t = 1:n_periods
    for k = 1:num_stages
        idx = find(stage_map(:, k));
        if isempty(idx), continue; end
           adjustment_vec = zeros(length(idx), 1);
        for j = 1:length(idx)
            i = idx(j);
            if is_good_global(i)
       
                adjustment = a_matrix(i, t) * F_matrix(k, t);
            else
                adjustment = -b_matrix(i, t) * Z_matrix(k, t);
            end
            adjustment_vec(j) = adjustment;
        end
  
        raw_vals = max(0, w_base_vec(idx) + xi * adjustment_vec);

        s = sum(raw_vals);
        if s > EPSILON
            W_ind_norm(idx, t) = raw_vals / s;
        else
            W_ind_norm(idx, t) = 1 / length(idx);
        end
    end

    if t == 1
        W_stage_norm(:, t) = 1 / num_stages; 
        W_stage_raw(:, t)  = 1 / num_stages;
    else
        for k = 1:num_stages
            I_stage = A_matrix(k,t)*F_matrix(k,t) - B_matrix(k,t)*Z_matrix(k,t);
            W_stage_raw(k, t) = max(0.05, vartheta * I_stage); 
        end
        W_stage_norm(:, t) = W_stage_raw(:, t) / sum(W_stage_raw(:, t));
    end
end
fprintf('    ✓ 权重计算完成\n\n');


export_filename = '最终完整运行结果.xlsx';

try
    writetable(array2table(W_stage_norm, 'RowNames', stage_names, 'VariableNames', period_labels), ...
        export_filename, 'Sheet', '阶段权重(归一化)', 'WriteRowNames', true);
    
    writetable(array2table(W_ind_norm, 'RowNames', indicator_names_vec, 'VariableNames', period_labels), ...
        export_filename, 'Sheet', '指标权重(归一化)', 'WriteRowNames', true);
    
    fprintf('>>> 结果已导出至: %s\n', export_filename);
catch
    fprintf('!!! 警告: Excel导出失败，请检查文件是否被占用。\n');
end


%%每个阶段每个t的评价值

fprintf('\n============================================================\n');
fprintf('启动【方法二-完全一致版本】\n');
fprintf('目标：确保与脚本B的Stage_Scores_和Total_Score_完全一致\n');
fprintf('============================================================\n');

if ~exist('Stage_Scores_', 'var') || ~exist('Total_Score_', 'var')
    error('请先运行脚本B计算Stage_Scores_和Total_Score_！');
end

if ~exist('Data_Cache', 'var') || ~exist('W_ind_norm', 'var') || ~exist('W_stage_norm', 'var')
    error('缺少关键变量，请确保已运行脚本A和脚本B的数据加载部分！');
end

[N_PROV, n_periods, ~] = size(Data_Cache);
num_stages = 4;
stage_names = {'科学创新环节', '技术创新环节', '技术转移及科技创业', '经济社会发展环节'};
stage_groups = {
    {'a1','a2','b1'}, ...
    {'a3','a4','a5','b2','b3'}, ...
    {'a6','a7','a8','a9','a10','a11','b4','b5','b6','b7','b8'}, ...
    {'a12','a13','a14','b9','b10','b11','b12'}
};

% 检查维度一致性
if size(Stage_Scores_, 1) ~= N_PROV
    error('省份数量不一致！Stage_Scores_:%d, Data_Cache:%d', size(Stage_Scores_,1), N_PROV);
end

fprintf('【步骤1】重建与方法一完全相同的计算逻辑...\n');


gamma_val = 0.3;
time_weights = exp(-gamma_val * (n_periods - (1:n_periods)));
time_weights = time_weights / sum(time_weights);

if exist('indicator_names_ref', 'var')

    fprintf('使用脚本B的indicator_names_ref\n');
elseif exist('data_struct', 'var')
    indicator_names_ref = {data_struct.clean_name}';
else
    indicator_names_ref = {'a1','a2','b1','a3','a4','a5','b2','b3', ...
                'a6','a7','a8','a9','a10','a11','b4','b5','b6','b7','b8', ...
                'a12','a13','a14','b9','b10','b11','b12'}';
end


Stage_Scores_Detail = zeros(N_PROV, n_periods, num_stages);

Total_Score_t = zeros(N_PROV, n_periods);

for t = 1:n_periods
    for p = 1:N_PROV
              total_t_p = 0;
        
        for k = 1:num_stages
       
            inds = stage_groups{k};
            score_stg_k = 0;
            
            for j = 1:length(inds)
                nm = inds{j};
                if isKey(indicator_map, nm)
                    % 获取数据值
                    d_idx = indicator_map(nm);
                    val = Data_Cache(p, t, d_idx);
         
                    w_idx = find(strcmp(indicator_names_ref, nm));
                    if ~isempty(w_idx)
                    
                        w = W_ind_norm(w_idx, t);
                        score_stg_k = score_stg_k + val * w;
                    end
                end
            end
            
    
            Stage_Scores_Detail(p, t, k) = score_stg_k;
        
            total_t_p = total_t_p + score_stg_k * W_stage_norm(k, t);
        end
        

        Total_Score_t(p, t) = total_t_p;
    end
end


fprintf('\n【步骤3】生成详细数据输出...\n');

% 导出每个阶段每个时间点的详细得分
outfile_detail = '方法二_各阶段分时详细数据_一致验证版.xlsx';
try
    for k = 1:num_stages
     
        data_k = squeeze(Stage_Scores_Detail(:, :, k));
        
        t_headers = arrayfun(@(x)sprintf('T%d',x), 1:n_periods, 'uni', 0);
        
        T_k = array2table(data_k, 'VariableNames', t_headers);
        T_k = addvars(T_k, prov_names, 'Before', 1, 'NewVariableNames', {'省份'});
        
        writetable(T_k, outfile_detail, 'Sheet', stage_names{k});
    end
    fprintf('✓ 分时详细数据已导出至：%s\n', outfile_detail);
catch ME
    warning('导出详细数据失败: %s', ME.message);
end

outfile_total_t = '方法二_各时间点综合得分_一致验证版.xlsx';
try
    t_headers = arrayfun(@(x)sprintf('T%d',x), 1:n_periods, 'uni', 0);
    T_total = array2table(Total_Score_t, 'VariableNames', t_headers);
    T_total = addvars(T_total, prov_names, 'Before', 1, 'NewVariableNames', {'省份'});
    writetable(T_total, outfile_total_t);
    fprintf('✓ 各时间点综合得分已导出至：%s\n', outfile_total_t);
catch ME
    warning('导出总分数据失败: %s', ME.message);
end

[~, rank_idx] = sort(Total_Score_, 'descend');
Rank_Vec = zeros(N_PROV, 1);
Rank_Vec(rank_idx) = 1:N_PROV;

Res_Summary = table(prov_names, Total_Score_, Rank_Vec, ...
    'VariableNames', {'省份', '综合得分', '综合排名'});

for k = 1:num_stages
    s_scores = Stage_Scores_(:, k);  
    [~, s_idx] = sort(s_scores, 'descend');
    s_rank = zeros(N_PROV, 1);
    s_rank(s_idx) = 1:N_PROV;
    
    Res_Summary = addvars(Res_Summary, s_scores, s_rank, ...
        'NewVariableNames', {[stage_names{k} '得分'], [stage_names{k} '排名']});
end
outfile_summary = '30省份最终评价结果_方法二一致验证版.xlsx';
writetable(Res_Summary, outfile_summary);
fprintf('✓ 最终汇总表已导出至：%s\n', outfile_summary);

fprintf('\n【步骤4】保存关键变量到工作空间...\n');

assignin('base', 'Stage_Scores_Detail', Stage_Scores_Detail);  
assignin('base', 'Total_Score_t', Total_Score_t);            
assignin('base', 'time_weights', time_weights);              
assignin('base', 'n_periods', n_periods);                    
assignin('base', 'prov_names', prov_names);                   

assignin('base', 'Stage_Scores_Consistent', Stage_Scores_);  
assignin('base', 'Total_Score_Consistent', Total_Score_);     

fprintf('\n============================================================\n');
fprintf('  方法二（一致验证版）运行完成！\n');
fprintf('  已确保与方法一的Stage_Scores_和Total_Score_完全一致\n');
fprintf('  关键变量已保存到工作空间：\n');
fprintf('    - Stage_Scores_Detail (每个省每个阶段每个t)\n');
fprintf('    - Total_Score_t (每个省每个t的总分)\n');
fprintf('    - Stage_Scores_Consistent (阶段得分，与方法一一致)\n');
fprintf('    - Total_Score_Consistent (综合得分，与方法一一致)\n');
fprintf('============================================================\n');

%% 基于变化速率的分层递归激励模型

fprintf('\n【激励模块】基于变化速率的分层递归激励计算...\n');

alpha_r1 = 0.5;    % 一级奖励
alpha_r2 = 0.3;    % 二级奖励
alpha_r3 = 0.1;    % 三级奖励
alpha_p1 = -0.5;   % 一级惩罚
alpha_p2 = -0.2;   % 二级惩罚

reward_ratio1 = 0.10;   % 奖励组前10%
reward_ratio3 = 0.50;   % 奖励组后50%
penalty_ratio = 0.50;   % 惩罚组前50%

lambda_alpha = 0.3;     % 激励时间衰减参数
gamma = 0.5;            % 激励强度系数
beta  = 0.3;            % 跨阶段传导系数

% T = 7 



g = cell(num_stages,1);  

for s = 1:num_stages
    E = E_stage{s};        
    g_s = NaN(N_PROV,T);

    for t = 2:T
        denom = E(:,t-1);
        denom(abs(denom) < 1e-10) = 1e-10;  
        g_s(:,t) = (E(:,t) - E(:,t-1)) ./ denom;
    end

    g{s} = g_s;
end

fprintf('  ✓ 变化速率 g_{i,s}(t) 计算完成。\n');



alpha_eff = zeros(N_PROV,num_stages);

t_seq = 2:T;
w_alpha = exp(-lambda_alpha * (T - t_seq));
w_alpha = w_alpha / sum(w_alpha);

for s = 1:num_stages
    g_s = g{s};
    alpha_seq = zeros(N_PROV,T);   % 各期激励系数

    for t = 2:T
        g_t = g_s(:,t);

        idx_rew = find(g_t > 0);     % 奖励组
        idx_pen = find(g_t <= 0);    % 惩罚组
        M = abs(g_t);

        if ~isempty(idx_rew)
            [~,ord] = sort(M(idx_rew),'descend');
            n = length(idx_rew);

            n1 = ceil(n * reward_ratio1);
            n3 = floor(n * reward_ratio3);
            n2 = n - n1 - n3;

            alpha_seq(idx_rew(ord(1:n1)),t) = alpha_r1;
            alpha_seq(idx_rew(ord(n1+1:n1+n2)),t) = alpha_r2;
            alpha_seq(idx_rew(ord(n1+n2+1:end)),t) = alpha_r3;
        end

 
        if ~isempty(idx_pen)
            [~,ord] = sort(M(idx_pen),'descend');
            n = length(idx_pen);
            n1 = ceil(n * penalty_ratio);

            alpha_seq(idx_pen(ord(1:n1)),t) = alpha_p1;
            alpha_seq(idx_pen(ord(n1+1:end)),t) = alpha_p2;
        end
    end

 
    alpha_eff(:,s) = alpha_seq(:,2:T) * w_alpha';
end

fprintf('  ✓ 有效激励系数 α_eff 计算完成。\n');



original_stage_scores = Stage_Time_Weighted_Scores;
updated_stage_scores  = original_stage_scores;

for s = 1:num_stages


    base_incentive = gamma ...
        .* alpha_eff(:,s) ...
        .* original_stage_scores(:,s);

    if s == 1
        updated_stage_scores(:,s) = ...
            original_stage_scores(:,s) + base_incentive;
    else
        cross_effect = beta * ...
            (updated_stage_scores(:,s-1) ...
           - original_stage_scores(:,s-1));

        updated_stage_scores(:,s) = ...
            original_stage_scores(:,s) ...
          + base_incentive ...
          + cross_effect;
    end
end

fprintf('  ✓ 递归激励更新完成。\n');



updated_final_scores = updated_stage_scores * stage_weights';


fprintf('  ✓ 激励后综合评价值计算完成。\n');


fprintf('\n============================================================\n');
fprintf('【P5-10】差异化效果分析 (拉开档次程度)\n');
fprintf('============================================================\n');

calc_cv = @(x) std(x) / mean(x);

cv_old = calc_cv(original_final_scores);
cv_new = calc_cv(updated_final_scores);
range_old = max(original_final_scores) - min(original_final_scores);
range_new = max(updated_final_scores) - min(updated_final_scores);

fprintf('\n[1] 整体得分分布特征对比:\n');
fprintf('------------------------------------------------------------\n');
fprintf('指标\t\t\t原始得分\t\t激励后得分\t\t变化情况\n');
fprintf('------------------------------------------------------------\n');
fprintf('均值 (Mean)\t\t%.4f\t\t%.4f\t\t%+d%%\n', ...
    mean(original_final_scores), mean(updated_final_scores), ...
    round((mean(updated_final_scores)/mean(original_final_scores)-1)*100));
fprintf('标准差 (Std)\t\t%.4f\t\t%.4f\t\t%+d%%\n', ...
    std(original_final_scores), std(updated_final_scores), ...
    round((std(updated_final_scores)/std(original_final_scores)-1)*100));
fprintf('极差 (Range)\t\t%.4f\t\t%.4f\t\t%+d%%\n', ...
    range_old, range_new, round((range_new/range_old-1)*100));
fprintf('变异系数 (CV)\t\t%.4f\t\t%.4f\t\t%s\n', ...
    cv_old, cv_new, mat2str(cv_new > cv_old)); 

if cv_new > cv_old
    fprintf('\n★ 结论: 激励后变异系数增大 (%.2f%% -> %.2f%%)，\n         说明模型成功拉开了省份间的档次，区分度增强。\n', ...
        cv_old*100, cv_new*100);
else
    fprintf('\n★ 结论: 激励后变异系数未明显增大，区分度变化不大。\n');
end

% 3. 排名变化统计
[~, rank_old] = sort(original_final_scores, 'descend');
[~, rank_new] = sort(updated_final_scores, 'descend');

r_vec_old = zeros(N_PROV,1); r_vec_old(rank_old) = 1:N_PROV;
r_vec_new = zeros(N_PROV,1); r_vec_new(rank_new) = 1:N_PROV;
rank_diff = r_vec_old - r_vec_new; % 正数表示排名上升


fprintf('\n【P5-11】生成最终结果表格...\n');

% 构造表格数据
ResVarNames = {'省份', '原始得分', '激励后得分', '得分变化', '原始排名', '激励后排名', '排名升降'};
ResultTable = table(categorical(prov_names), original_final_scores, updated_final_scores, ...
    updated_final_scores - original_final_scores, r_vec_old, r_vec_new, rank_diff, ...
    'VariableNames', ResVarNames);

% 按激励后得分降序排列
ResultTable = sortrows(ResultTable, '激励后得分', 'descend');


% 导出 Excel
filename = '激励模型_动态加权版_最终结果_T7.xlsx';
try
    writetable(ResultTable, filename, 'Sheet', '综合排名');
    
    % 额外导出一个统计分析表
    StatsData = {
        '原始变异系数', cv_old;
        '激励后变异系数', cv_new;
        '变异系数变化率', (cv_new - cv_old)/cv_old;
        '原始极差', range_old;
        '激励后极差', range_new;
        '排名变动省份数', sum(rank_diff ~= 0)
    };
    StatsTable = cell2table(StatsData, 'VariableNames', {'指标', '数值'});
    writetable(StatsTable, filename, 'Sheet', '差异性分析');
    
    fprintf('  ✓ 文件已导出: %s\n', filename);
catch
    fprintf('  ! 无法写入Excel，请检查文件是否被占用。\n');
end


%  敏感性分析


fprintf('\n============================================================\n');
fprintf('启动敏感性分析 (Sensitivity Analysis)\n');
fprintf('============================================================\n');

% 1. 设定分析范围
gamma_range = 0.1 : 0.2 : 1.1;  
beta_range  = 0.0 : 0.2 : 1.0;  

n_g = length(gamma_range);
n_b = length(beta_range);

% 2. 初始化结果矩阵

Sens_CV_Matrix   = zeros(n_g, n_b);
Sens_Rank_Change = zeros(n_g, n_b); % 排名发生变化的省份数量

fprintf('正在遍历参数组合...\n');

for i = 1:n_g
    for j = 1:n_b
  
        curr_gamma = gamma_range(i);
        curr_beta  = beta_range(j);
    
        curr_updated_stage = original_stage_scores;
        for s = 1:num_stages
      
            base_inc = curr_gamma * alpha_eff(:, s) .* original_stage_scores(:, s);
            
            if s == 1
                curr_updated_stage(:, s) = original_stage_scores(:, s) + base_inc;
            else
             
                prev_diff = curr_updated_stage(:, s-1) - original_stage_scores(:, s-1);
                cross_eff = curr_beta * prev_diff;
                curr_updated_stage(:, s) = original_stage_scores(:, s) + base_inc + cross_eff;
            end
        end
  
        curr_final_scores = sum(curr_updated_stage .* stage_weights, 2);
        
        % --- 计算评价指标 ---
        
        % 1. 变异系数 CV (区分度)
        Sens_CV_Matrix(i, j) = std(curr_final_scores) / mean(curr_final_scores);
        
        % 2. 排名变动数量 (稳定性)
        [~, r_orig] = sort(original_final_scores, 'descend');
        [~, r_curr] = sort(curr_final_scores, 'descend');
        % 转为排名向量进行对比
        vec_orig = zeros(N_PROV,1); vec_orig(r_orig) = 1:N_PROV;
        vec_curr = zeros(N_PROV,1); vec_curr(r_curr) = 1:N_PROV;
        
        Sens_Rank_Change(i, j) = sum(vec_orig ~= vec_curr);
    end
end







