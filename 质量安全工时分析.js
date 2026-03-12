// 全局变量
let rawData = null;
let processedData = null;
let filteredData = null; // 筛选后的数据
let currentCharts = {};
let selectedVersionIndex = null;

// 理想配色方案
const IDEAL_COLORS = {
    primary: '#037765',      // 理想绿
    primaryLight: '#68A89D', // 深绿60%
    primaryLighter: '#C4E0DC', // 深绿20%
    secondary: '#CEA472',    // 暖金
    secondaryLight: '#E3B88F', // 暖金70%
    accent: '#D89B5F',       // 曜金色
    dark: '#002D28',         // 深绿100%
    gray: '#676969',         // 高级灰
    success: '#037765',
    warning: '#D89B5F',
    danger: '#f56565'
};

// 注册 Chart.js 数据标签插件（全局注册）
if (typeof Chart !== 'undefined' && typeof ChartDataLabels !== 'undefined') {
    Chart.register(ChartDataLabels);
    console.log('✅ Chart.js 数据标签插件已注册');
}

// 显示指定区域
function showSection(sectionId) {
    // 隐藏所有内容区域
    const sections = document.querySelectorAll('.content-section');
    sections.forEach(section => section.style.display = 'none');

    // 显示选中的区域
    const targetSection = document.getElementById('section-' + sectionId);
    if (targetSection) {
        targetSection.style.display = 'block';
    }

    // 更新导航激活状态
    const navItems = document.querySelectorAll('.nav-item, .nav-sub-item');
    navItems.forEach(item => item.classList.remove('active'));
    if (event && event.target) {
        event.target.classList.add('active');
    }
}

// 文件上传处理
function handleFileUpload(event) {
    console.log('File upload triggered');
    const file = event.target.files[0];
    if (file) {
        console.log('File selected:', file.name);
        processExcelFile(file);
    } else {
        console.log('No file selected');
    }
}

// 拖拽处理
function handleDragOver(event) {
    event.preventDefault();
    event.stopPropagation();
    document.getElementById('uploadArea').classList.add('dragover');
}

function handleDragLeave(event) {
    event.preventDefault();
    event.stopPropagation();
    document.getElementById('uploadArea').classList.remove('dragover');
}

function handleDrop(event) {
    event.preventDefault();
    event.stopPropagation();
    document.getElementById('uploadArea').classList.remove('dragover');

    const files = event.dataTransfer.files;
    if (files.length > 0) {
        processExcelFile(files[0]);
    }
}

// 处理Excel文件
function processExcelFile(file) {
    console.log('开始处理文件:', file.name, '大小:', file.size);

    const reader = new FileReader();

    reader.onload = function(e) {
        try {
            console.log('文件读取完成，开始解析...');
            const data = new Uint8Array(e.target.result);
            const workbook = XLSX.read(data, { type: 'array' });
            console.log('工作簿读取成功，Sheet数量:', workbook.SheetNames.length);

            const firstSheet = workbook.Sheets[workbook.SheetNames[0]];
            const jsonData = XLSX.utils.sheet_to_json(firstSheet, { header: 1, defval: '' });
            console.log('数据解析成功，总行数:', jsonData.length);

            rawData = jsonData;
            processData(jsonData);

            document.getElementById('uploadStatus').innerHTML = `
                <div style="background: ${IDEAL_COLORS.success}; color: white; padding: 15px; border-radius: 8px; margin-top: 20px;">
                    ✅ 文件上传成功！共 ${jsonData.length - 1} 条数据记录
                </div>
            `;

            // 自动跳转到工时综合分析
            setTimeout(() => {
                showSection('workhours-comprehensive');
            }, 1000);

        } catch (error) {
            console.error('解析Excel出错:', error);
            console.error('错误堆栈:', error.stack);
            document.getElementById('uploadStatus').innerHTML = `
                <div style="background: ${IDEAL_COLORS.danger}; color: white; padding: 15px; border-radius: 8px; margin-top: 20px;">
                    ❌ 文件解析失败：${error.message}<br>
                    <small>请确保文件格式正确，或查看浏览器控制台获取详细信息</small>
                </div>
            `;
        }
    };

    reader.onerror = function(error) {
        console.error('文件读取错误:', error);
        document.getElementById('uploadStatus').innerHTML = `
            <div style="background: ${IDEAL_COLORS.danger}; color: white; padding: 15px; border-radius: 8px; margin-top: 20px;">
                ❌ 文件读取失败，请重试
            </div>
        `;
    };

    reader.readAsArrayBuffer(file);
}

// 数据处理和分析
function processData(jsonData) {
    if (!jsonData || jsonData.length < 2) {
        console.error('数据为空或只有表头');
        alert('❌ Excel文件为空或格式不正确');
        return;
    }

    const headers = jsonData[0];
    const rows = jsonData.slice(1);

    console.log('Excel列数：', headers.length);
    console.log('表头：', headers);
    console.log('数据行数：', rows.length);
    if (rows.length > 0) {
        console.log('第一行数据示例：', rows[0]);
    }

    // 查找关键列索引 - 使用更灵活的匹配方式
    const columnIndices = {
        employeeId: headers.findIndex(h => h && String(h).trim().match(/^员工编号$|^工号$|^编号$/)),
        employeeName: headers.findIndex(h => h && String(h).trim().match(/^员工姓名$|^姓名$/)),
        department: headers.findIndex(h => h && String(h).trim().match(/^二级部门$|^部门名称$|^所属部门$/)),
        thirdDepartment: headers.findIndex(h => h && String(h).trim().match(/^三级部门$/)),
        costCenter: headers.findIndex(h => h && String(h).trim().match(/成本中心|成本/)),
        productionLine: headers.findIndex(h => h && String(h).trim().match(/产线/)),
        overtime: headers.findIndex(h => h && String(h).trim().match(/加班工时|加班时长|加班/)),
        scheduled: headers.findIndex(h => h && String(h).trim().match(/排班工时|标准工时|应出勤/)),
        settlement: headers.findIndex(h => h && String(h).trim().match(/结算工时|结算/)),
        saved: headers.findIndex(h => h && String(h).trim().match(/储蓄工时|存储工时|储蓄/))
    };

    console.log('找到的列索引：', columnIndices);
    console.log('二级部门列索引：', columnIndices.department);
    if (columnIndices.department !== -1) {
        console.log('二级部门列名：', headers[columnIndices.department]);
    }
    console.log('三级部门列索引：', columnIndices.thirdDepartment);
    if (columnIndices.thirdDepartment !== -1) {
        console.log('三级部门列名：', headers[columnIndices.thirdDepartment]);
    }

    // 验证必需列是否存在 - 只验证最基本的列
    const missingColumns = [];
    if (columnIndices.employeeId === -1) missingColumns.push('员工编号/工号');
    if (columnIndices.employeeName === -1) missingColumns.push('员工姓名');

    if (missingColumns.length > 0) {
        console.error('缺少必需列:', missingColumns);
        alert(`❌ Excel文件缺少必需列：${missingColumns.join('、')}\n\n请确保Excel至少包含：员工编号、员工姓名`);
        return;
    }

    // 如果没有找到加班工时列，尝试用默认值
    if (columnIndices.overtime === -1) {
        console.warn('未找到"加班工时"列，将使用0作为默认值');
    }
    if (columnIndices.costCenter === -1) {
        console.warn('未找到"成本中心"列，将使用"未分配"作为默认值');
    }

    // 解析数据
    const employees = rows
        .map((row, index) => {
            // 跳过空行
            if (!row || row.length === 0 || !row[columnIndices.employeeId]) {
                return null;
            }

            const emp = {
                employeeId: String(row[columnIndices.employeeId] || '').trim(),
                employeeName: String(row[columnIndices.employeeName] || '').trim(),
                department: row[columnIndices.department] ? String(row[columnIndices.department]).trim() : '未分配',
                thirdDepartment: row[columnIndices.thirdDepartment] ? String(row[columnIndices.thirdDepartment]).trim() : '未分配',
                costCenter: row[columnIndices.costCenter] ? String(row[columnIndices.costCenter]).trim() : '未分配',
                productionLine: row[columnIndices.productionLine] ? String(row[columnIndices.productionLine]).trim() : '',
                overtime: parseFloat(row[columnIndices.overtime]) || 0,
                scheduled: parseFloat(row[columnIndices.scheduled]) || 0,
                settlement: parseFloat(row[columnIndices.settlement]) || 0,
                saved: parseFloat(row[columnIndices.saved]) || 0
            };

            // 验证必需字段
            if (!emp.employeeId || !emp.employeeName) {
                console.warn(`第${index + 2}行数据不完整，跳过:`, row);
                return null;
            }

            return emp;
        })
        .filter(emp => emp !== null); // 过滤掉空行和无效数据

    if (employees.length === 0) {
        console.error('没有找到有效的员工数据');
        alert('❌ 没有找到有效的员工数据\n请检查Excel文件格式是否正确');
        return;
    }

    console.log('✅ 成功解析员工数：', employees.length);
    console.log('样例数据：', employees[0]);

    processedData = {
        employees: employees,
        headers: headers,
        columnIndices: columnIndices
    };

    // 默认使用全部数据
    filteredData = employees;

    // 显示数据筛选器
    showDataFilter();

    // 生成各个分析
    try {
        console.log('开始生成分析图表...');
        generateWorkhoursComprehensive();
        console.log('✓ 工时综合分析完成');

        generateProductionLineAnalysis();
        console.log('✓ 产线分析完成');

        generateRangeAnalysis();
        console.log('✓ 工时极差分析完成');

        generateTopBottomAnalysis();
        console.log('✓ 头尾部加班分析完成');

        console.log('✅ 所有分析图表生成完成');
    } catch (error) {
        console.error('生成分析图表时出错：', error);
        console.error('错误堆栈:', error.stack);
        alert(`⚠️ 生成分析图表时出错：${error.message}\n\n请查看浏览器控制台获取详细信息`);
    }
}

// 显示数据筛选器
function showDataFilter() {
    const employees = processedData.employees;

    // 获取所有唯一的二级部门
    const departments = [...new Set(employees.map(emp => emp.department))].filter(d => d && d !== '未分配').sort();

    console.log('可筛选的部门：', departments);

    // 生成部门复选框
    const checkboxContainer = document.getElementById('departmentCheckboxes');
    checkboxContainer.innerHTML = departments.map(dept => `
        <label style="display: flex; align-items: center; cursor: pointer; padding: 8px; background: #f8f9fa; border-radius: 6px; transition: all 0.3s;">
            <input type="checkbox" class="dept-checkbox" value="${dept}" checked onchange="updateSelectAllState()" style="margin-right: 8px; width: 16px; height: 16px; cursor: pointer;">
            <span style="font-size: 14px;">${dept}</span>
        </label>
    `).join('');

    // 默认全选
    document.getElementById('selectAllDepts').checked = true;

    // 显示筛选器
    document.getElementById('dataFilter').style.display = 'block';
}

// 切换全选状态
function toggleAllDepartments() {
    const selectAll = document.getElementById('selectAllDepts').checked;
    const checkboxes = document.querySelectorAll('.dept-checkbox');

    checkboxes.forEach(cb => {
        cb.checked = selectAll;
    });
}

// 更新全选状态
function updateSelectAllState() {
    const checkboxes = document.querySelectorAll('.dept-checkbox');
    const allChecked = Array.from(checkboxes).every(cb => cb.checked);

    document.getElementById('selectAllDepts').checked = allChecked;
}

// 应用筛选
function applyFilter() {
    const selectAll = document.getElementById('selectAllDepts').checked;
    const checkboxes = document.querySelectorAll('.dept-checkbox:checked');

    if (!selectAll && checkboxes.length === 0) {
        alert('⚠️ 请至少选择一个部门');
        return;
    }

    const employees = processedData.employees;

    if (selectAll) {
        // 全选：使用所有数据
        filteredData = employees;
        console.log('✅ 应用筛选：全部数据');
    } else {
        // 按部门筛选
        const selectedDepts = Array.from(checkboxes).map(cb => cb.value);
        filteredData = employees.filter(emp => selectedDepts.includes(emp.department));
        console.log('✅ 应用筛选：', selectedDepts);
        console.log('筛选后数据量：', filteredData.length);
    }

    // 重新生成所有分析
    try {
        console.log('开始重新生成分析图表...');
        generateWorkhoursComprehensive();
        generateProductionLineAnalysis();
        generateRangeAnalysis();
        generateTopBottomAnalysis();
        console.log('✅ 筛选应用成功，所有图表已更新');

        // 自动跳转到工时综合分析
        showSection('workhours-comprehensive');

        alert('✅ 筛选应用成功！');
    } catch (error) {
        console.error('重新生成图表时出错：', error);
        alert(`⚠️ 重新生成图表时出错：${error.message}`);
    }
}

// 生成工时综合分析
function generateWorkhoursComprehensive() {
    if (!processedData) return;

    const employees = filteredData || processedData.employees; // 使用筛选后的数据

    // 计算总体平均值（质量安全汇总）
    const totalAvgOvertime = employees.reduce((sum, emp) => sum + emp.overtime, 0) / employees.length;
    const totalAvgSaved = employees.reduce((sum, emp) => sum + emp.saved, 0) / employees.length;
    const totalAvgSettlement = employees.reduce((sum, emp) => sum + emp.settlement, 0) / employees.length;

    // 显示统计卡片
    const statsHtml = `
        <div class="stat-card">
            <div class="stat-label">人均加班工时</div>
            <div class="stat-value">${totalAvgOvertime.toFixed(1)}</div>
            <div class="stat-unit">小时</div>
        </div>
        <div class="stat-card">
            <div class="stat-label">人均储蓄工时</div>
            <div class="stat-value">${totalAvgSaved.toFixed(1)}</div>
            <div class="stat-unit">小时</div>
        </div>
        <div class="stat-card">
            <div class="stat-label">人均结算工时</div>
            <div class="stat-value">${totalAvgSettlement.toFixed(1)}</div>
            <div class="stat-unit">小时</div>
        </div>
    `;

    document.getElementById('workhoursComprehensiveStats').innerHTML = statsHtml;

    // 判断是否全选：如果filteredData长度等于原始数据长度，说明是全选
    const isAllSelected = filteredData.length === processedData.employees.length;

    // 根据是否全选决定按二级部门还是三级部门分组
    const deptStats = {};
    employees.forEach(emp => {
        // 如果全选，使用二级部门；否则使用三级部门
        const deptName = isAllSelected ?
            (emp.department && emp.department !== '未分配' ? emp.department : emp.department) :
            (emp.thirdDepartment && emp.thirdDepartment !== '未分配' ? emp.thirdDepartment : emp.thirdDepartment);

        if (!deptStats[deptName]) {
            deptStats[deptName] = {
                count: 0,
                totalOvertime: 0,
                totalSaved: 0,
                totalSettlement: 0
            };
        }
        const stats = deptStats[deptName];
        stats.count++;
        stats.totalOvertime += emp.overtime;
        stats.totalSaved += emp.saved;
        stats.totalSettlement += emp.settlement;
    });

    console.log('部门统计数据：', deptStats);
    console.log('部门数量：', Object.keys(deptStats).length);
    console.log('是否全选：', isAllSelected, '(全选=二级部门，筛选=三级部门)');

    // 按加班工时排序，取前5个部门（如果不足5个就取全部）
    const sortedDepts = Object.entries(deptStats)
        .map(([dept, stats]) => ({
            name: dept,
            avgOvertime: stats.totalOvertime / stats.count,
            avgSaved: stats.totalSaved / stats.count,
            avgSettlement: stats.totalSettlement / stats.count
        }))
        .sort((a, b) => b.avgOvertime - a.avgOvertime)
        .slice(0, 5);

    console.log('排序后的前5个部门：', sortedDepts);

    // 准备图表数据：5个二级部门 + 汇总
    const deptNames = sortedDepts.map(d => d.name);
    deptNames.push('汇总');

    const avgOvertimeByDept = sortedDepts.map(d => d.avgOvertime);
    avgOvertimeByDept.push(totalAvgOvertime);

    const avgSavedByDept = sortedDepts.map(d => d.avgSaved);
    avgSavedByDept.push(totalAvgSaved);

    const avgSettlementByDept = sortedDepts.map(d => d.avgSettlement);
    avgSettlementByDept.push(totalAvgSettlement);

    // 绘制综合对比图
    const ctx = document.getElementById('comprehensiveChart');
    if (currentCharts.comprehensive) {
        currentCharts.comprehensive.destroy();
    }

    currentCharts.comprehensive = new Chart(ctx, {
        type: 'bar',
        data: {
            labels: deptNames,
            datasets: [
                {
                    label: '平均加班工时',
                    data: avgOvertimeByDept,
                    backgroundColor: IDEAL_COLORS.primary,
                    borderColor: IDEAL_COLORS.primary,
                    borderWidth: 1
                },
                {
                    label: '平均储蓄工时',
                    data: avgSavedByDept,
                    backgroundColor: IDEAL_COLORS.secondary,
                    borderColor: IDEAL_COLORS.secondary,
                    borderWidth: 1
                },
                {
                    label: '平均结算工时',
                    data: avgSettlementByDept,
                    backgroundColor: IDEAL_COLORS.accent,
                    borderColor: IDEAL_COLORS.accent,
                    borderWidth: 1
                }
            ]
        },
        options: {
            responsive: true,
            maintainAspectRatio: false,
            plugins: {
                legend: {
                    display: true,
                    position: 'bottom'
                },
                datalabels: {
                    anchor: 'end',
                    align: 'top',
                    formatter: (value) => value.toFixed(1),
                    color: '#002D28',
                    font: {
                        weight: 'bold',
                        size: 11
                    }
                }
            },
            scales: {
                y: {
                    beginAtZero: true,
                    title: {
                        display: true,
                        text: '工时（小时）'
                    }
                },
                x: {
                    title: {
                        display: true,
                        text: '部门'
                    }
                }
            }
        }
    });

    // 加载保存的说明
    loadNotes();
}

// 生成产线分析
function generateProductionLineAnalysis() {
    if (!processedData) return;

    const employees = filteredData || processedData.employees; // 使用筛选后的数据

    // 判断是否使用三级部门：不是全选 且 不包含"制造质量_常州基地"
    const isAllSelected = filteredData.length === processedData.employees.length;
    const hasManufacturingQuality = employees.some(emp => emp.department === '制造质量_常州基地');
    const useThirdDept = !isAllSelected && !hasManufacturingQuality;

    console.log('产线分析 - 是否全选:', isAllSelected);
    console.log('产线分析 - 是否包含制造质量_常州基地:', hasManufacturingQuality);
    console.log('产线分析 - 使用三级部门:', useThirdDept);

    // 按成本中心或三级部门分组统计
    const groupStats = {};
    const groupLabel = useThirdDept ? '三级部门' : '成本中心';

    employees.forEach(emp => {
        const groupKey = useThirdDept ? emp.thirdDepartment : emp.costCenter;
        if (!groupKey) return;

        if (!groupStats[groupKey]) {
            groupStats[groupKey] = {
                count: 0,
                totalOvertime: 0,
                totalSaved: 0,
                totalSettlement: 0,
                totalScheduled: 0
            };
        }

        const stats = groupStats[groupKey];
        stats.count++;
        stats.totalOvertime += emp.overtime;
        stats.totalSaved += emp.saved;
        stats.totalSettlement += emp.settlement;
        stats.totalScheduled += emp.scheduled;
    });

    // 生成产线分析表格
    let tableHtml = `
        <thead>
            <tr>
                <th>${groupLabel}</th>
                <th>人数</th>
                <th>人均加班工时</th>
                <th>人均储蓄工时</th>
                <th>人均结算工时</th>
            </tr>
        </thead>
        <tbody>
    `;

    Object.entries(groupStats).forEach(([groupKey, stats]) => {
        tableHtml += `
            <tr>
                <td><strong>${groupKey}</strong></td>
                <td>${stats.count}</td>
                <td>${(stats.totalOvertime / stats.count).toFixed(1)}</td>
                <td>${(stats.totalSaved / stats.count).toFixed(1)}</td>
                <td>${(stats.totalSettlement / stats.count).toFixed(1)}</td>
            </tr>
        `;
    });

    tableHtml += '</tbody>';
    document.getElementById('productionLineAnalysisTable').innerHTML = tableHtml;

    // 创建产线分析图表
    createCostCenterCharts(groupStats, groupLabel);
}

// 创建成本中心图表（加班、储蓄和结算）
function createCostCenterCharts(costCenterStats, groupLabel = '成本中心') {
    const costCenters = Object.keys(costCenterStats);
    const avgOvertime = costCenters.map(cc => costCenterStats[cc].totalOvertime / costCenterStats[cc].count);
    const avgSaved = costCenters.map(cc => costCenterStats[cc].totalSaved / costCenterStats[cc].count);
    const avgSettlement = costCenters.map(cc => costCenterStats[cc].totalSettlement / costCenterStats[cc].count);

    // 在产线分析section中添加三个图表
    const section = document.getElementById('section-production-line-analysis');

    // 检查是否已经添加了图表容器
    let overtimeChartContainer = document.getElementById('overtimeChartContainer');
    let savedChartContainer = document.getElementById('savedChartContainer');
    let settlementChartContainer = document.getElementById('settlementChartContainer');

    if (!overtimeChartContainer) {
        // 创建加班分析图表容器
        overtimeChartContainer = document.createElement('div');
        overtimeChartContainer.id = 'overtimeChartContainer';
        overtimeChartContainer.className = 'chart-container';
        overtimeChartContainer.style.marginTop = '30px';
        overtimeChartContainer.innerHTML = `
            <div class="chart-title">产线分析 - 加班分析</div>
            <div class="chart-wrapper">
                <canvas id="costCenterOvertimeChart"></canvas>
            </div>
            <div class="notes-container" style="position: relative; margin-top: 20px;">
                <button class="notes-delete-btn" onclick="deleteNotes('costCenterOvertime')">🗑 删除</button>
                <div contenteditable="true" id="costCenterOvertimeNotes" style="padding: 15px; background: #f8f9fa; border-radius: 8px; min-height: 100px; outline: none; border: 1px dashed #C4E0DC;">
                    <strong>📝 分析说明：</strong><br>
                    点击此处编辑，添加成本中心加班工时分析说明...
                </div>
                <button class="notes-restore-btn notes-hidden" id="costCenterOvertimeNotesRestore" onclick="restoreNotes('costCenterOvertime')">
                    ➕ 添加分析说明
                </button>
            </div>
        `;
        section.insertBefore(overtimeChartContainer, section.querySelector('#productionLineNotes'));
    }

    if (!savedChartContainer) {
        // 创建储蓄分析图表容器
        savedChartContainer = document.createElement('div');
        savedChartContainer.id = 'savedChartContainer';
        savedChartContainer.className = 'chart-container';
        savedChartContainer.style.marginTop = '30px';
        savedChartContainer.innerHTML = `
            <div class="chart-title">产线分析 - 储蓄分析</div>
            <div class="chart-wrapper">
                <canvas id="costCenterSavedChart"></canvas>
            </div>
            <div class="notes-container" style="position: relative; margin-top: 20px;">
                <button class="notes-delete-btn" onclick="deleteNotes('costCenterSaved')">🗑 删除</button>
                <div contenteditable="true" id="costCenterSavedNotes" style="padding: 15px; background: #f8f9fa; border-radius: 8px; min-height: 100px; outline: none; border: 1px dashed #C4E0DC;">
                    <strong>📝 分析说明：</strong><br>
                    点击此处编辑，添加成本中心储蓄工时分析说明...
                </div>
                <button class="notes-restore-btn notes-hidden" id="costCenterSavedNotesRestore" onclick="restoreNotes('costCenterSaved')">
                    ➕ 添加分析说明
                </button>
            </div>
        `;
        section.insertBefore(savedChartContainer, section.querySelector('#productionLineNotes'));
    }

    if (!settlementChartContainer) {
        // 创建结算分析图表容器
        settlementChartContainer = document.createElement('div');
        settlementChartContainer.id = 'settlementChartContainer';
        settlementChartContainer.className = 'chart-container';
        settlementChartContainer.style.marginTop = '30px';
        settlementChartContainer.innerHTML = `
            <div class="chart-title">产线分析 - 结算分析</div>
            <div class="chart-wrapper">
                <canvas id="costCenterSettlementChart"></canvas>
            </div>
            <div class="notes-container" style="position: relative; margin-top: 20px;">
                <button class="notes-delete-btn" onclick="deleteNotes('costCenterSettlement')">🗑 删除</button>
                <div contenteditable="true" id="costCenterSettlementNotes" style="padding: 15px; background: #f8f9fa; border-radius: 8px; min-height: 100px; outline: none; border: 1px dashed #C4E0DC;">
                    <strong>📝 分析说明：</strong><br>
                    点击此处编辑，添加成本中心结算工时分析说明...
                </div>
                <button class="notes-restore-btn notes-hidden" id="costCenterSettlementNotesRestore" onclick="restoreNotes('costCenterSettlement')">
                    ➕ 添加分析说明
                </button>
            </div>
        `;
        section.insertBefore(settlementChartContainer, section.querySelector('#productionLineNotes'));
    }

    // 绘制加班分析图表
    const overtimeCtx = document.getElementById('costCenterOvertimeChart');
    if (currentCharts.costCenterOvertime) {
        currentCharts.costCenterOvertime.destroy();
    }

    currentCharts.costCenterOvertime = new Chart(overtimeCtx, {
        type: 'bar',
        data: {
            labels: costCenters,
            datasets: [{
                label: '人均加班工时',
                data: avgOvertime,
                backgroundColor: IDEAL_COLORS.primary,
                borderColor: IDEAL_COLORS.dark,
                borderWidth: 1
            }]
        },
        options: {
            responsive: true,
            maintainAspectRatio: false,
            plugins: {
                legend: {
                    display: false
                },
                datalabels: {
                    anchor: 'end',
                    align: 'top',
                    formatter: (value) => value.toFixed(1),
                    color: '#002D28',
                    font: {
                        weight: 'bold',
                        size: 11
                    }
                }
            },
            scales: {
                y: {
                    beginAtZero: true,
                    title: {
                        display: true,
                        text: '人均加班工时（小时）'
                    }
                },
                x: {
                    title: {
                        display: true,
                        text: groupLabel
                    }
                }
            }
        }
    });

    // 绘制储蓄分析图表
    const savedCtx = document.getElementById('costCenterSavedChart');
    if (currentCharts.costCenterSaved) {
        currentCharts.costCenterSaved.destroy();
    }

    currentCharts.costCenterSaved = new Chart(savedCtx, {
        type: 'bar',
        data: {
            labels: costCenters,
            datasets: [{
                label: '人均储蓄工时',
                data: avgSaved,
                backgroundColor: IDEAL_COLORS.secondary,
                borderColor: IDEAL_COLORS.accent,
                borderWidth: 1
            }]
        },
        options: {
            responsive: true,
            maintainAspectRatio: false,
            plugins: {
                legend: {
                    display: false
                },
                datalabels: {
                    anchor: 'end',
                    align: 'top',
                    formatter: (value) => value.toFixed(1),
                    color: '#002D28',
                    font: {
                        weight: 'bold',
                        size: 11
                    }
                }
            },
            scales: {
                y: {
                    beginAtZero: true,
                    title: {
                        display: true,
                        text: '人均储蓄工时（小时）'
                    }
                },
                x: {
                    title: {
                        display: true,
                        text: groupLabel
                    }
                }
            }
        }
    });

    // 绘制结算分析图表
    const settlementCtx = document.getElementById('costCenterSettlementChart');
    if (currentCharts.costCenterSettlement) {
        currentCharts.costCenterSettlement.destroy();
    }

    currentCharts.costCenterSettlement = new Chart(settlementCtx, {
        type: 'bar',
        data: {
            labels: costCenters,
            datasets: [{
                label: '人均结算工时',
                data: avgSettlement,
                backgroundColor: IDEAL_COLORS.accent,
                borderColor: IDEAL_COLORS.secondary,
                borderWidth: 1
            }]
        },
        options: {
            responsive: true,
            maintainAspectRatio: false,
            plugins: {
                legend: {
                    display: false
                },
                datalabels: {
                    anchor: 'end',
                    align: 'top',
                    formatter: (value) => value.toFixed(1),
                    color: '#002D28',
                    font: {
                        weight: 'bold',
                        size: 11
                    }
                }
            },
            scales: {
                y: {
                    beginAtZero: true,
                    title: {
                        display: true,
                        text: '人均结算工时（小时）'
                    }
                },
                x: {
                    title: {
                        display: true,
                        text: groupLabel
                    }
                }
            }
        }
    });
}

// 生成工时极差分析
function generateRangeAnalysis() {
    if (!processedData) return;

    const employees = filteredData || processedData.employees; // 使用筛选后的数据

    // 按部门计算极差（最大值-最小值）
    const deptRanges = {};

    employees.forEach(emp => {
        if (!deptRanges[emp.department]) {
            deptRanges[emp.department] = {
                overtimes: []
            };
        }
        deptRanges[emp.department].overtimes.push(emp.overtime);
    });

    const rangeData = {};
    Object.entries(deptRanges).forEach(([dept, data]) => {
        const max = Math.max(...data.overtimes);
        const min = Math.min(...data.overtimes);
        rangeData[dept] = max - min;
    });

    // 排序取前10
    const sortedRanges = Object.entries(rangeData)
        .sort((a, b) => b[1] - a[1])
        .slice(0, 10);

    const ctx = document.getElementById('rangeAnalysisChart');
    if (currentCharts.rangeAnalysis) {
        currentCharts.rangeAnalysis.destroy();
    }

    currentCharts.rangeAnalysis = new Chart(ctx, {
        type: 'bar',
        data: {
            labels: sortedRanges.map(r => r[0]),
            datasets: [{
                label: '工时极差',
                data: sortedRanges.map(r => r[1]),
                backgroundColor: IDEAL_COLORS.warning,
                borderWidth: 1
            }]
        },
        options: {
            responsive: true,
            maintainAspectRatio: false,
            plugins: {
                legend: {
                    display: false
                }
            },
            scales: {
                y: {
                    beginAtZero: true
                }
            }
        }
    });
}

// 生成月度加班工时by产线
function generateOvertimeByLine() {
    if (!processedData) return;

    const employees = processedData.employees;

    // 定义产线列表
    const productionLines = [
        '基地北区一线(L6)',
        '基地北区二线L9',
        '基地南区一车间(原二区)',
        '基地南区二车间一线-36JPH车间',
        '基地南区二车间二线-60JPH车间',
        '北京基地'
    ];

    let chartsHtml = '';

    productionLines.forEach((line, index) => {
        const lineEmployees = employees.filter(emp =>
            emp.productionLine && emp.productionLine.includes(line.split('(')[0].trim())
        );

        if (lineEmployees.length > 0) {
            const avgOvertime = lineEmployees.reduce((sum, emp) => sum + emp.overtime, 0) / lineEmployees.length;

            chartsHtml += `
                <div class="chart-container">
                    <div class="chart-title">${line} (${lineEmployees.length}人)</div>
                    <div class="stats-grid">
                        <div class="stat-card">
                            <div class="stat-label">人均加班工时</div>
                            <div class="stat-value">${avgOvertime.toFixed(1)}</div>
                            <div class="stat-unit">小时</div>
                        </div>
                    </div>
                    <div class="chart-wrapper" style="height: 250px;">
                        <canvas id="lineOvertime${index}"></canvas>
                    </div>
                </div>
            `;
        }
    });

    document.getElementById('productionLineCharts').innerHTML = chartsHtml;

    // 为每条产线生成图表
    productionLines.forEach((line, index) => {
        const lineEmployees = employees.filter(emp =>
            emp.productionLine && emp.productionLine.includes(line.split('(')[0].trim())
        );

        if (lineEmployees.length > 0) {
            const canvas = document.getElementById(`lineOvertime${index}`);
            if (canvas) {
                // 按加班工时排序
                const sortedEmployees = lineEmployees
                    .sort((a, b) => b.overtime - a.overtime)
                    .slice(0, 20);

                new Chart(canvas, {
                    type: 'bar',
                    data: {
                        labels: sortedEmployees.map(emp => emp.employeeName || emp.employeeId),
                        datasets: [{
                            label: '加班工时',
                            data: sortedEmployees.map(emp => emp.overtime),
                            backgroundColor: IDEAL_COLORS.primary
                        }]
                    },
                    options: {
                        responsive: true,
                        maintainAspectRatio: false,
                        plugins: {
                            legend: {
                                display: false
                            }
                        },
                        scales: {
                            y: {
                                beginAtZero: true
                            }
                        }
                    }
                });
            }
        }
    });

    // 生成各产线详细图表
    generateLineDetailCharts();
}

// 生成各产线详细图表
function generateLineDetailCharts() {
    if (!processedData) return;

    const employees = processedData.employees;

    const lineConfigs = [
        { id: 'lineL6Chart', keyword: '北区一线', section: 'line-l6' },
        { id: 'lineL9Chart', keyword: '北区二线', section: 'line-l9' },
        { id: 'lineSouth1Chart', keyword: '南区一车间', section: 'line-south-1' },
        { id: 'lineSouth21Chart', keyword: '36JPH', section: 'line-south-2-1' },
        { id: 'lineSouth22Chart', keyword: '60JPH', section: 'line-south-2-2' },
        { id: 'lineBeijingChart', keyword: '北京基地', section: 'line-beijing' }
    ];

    lineConfigs.forEach(config => {
        const lineEmployees = employees.filter(emp =>
            emp.productionLine && emp.productionLine.includes(config.keyword)
        );

        if (lineEmployees.length > 0) {
            const ctx = document.getElementById(config.id);
            if (ctx && currentCharts[config.id]) {
                currentCharts[config.id].destroy();
            }

            // 创建趋势图（这里使用部门分组模拟月度趋势）
            const deptAvgMap = {};
            lineEmployees.forEach(emp => {
                if (!deptAvgMap[emp.department]) {
                    deptAvgMap[emp.department] = { total: 0, count: 0 };
                }
                deptAvgMap[emp.department].total += emp.overtime;
                deptAvgMap[emp.department].count++;
            });

            const labels = Object.keys(deptAvgMap);
            const data = labels.map(dept =>
                deptAvgMap[dept].total / deptAvgMap[dept].count
            );

            if (ctx) {
                currentCharts[config.id] = new Chart(ctx, {
                    type: 'line',
                    data: {
                        labels: labels,
                        datasets: [{
                            label: '人均加班工时',
                            data: data,
                            borderColor: IDEAL_COLORS.primary,
                            backgroundColor: IDEAL_COLORS.primaryLighter,
                            tension: 0.4,
                            fill: true
                        }]
                    },
                    options: {
                        responsive: true,
                        maintainAspectRatio: false,
                        plugins: {
                            legend: {
                                display: true
                            }
                        },
                        scales: {
                            y: {
                                beginAtZero: true
                            }
                        }
                    }
                });
            }
        }
    });
}

// 生成头尾部加班识别
function generateTopBottomAnalysis() {
    if (!processedData) return;

    const employees = filteredData || processedData.employees; // 使用筛选后的数据

    // 判断是否全选
    const isAllSelected = filteredData.length === processedData.employees.length;

    // 排序
    const sortedByOvertime = [...employees].sort((a, b) => b.overtime - a.overtime);

    // 更新表头
    const deptColumnName = isAllSelected ? '二级部门' : '三级部门';
    document.querySelector('#topOvertimeTable thead tr').innerHTML = `
        <th>排名</th>
        <th>员工编号</th>
        <th>员工姓名</th>
        <th>${deptColumnName}</th>
        <th>成本中心</th>
        <th>加班工时</th>
    `;
    document.querySelector('#bottomOvertimeTable thead tr').innerHTML = `
        <th>排名</th>
        <th>员工编号</th>
        <th>员工姓名</th>
        <th>${deptColumnName}</th>
        <th>成本中心</th>
        <th>加班工时</th>
    `;

    // Top 20
    const top20 = sortedByOvertime.slice(0, 20);
    let topTableHtml = '';
    top20.forEach((emp, index) => {
        const deptValue = isAllSelected ? emp.department : emp.thirdDepartment;
        topTableHtml += `
            <tr>
                <td>${index + 1}</td>
                <td>${emp.employeeId}</td>
                <td>${emp.employeeName}</td>
                <td>${deptValue}</td>
                <td>${emp.costCenter || '-'}</td>
                <td><strong>${emp.overtime.toFixed(1)}</strong></td>
            </tr>
        `;
    });
    document.querySelector('#topOvertimeTable tbody').innerHTML = topTableHtml;

    // Bottom 20
    const bottom20 = sortedByOvertime.slice(-20).reverse();
    let bottomTableHtml = '';
    bottom20.forEach((emp, index) => {
        const deptValue = isAllSelected ? emp.department : emp.thirdDepartment;
        bottomTableHtml += `
            <tr>
                <td>${index + 1}</td>
                <td>${emp.employeeId}</td>
                <td>${emp.employeeName}</td>
                <td>${deptValue}</td>
                <td>${emp.costCenter || '-'}</td>
                <td><strong>${emp.overtime.toFixed(1)}</strong></td>
            </tr>
        `;
    });
    document.querySelector('#bottomOvertimeTable tbody').innerHTML = bottomTableHtml;
}

// 量纲排产情况 - 保存内容
function savePlanningContent() {
    try {
        const content = document.getElementById('planningEditor').innerHTML;
        localStorage.setItem('planningContent', content);

        // 检查是否超过 localStorage 限制
        const savedContent = localStorage.getItem('planningContent');
        if (savedContent !== content) {
            alert('⚠️ 内容太大，无法完全保存。建议压缩图片或减少图片数量。');
            return false;
        }

        alert('✅ 量纲排产情况已保存！');
        return true;
    } catch (e) {
        console.error('保存失败：', e);
        alert('❌ 保存失败：内容可能超出存储限制。建议压缩图片。');
        return false;
    }
}

// 加载量纲排产内容
function loadPlanningContent() {
    const content = localStorage.getItem('planningContent');
    if (content) {
        document.getElementById('planningEditor').innerHTML = content;
    }
}

// 处理图片上传
function handleImageUpload(event) {
    const file = event.target.files[0];
    if (!file) return;

    // 验证文件类型
    if (!file.type.startsWith('image/')) {
        alert('❌ 请选择图片文件');
        return;
    }

    // 验证文件大小（限制为5MB）
    if (file.size > 5 * 1024 * 1024) {
        alert('❌ 图片大小不能超过5MB');
        return;
    }

    const reader = new FileReader();
    reader.onload = function(e) {
        // 创建图片元素
        const img = document.createElement('img');
        img.src = e.target.result;
        img.style.maxWidth = '100%';
        img.style.height = 'auto';
        img.style.margin = '10px 0';
        img.style.borderRadius = '8px';
        img.style.boxShadow = '0 2px 8px rgba(0,0,0,0.1)';

        // 插入到编辑器中
        const editor = document.getElementById('planningEditor');
        editor.appendChild(img);

        // 添加一个换行
        editor.appendChild(document.createElement('br'));

        alert('✅ 图片已添加');

        // 自动保存内容
        setTimeout(() => {
            const content = document.getElementById('planningEditor').innerHTML;
            try {
                localStorage.setItem('planningContent', content);
                console.log('✅ 图片已自动保存');
            } catch (e) {
                console.error('自动保存失败：', e);
                alert('⚠️ 图片太大无法自动保存，请手动点击"保存内容"按钮，或压缩图片后重试。');
            }
        }, 100);
    };

    reader.readAsDataURL(file);
}

// 保存所有可编辑说明
function saveNotes() {
    const notes = {
        comprehensive: document.getElementById('comprehensiveNotes')?.innerHTML || '',
        productionLine: document.getElementById('productionLineNotes')?.innerHTML || '',
        costCenterOvertime: document.getElementById('costCenterOvertimeNotes')?.innerHTML || '',
        costCenterSaved: document.getElementById('costCenterSavedNotes')?.innerHTML || '',
        costCenterSettlement: document.getElementById('costCenterSettlementNotes')?.innerHTML || ''
    };

    // 保存备注的显示/隐藏状态
    const notesVisibility = {
        comprehensive: !document.getElementById('comprehensiveNotes')?.classList.contains('notes-hidden'),
        productionLine: !document.getElementById('productionLineNotes')?.classList.contains('notes-hidden'),
        costCenterOvertime: !document.getElementById('costCenterOvertimeNotes')?.classList.contains('notes-hidden'),
        costCenterSaved: !document.getElementById('costCenterSavedNotes')?.classList.contains('notes-hidden'),
        costCenterSettlement: !document.getElementById('costCenterSettlementNotes')?.classList.contains('notes-hidden')
    };

    localStorage.setItem('analysisNotes', JSON.stringify(notes));
    localStorage.setItem('analysisNotesVisibility', JSON.stringify(notesVisibility));
}

// 加载所有可编辑说明
function loadNotes() {
    const notes = JSON.parse(localStorage.getItem('analysisNotes') || '{}');
    const visibility = JSON.parse(localStorage.getItem('analysisNotesVisibility') || '{}');

    // 加载内容和状态
    if (notes.comprehensive && document.getElementById('comprehensiveNotes')) {
        document.getElementById('comprehensiveNotes').innerHTML = notes.comprehensive;
        if (visibility.comprehensive === false) {
            deleteNotes('comprehensive', false);
        }
    }
    if (notes.productionLine && document.getElementById('productionLineNotes')) {
        document.getElementById('productionLineNotes').innerHTML = notes.productionLine;
        if (visibility.productionLine === false) {
            deleteNotes('productionLine', false);
        }
    }
    if (notes.costCenterOvertime && document.getElementById('costCenterOvertimeNotes')) {
        document.getElementById('costCenterOvertimeNotes').innerHTML = notes.costCenterOvertime;
        if (visibility.costCenterOvertime === false) {
            deleteNotes('costCenterOvertime', false);
        }
    }
    if (notes.costCenterSaved && document.getElementById('costCenterSavedNotes')) {
        document.getElementById('costCenterSavedNotes').innerHTML = notes.costCenterSaved;
        if (visibility.costCenterSaved === false) {
            deleteNotes('costCenterSaved', false);
        }
    }
    if (notes.costCenterSettlement && document.getElementById('costCenterSettlementNotes')) {
        document.getElementById('costCenterSettlementNotes').innerHTML = notes.costCenterSettlement;
        if (visibility.costCenterSettlement === false) {
            deleteNotes('costCenterSettlement', false);
        }
    }
}

// 删除备注栏
function deleteNotes(notesId, needConfirm = true) {
    if (needConfirm && !confirm('确定要删除这个备注栏吗？')) {
        return;
    }

    const notesElement = document.getElementById(`${notesId}Notes`);
    const deleteBtn = notesElement?.parentElement.querySelector('.notes-delete-btn');
    const restoreBtn = document.getElementById(`${notesId}NotesRestore`);

    if (notesElement) {
        notesElement.classList.add('notes-hidden');
    }
    if (deleteBtn) {
        deleteBtn.classList.add('notes-hidden');
    }
    if (restoreBtn) {
        restoreBtn.classList.remove('notes-hidden');
    }

    saveNotes();
}

// 恢复备注栏
function restoreNotes(notesId) {
    const notesElement = document.getElementById(`${notesId}Notes`);
    const deleteBtn = notesElement?.parentElement.querySelector('.notes-delete-btn');
    const restoreBtn = document.getElementById(`${notesId}NotesRestore`);

    if (notesElement) {
        notesElement.classList.remove('notes-hidden');
    }
    if (deleteBtn) {
        deleteBtn.classList.remove('notes-hidden');
    }
    if (restoreBtn) {
        restoreBtn.classList.add('notes-hidden');
    }

    saveNotes();
}

// 版本管理功能

// 保存版本
function saveVersion() {
    if (!processedData) {
        alert('请先上传数据文件');
        return;
    }

    const versionName = prompt('请输入版本名称：');
    if (!versionName) return;

    // 保存所有说明
    saveNotes();

    const version = {
        name: versionName,
        date: new Date().toLocaleString('zh-CN'),
        data: processedData,
        planningContent: document.getElementById('planningEditor')?.innerHTML || '',
        notes: JSON.parse(localStorage.getItem('analysisNotes') || '{}')
    };

    // 保存到 localStorage
    const versions = JSON.parse(localStorage.getItem('qualitySafetyVersions') || '[]');
    versions.unshift(version);

    // 最多保存50个版本
    if (versions.length > 50) {
        versions.pop();
    }

    localStorage.setItem('qualitySafetyVersions', JSON.stringify(versions));

    updateVersionSelect();
    alert('版本保存成功！');
}

// 更新版本下拉选择框
function updateVersionSelect() {
    const versions = JSON.parse(localStorage.getItem('qualitySafetyVersions') || '[]');
    const versionSelect = document.getElementById('versionSelect');

    // 保留第一个选项
    versionSelect.innerHTML = '<option value="">-- 当前数据（未保存）--</option>';

    versions.forEach((version, index) => {
        const option = document.createElement('option');
        option.value = index;
        option.textContent = `${version.name} (${version.date})`;
        versionSelect.appendChild(option);
    });
}

// 选择版本
function selectVersion(index) {
    if (index === '') {
        selectedVersionIndex = null;
    } else {
        selectedVersionIndex = parseInt(index);
    }
}

// 加载选中的版本
function loadSelectedVersion() {
    if (selectedVersionIndex === null) {
        alert('请先选择一个版本');
        return;
    }

    const versions = JSON.parse(localStorage.getItem('qualitySafetyVersions') || '[]');
    if (versions[selectedVersionIndex]) {
        const version = versions[selectedVersionIndex];

        // 加载数据
        processedData = version.data;

        // 重新生成所有分析
        generateWorkhoursComprehensive();
        generateProductionLineAnalysis();
        generateRangeAnalysis();
        generateOvertimeByLine();
        generateTopBottomAnalysis();

        // 加载量纲排产内容
        if (version.planningContent && document.getElementById('planningEditor')) {
            document.getElementById('planningEditor').innerHTML = version.planningContent;
        }

        // 加载说明
        if (version.notes) {
            localStorage.setItem('analysisNotes', JSON.stringify(version.notes));
            loadNotes();
        }

        alert(`已加载版本：${version.name}`);
        showSection('workhours-comprehensive');
    }
}

// 删除选中的版本
function deleteSelectedVersion() {
    if (selectedVersionIndex === null) {
        alert('请先选择一个版本');
        return;
    }

    if (!confirm('确定要删除这个版本吗？')) {
        return;
    }

    const versions = JSON.parse(localStorage.getItem('qualitySafetyVersions') || '[]');
    versions.splice(selectedVersionIndex, 1);
    localStorage.setItem('qualitySafetyVersions', JSON.stringify(versions));

    selectedVersionIndex = null;
    updateVersionSelect();
    alert('版本已删除');
}

// 导出所有版本
function exportAllVersions() {
    const versions = JSON.parse(localStorage.getItem('qualitySafetyVersions') || '[]');

    if (versions.length === 0) {
        alert('没有可导出的版本');
        return;
    }

    const dataStr = JSON.stringify(versions, null, 2);
    const blob = new Blob([dataStr], { type: 'application/json' });
    const url = URL.createObjectURL(blob);

    const a = document.createElement('a');
    a.href = url;
    a.download = `质量安全工时分析_所有版本_${new Date().toISOString().slice(0, 10)}.json`;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    URL.revokeObjectURL(url);

    alert('版本导出成功！');
}

// 导入版本
function importVersions() {
    const input = document.createElement('input');
    input.type = 'file';
    input.accept = '.json';

    input.onchange = function(e) {
        const file = e.target.files[0];
        if (!file) return;

        const reader = new FileReader();
        reader.onload = function(event) {
            try {
                const importedVersions = JSON.parse(event.target.result);

                if (!Array.isArray(importedVersions)) {
                    alert('文件格式不正确');
                    return;
                }

                const existingVersions = JSON.parse(localStorage.getItem('qualitySafetyVersions') || '[]');
                const mergedVersions = [...importedVersions, ...existingVersions];

                // 限制最多50个版本
                const finalVersions = mergedVersions.slice(0, 50);

                localStorage.setItem('qualitySafetyVersions', JSON.stringify(finalVersions));
                updateVersionSelect();

                alert(`成功导入 ${importedVersions.length} 个版本！`);
            } catch (error) {
                alert('文件解析失败：' + error.message);
            }
        };
        reader.readAsText(file);
    };

    input.click();
}

// 下载模板
function downloadTemplate() {
    // 创建下载链接
    const a = document.createElement('a');
    a.href = '质量安全工时-导入模板.xlsx';
    a.download = '质量安全工时-导入模板.xlsx';
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
}

// 初始化
document.addEventListener('DOMContentLoaded', function() {
    // 检查XLSX库是否加载
    if (typeof XLSX === 'undefined') {
        alert('⚠️ Excel处理库未能加载，请检查网络连接或使用本地服务器打开此页面。\n\n建议：\n1. 使用本地服务器（如 python -m http.server）\n2. 或检查浏览器控制台错误信息');
        console.error('XLSX library not loaded');
        return;
    }

    console.log('✅ XLSX library loaded successfully');
    console.log('✅ Chart.js loaded:', typeof Chart !== 'undefined');

    updateVersionSelect();
    loadPlanningContent();
    showSection('upload');

    // 自动保存说明（每30秒）
    setInterval(() => {
        if (processedData) {
            saveNotes();
        }
    }, 30000);
});
