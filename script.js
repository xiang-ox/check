// 全局变量
let names = [];
let completedNames = [];
let namePositions = {};
let history = [];
let historyIndex = -1;

// DOM元素
const fileInput = document.getElementById('file-input');
const importBtn = document.getElementById('import-btn');
const resetBtn = document.getElementById('reset-btn');
const fullscreenBtn = document.getElementById('fullscreen-btn');
const nameContainer = document.getElementById('name-container');
const undoBtn = document.getElementById('undo-btn');
const redoBtn = document.getElementById('redo-btn');
const searchInput = document.getElementById('search-input');
const searchBtn = document.getElementById('search-btn');
const uncompletedCount = document.getElementById('uncompleted-count');
const completedCount = document.getElementById('completed-count');

// 初始化
function init() {
    // 从本地存储加载数据
    loadNamesFromStorage();
    // 渲染名字
    renderNames();
    // 绑定事件
    bindEvents();
}

// 绑定事件
function bindEvents() {
    // 导入按钮点击事件
    importBtn.addEventListener('click', () => {
        fileInput.click();
    });

    // 文件选择事件
    fileInput.addEventListener('change', handleFileSelect);

    // 重置按钮点击事件
    resetBtn.addEventListener('click', resetNames);

    // 全屏按钮点击事件
    fullscreenBtn.addEventListener('click', toggleFullscreen);

    // 撤销按钮点击事件
    undoBtn.addEventListener('click', undo);

    // 恢复按钮点击事件
    redoBtn.addEventListener('click', redo);
    
    // 搜索按钮点击事件
    searchBtn.addEventListener('click', searchNames);
    
    // 回车搜索
    searchInput.addEventListener('keypress', (e) => {
        if (e.key === 'Enter') {
            searchNames();
        }
    });
}

// 处理文件选择
function handleFileSelect(e) {
    const file = e.target.files[0];
    if (!file) return;

    const reader = new FileReader();
    reader.onload = function(e) {
        const data = new Uint8Array(e.target.result);
        const workbook = XLSX.read(data, { type: 'array', codepage: 936 });
        const firstSheetName = workbook.SheetNames[0];
        const worksheet = workbook.Sheets[firstSheetName];
        const jsonData = XLSX.utils.sheet_to_json(worksheet);

        // 提取姓名
        const newNames = jsonData.map(item => {
            // 尝试不同的列名
            const name = item['姓名'] || item['name'] || item['Name'] || Object.values(item)[0];
            // 确保返回字符串类型
            return typeof name === 'string' ? name : String(name);
        }).filter(name => name && name.trim() !== '');

        // 直接替换为新名单，而不是合并
    names = [...new Set(newNames)];
    completedNames = [];
    // 保存名字的顺序（位置）
    namePositions = {};
    names.forEach((name, index) => {
        namePositions[name] = index;
    });
    // 保存状态到历史记录
    saveState();
    // 保存到本地存储
    saveNamesToStorage();
    // 渲染名字
    renderNames();
    };
    reader.readAsArrayBuffer(file);
    // 重置文件输入框的值，确保可以重复选择同一个文件
    fileInput.value = '';
}

// 保存当前状态到历史记录
function saveState() {
    // 保存当前状态
    const state = {
        names: [...names],
        completedNames: [...completedNames],
        namePositions: { ...namePositions }
    };
    
    // 如果当前不是在历史记录的最后，删除后面的历史记录
    if (historyIndex < history.length - 1) {
        history = history.slice(0, historyIndex + 1);
    }
    
    // 添加新状态到历史记录
    history.push(state);
    // 限制历史记录长度
    if (history.length > 50) {
        history.shift();
    } else {
        historyIndex++;
    }
}

// 更新任务完成情况显示
function updateTaskStats() {
    uncompletedCount.textContent = `未完成: ${names.length}`;
    completedCount.textContent = `已完成: ${completedNames.length}`;
}

// 渲染名字
function renderNames() {
    nameContainer.innerHTML = '';

    if (names.length === 0) {
        const emptyMsg = document.createElement('div');
        emptyMsg.textContent = '请导入姓名';
        emptyMsg.style.color = '#666';
        emptyMsg.style.fontSize = '1.5rem';
        emptyMsg.style.marginLeft = '40%';
        emptyMsg.style.marginTop = '20%';
        nameContainer.appendChild(emptyMsg);
        return;
    }

    // 获取标题区域高度
    const headerHeight = document.querySelector('.header').offsetHeight;
    // 计算屏幕总高度
    const screenHeight = window.innerHeight;
    // 计算可用内容区域高度
    const availableHeight = screenHeight - headerHeight;
    
    // 计算容器的宽度和高度
    const containerWidth = nameContainer.clientWidth;
    // 对于特定数量的人名，调整名字区域的高度
    let containerHeight;
    if (names.length === 9 || names.length === 16) {
        containerHeight = availableHeight - 300; // 再次缩小高度
    } else if ([6, 7, 8, 10, 11, 12, 13, 14, 15, 17, 18, 19, 20, 25].includes(names.length)) {
        containerHeight = availableHeight - 250; // 缩小高度
    } else {
        containerHeight = availableHeight - 170; // 正常高度
    }
    
    // 计算最大可能的标签大小，确保100个名字也能完全显示
    let tagsPerRow, tagWidth, tagHeight, fontSize;
    
    // 对于大量名字，使用更密集的布局
    if (names.length > 50) {
        // 计算每行最多可以显示多少个标签
        tagsPerRow = Math.floor(containerWidth / 40); // 最小标签宽度40px
        tagsPerRow = Math.max(5, tagsPerRow); // 确保每行至少5个
    } else if (names.length > 20) {
        tagsPerRow = Math.ceil(Math.sqrt(names.length));
    } else if (names.length <= 5) {
        tagsPerRow = 1;
    } else {
        tagsPerRow = Math.ceil(Math.sqrt(names.length));
    }
    
    // 计算标签宽度和高度
    tagWidth = Math.floor((containerWidth - (tagsPerRow - 30) * 2) / tagsPerRow);
    tagHeight = Math.floor((containerHeight - (Math.ceil(names.length / tagsPerRow)-1) * 2) / Math.ceil(names.length / tagsPerRow));
    
    // 确保标签大小合理
    tagWidth = Math.max(25, tagWidth);
    tagHeight = Math.max(15, tagHeight);
    
    // 根据名字数量动态计算字体大小
    if (names.length > 80) {
        // 名字数量非常多时，使用最小字体
        fontSize = Math.max(10, Math.min(11, Math.floor(Math.min(tagWidth, tagHeight) * 0.55)));
    } else if (names.length > 50) {
        // 名字数量很多时，使用更小的字体
        fontSize = Math.max(12, Math.min(16, Math.floor(Math.min(tagWidth, tagHeight) * 0.6)));
    } else if (names.length > 20) {
        // 名字数量较多时，使用较小的字体
        fontSize = Math.max(14, Math.min(18, Math.floor(Math.min(tagWidth, tagHeight) * 0.65)));
    } else {
        // 名字数量较少时，使用正常字体
        fontSize = Math.max(16, Math.min(28, Math.floor(Math.min(tagWidth, tagHeight) * 0.7)));
    }
    
    // 设置容器样式
    if (names.length <= 20) {
        // 当人名小于等于20时，名字区域整体下移
        nameContainer.style.padding = '11% 2px 2px 50px'; // 增加上边距使整体下移
    } else {
        nameContainer.style.padding = '8% 2px 2px 50px'; // 正常上边距
    }
    nameContainer.style.display = 'flex';
    nameContainer.style.flexWrap = 'wrap';
    nameContainer.style.gap = '2px'; // 减小间距
    
    // 按照保存的位置顺序排序名字
    const sortedNames = [...names].sort((a, b) => {
        const posA = namePositions[a] || 0;
        const posB = namePositions[b] || 0;
        return posA - posB;
    });
    
    // 创建名字标签
    sortedNames.forEach((name) => {
        const nameTag = document.createElement('div');
        nameTag.className = 'name-tag';
        nameTag.textContent = name;
        nameTag.style.fontSize = `${fontSize}px`;
        nameTag.style.width = `${tagWidth}px`;
        nameTag.style.height = `${tagHeight}px`;
        nameTag.style.display = 'flex';
        nameTag.style.alignItems = 'center';
        nameTag.style.justifyContent = 'center';
        nameTag.style.textAlign = 'center';
        nameTag.style.wordBreak = 'break-all';
        nameTag.style.padding = '2px'; // 最小化内边距
        // 点击事件
        nameTag.addEventListener('click', () => {
            removeName(name, nameTag);
        });
        nameContainer.appendChild(nameTag);
    });
    
    // 更新任务完成情况显示
    updateTaskStats();
}

// 移除名字
function removeName(name, element) {
    // 添加移除动画
    element.classList.add('remove');
    // 动画结束后添加hidden类，保持位置
    setTimeout(() => {
        element.classList.add('hidden');
        // 从数组中移除
        names = names.filter(n => n !== name);
        // 添加到已完成数组
        completedNames.push(name);
        // 保存状态到历史记录
        saveState();
        // 保存到本地存储
        saveNamesToStorage();
        // 更新任务完成情况显示
        updateTaskStats();
    }, 500);
}

// 重置名字
function resetNames() {
    if (confirm('确定要重置所有名字吗？')) {
        names = [];
        completedNames = [];
        // 保存状态到历史记录
        saveState();
        saveNamesToStorage();
        renderNames();
        // 重置文件输入框的值，确保可以重新选择同一个文件
        fileInput.value = '';
    }
}

// 切换全屏
function toggleFullscreen() {
    if (!document.fullscreenElement) {
        document.documentElement.requestFullscreen().catch(err => {
            console.error(`Error attempting to enable full-screen mode: ${err.message}`);
        });
        fullscreenBtn.textContent = '退出全屏';
    } else {
        if (document.exitFullscreen) {
            document.exitFullscreen();
        }
        fullscreenBtn.textContent = '全屏';
    }
}

// 搜索姓名
function searchNames() {
    const searchTerm = searchInput.value.trim().toLowerCase();
    
    // 移除所有搜索结果的样式
    const nameTags = document.querySelectorAll('.name-tag');
    nameTags.forEach(tag => {
        tag.classList.remove('search-result');
    });
    
    // 如果搜索词不为空，高亮匹配的姓名
    if (searchTerm) {
        nameTags.forEach(tag => {
            const name = tag.textContent.toLowerCase();
            if (name.includes(searchTerm)) {
                tag.classList.add('search-result');
            }
        });
    }
}

// 撤销操作
function undo() {
    if (historyIndex > 0) {
        historyIndex--;
        const state = history[historyIndex];
        names = [...state.names];
        completedNames = [...state.completedNames];
        namePositions = { ...state.namePositions };
        renderNames();
        saveNamesToStorage();
    }
}

// 恢复操作
function redo() {
    if (historyIndex < history.length - 1) {
        historyIndex++;
        const state = history[historyIndex];
        names = [...state.names];
        completedNames = [...state.completedNames];
        namePositions = { ...state.namePositions };
        renderNames();
        saveNamesToStorage();
    }
}

// 保存名字到本地存储
function saveNamesToStorage() {
    localStorage.setItem('taskSystemNames', JSON.stringify(names));
    localStorage.setItem('taskSystemCompletedNames', JSON.stringify(completedNames));
    localStorage.setItem('taskSystemNamePositions', JSON.stringify(namePositions));
}

// 从本地存储加载名字
function loadNamesFromStorage() {
    const storedNames = localStorage.getItem('taskSystemNames');
    if (storedNames) {
        names = JSON.parse(storedNames);
    }
    
    const storedCompletedNames = localStorage.getItem('taskSystemCompletedNames');
    if (storedCompletedNames) {
        completedNames = JSON.parse(storedCompletedNames);
    }
    
    const storedNamePositions = localStorage.getItem('taskSystemNamePositions');
    if (storedNamePositions) {
        namePositions = JSON.parse(storedNamePositions);
    }
    
    // 保存初始状态到历史记录
    saveState();
}

// 窗口大小变化时重新渲染
window.addEventListener('resize', renderNames);

// 初始化
init();