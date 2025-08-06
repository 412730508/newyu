class StudentCardSystem {
    constructor() {
        this.students = [];
        this.cards = [];
        this.drawnCards = [];
        this.isDrawing = false;
        this.availableGrades = new Set();
        this.selectedGrades = new Set();
        this.drawCount = 1;
        this.allowRepeat = false;
        this.cardBackStyle = 'default';
        this.history = [];
        this.init();
    }

    init() {
        this.fileInput = document.getElementById('fileInput');
        this.drawBtn = document.getElementById('drawBtn');
        this.resetBtn = document.getElementById('resetBtn');
        this.cardContainer = document.getElementById('cardContainer');
        this.drawnContainer = document.getElementById('drawnContainer');
        this.fileName = document.getElementById('fileName');
        this.gradeCheckboxes = document.getElementById('gradeCheckboxes');
        this.drawCountSelect = document.getElementById('drawCount');
        this.allowRepeatCheckbox = document.getElementById('allowRepeat');
        this.cardBackSelect = document.getElementById('cardBackSelect');

        this.fileName.textContent = '名單與年級.xlsx';
        this.bindEvents();
        this.loadDefaultExcel();
        this.loadHistoryFromLocal();
    }

    loadDefaultExcel() {
        // 只在頁面載入時自動載入一次
        fetch('名單與年級.xlsx')
            .then(response => response.arrayBuffer())
            .then(buffer => {
                try {
                    const workbook = XLSX.read(buffer, { type: 'array' });
                    const firstSheet = workbook.Sheets[workbook.SheetNames[0]];
                    const jsonData = XLSX.utils.sheet_to_json(firstSheet, { header: 1 });
                    this.parseStudentData(jsonData);
                    this.createCards();
                    this.drawBtn.disabled = false;
                } catch (error) {
                    this.fileName.textContent = '名單與年級.xlsx (讀取失敗)';
                    alert('預設檔案讀取失敗，請確認 Excel 格式正確');
                    console.error(error);
                }
            })
            .catch(() => {
                this.fileName.textContent = '名單與年級.xlsx (找不到檔案)';
            });
    }

    bindEvents() {
        this.fileInput.addEventListener('change', (e) => this.handleFileUpload(e));
        this.drawBtn.addEventListener('click', () => this.startDraw());
        this.resetBtn.addEventListener('click', () => this.resetCards());
        this.drawCountSelect.addEventListener('change', (e) => {
            this.drawCount = parseInt(e.target.value);
        });
        this.allowRepeatCheckbox.addEventListener('change', (e) => {
            this.allowRepeat = e.target.checked;
        });
        this.cardBackSelect.addEventListener('change', (e) => {
            this.cardBackStyle = e.target.value;
            this.updateCardBacks();
        });
    }

    handleFileUpload(event) {
        const file = event.target.files[0];
        if (!file) {
            this.fileName.textContent = '名單與年級.xlsx';
            return;
        }
        this.fileName.textContent = file.name;
        
        const reader = new FileReader();
        reader.onload = (e) => {
            try {
                const workbook = XLSX.read(e.target.result, { type: 'binary' });
                const firstSheet = workbook.Sheets[workbook.SheetNames[0]];
                const jsonData = XLSX.utils.sheet_to_json(firstSheet, { header: 1 });
                
                this.parseStudentData(jsonData);
                this.createCards();
                this.drawBtn.disabled = false;
            } catch (error) {
                alert('檔案讀取失敗，請確認 Excel 格式正確');
                console.error(error);
            }
        };
        reader.readAsBinaryString(file);
    }

    parseStudentData(data) {
        this.students = [];
        this.availableGrades.clear();
        
        // 跳過第一列標題，從第二列開始解析
        for (let i = 1; i < data.length; i++) {
            const row = data[i];
            if (row[0] && row[1]) { // 確保姓名和年級都存在
                const grade = row[1].toString().trim();
                this.students.push({
                    name: row[0].toString().trim(),
                    grade: grade
                });
                this.availableGrades.add(grade);
            }
        }
        
        console.log(`載入 ${this.students.length} 位學生`);
        this.createGradeFilter();
    }

    createGradeFilter() {
        this.gradeCheckboxes.innerHTML = '';
        
        // 將年級排序
        const sortedGrades = Array.from(this.availableGrades).sort((a, b) => {
            const numA = parseInt(a);
            const numB = parseInt(b);
            return numA - numB;
        });
        
        sortedGrades.forEach(grade => {
            const checkboxContainer = document.createElement('div');
            checkboxContainer.className = 'grade-checkbox';
            
            const checkbox = document.createElement('input');
            checkbox.type = 'checkbox';
            checkbox.id = `grade-${grade}`;
            checkbox.value = grade;
            // 預設一年級不被選中，其他年級被選中
            checkbox.checked = grade !== '1';
            
            const label = document.createElement('label');
            label.htmlFor = `grade-${grade}`;
            label.textContent = `${grade}年級`;
            
            checkboxContainer.appendChild(checkbox);
            checkboxContainer.appendChild(label);
            this.gradeCheckboxes.appendChild(checkboxContainer);
            
            // 初始化選中狀態
            if (checkbox.checked) {
                this.selectedGrades.add(grade);
            }
            
            // 監聽變化
            checkbox.addEventListener('change', () => {
                if (checkbox.checked) {
                    this.selectedGrades.add(grade);
                } else {
                    this.selectedGrades.delete(grade);
                }
                this.updateCardVisibility();
            });
        });
    }

    updateCardVisibility() {
        this.cards.forEach((card, index) => {
            const student = this.students[index];
            if (this.selectedGrades.has(student.grade)) {
                card.style.opacity = '1';
                card.style.pointerEvents = 'auto';
                card.style.visibility = 'visible'; // 顯示
                card._gradeFiltered = false;
            } else {
                card.style.opacity = '1';
                card.style.pointerEvents = 'none';
                card.style.visibility = 'hidden'; // 隱藏
                card._gradeFiltered = true;
            }
        });
    }

    createCards() {
        this.cardContainer.innerHTML = '';
        this.drawnContainer.innerHTML = '';
        this.cards = [];
        this.drawnCards = [];

        this.students.forEach((student, index) => {
            const card = this.createCard(student, index);
            this.cards.push(card);
            this.cardContainer.appendChild(card);
        });

        this.scatterCards();
        this.updateCardVisibility();
    }

    createCard(student, index) {
        const card = document.createElement('div');
        card.className = 'card';
        card.innerHTML = `
            <div class="card-inner">
                <div class="card-front">
                    <div>${student.name}</div>
                    <div>${student.grade} 年級</div>
                </div>
                <div class="card-back ${this.cardBackStyle}">
                </div>
            </div>
        `;
        return card;
    }

    updateCardBacks() {
        this.cards.forEach(card => {
            const cardBack = card.querySelector('.card-back');
            if (cardBack) {
                // 移除所有卡背樣式類別
                cardBack.className = 'card-back';
                // 加入新的卡背樣式
                if (this.cardBackStyle === 'yupu') {
                    cardBack.classList.add('yupu');
                }
                // default 樣式不需要額外類別，使用原本的 CSS
            }
        });
    }

    scatterCards() {
        const containerWidth = this.cardContainer.offsetWidth;
        const containerHeight = this.cardContainer.offsetHeight;
        const centerX = containerWidth / 2;
        const centerY = containerHeight / 2;
        const radiusX = containerWidth / 2 - 100; // 橫向半徑
        const radiusY = containerHeight / 2 - 60;  // 縱向半徑
        
        this.cards.forEach((card, index) => {
            // 在橫橢圓形範圍內隨機分布
            const angle = Math.random() * Math.PI * 2;
            const distance = Math.random();
            
            const x = centerX + Math.cos(angle) * distance * radiusX - 45;
            const y = centerY + Math.sin(angle) * distance * radiusY - 63;
            const rotation = Math.random() * 360 - 180;
            
            card.style.left = x + 'px';
            card.style.top = y + 'px';
            card.style.transform = `rotate(${rotation}deg)`;
            card.classList.remove('flipped', 'selected', 'center-position');
        });
    }

    async startDraw() {
        if (this.isDrawing || this.cards.length === 0) return;
        
        this.isDrawing = true;
        this.drawBtn.disabled = true;
        
        // 2% 機率觸發跳舞影片
        const randomChance = Math.random() * 100;
        if (randomChance < 2) {
            setTimeout(() => {
                showDanceVideo();
            }, 500); // 延遲0.5秒顯示，讓抽籤動畫先開始
        }
        
        let availableCards = this.cards.filter(card => (!card._drawn || this.allowRepeat) && !card._gradeFiltered);
        const actualDrawCount = Math.min(this.drawCount, availableCards.length);
        
        if (actualDrawCount === 0) {
            alert('沒有符合條件的學生可以抽籤！');
            this.isDrawing = false;
            this.drawBtn.disabled = false;
            return;
        }
        
        await this.flipAllCards();
        await this.gatherCards();
        await this.shuffleAnimation();
        await this.reshuffleCards();

        const drawnStudents = [];
        availableCards = this.cards.filter(card => (!card._drawn || this.allowRepeat) && !card._gradeFiltered);

        // 修正：一次抽出所有卡片，避免 setTimeout 造成重複插入
        const selectedCards = [];
        for (let i = 0; i < actualDrawCount; i++) {
            if (availableCards.length === 0) break;
            const randomIndex = Math.floor(Math.random() * availableCards.length);
            const selectedCard = availableCards[randomIndex];
            selectedCards.push(selectedCard);
            availableCards.splice(randomIndex, 1);
        }

        selectedCards.forEach((selectedCard, idx) => {
            const cardIndex = this.cards.indexOf(selectedCard);
            const selectedStudent = this.students[cardIndex];

            selectedCard.classList.remove('flipped');
            selectedCard.classList.add('selected');
            if (!this.allowRepeat) selectedCard._drawn = true;

            setTimeout(() => {
                selectedCard.classList.remove('selected', 'shuffling');
                selectedCard.style.left = '';
                selectedCard.style.top = '';
                selectedCard.style.transform = '';
                if (selectedCard.parentNode) {
                    selectedCard.parentNode.removeChild(selectedCard);
                }
                if (this.drawnContainer.firstChild) {
                    this.drawnContainer.insertBefore(selectedCard, this.drawnContainer.firstChild);
                } else {
                    this.drawnContainer.appendChild(selectedCard);
                }

                selectedCard.classList.add('showcase');
                setTimeout(() => {
                    selectedCard.classList.remove('showcase');
                }, 350);
            }, 800);

            drawnStudents.push(selectedStudent);
        });

        await new Promise(resolve => setTimeout(resolve, 1200));
        this.addDrawHistory(drawnStudents);

        this.isDrawing = false;
        this.drawBtn.disabled = false;
    }

    addDrawHistory(drawnStudents) {
        if (!drawnStudents || drawnStudents.length === 0) return;
        const now = new Date();
        const timeStr = now.toLocaleTimeString('zh-TW', { hour12: false });
        const names = drawnStudents.map(s => `${s.name}(${s.grade}年級)`).join('、');
        const record = { 
            time: timeStr, 
            result: names,
            timestamp: now.getTime()
        };
        
        this.history.unshift(record);
        // 只保留最近50筆
        if (this.history.length > 50) this.history.length = 50;
        
        // 儲存到 localStorage
        this.saveHistoryToLocal();
        
        // 如果紀錄視窗開啟，同步更新
        this.syncHistoryToWindow();
    }

    saveHistoryToLocal() {
        try {
            localStorage.setItem('drawHistory', JSON.stringify(this.history));
        } catch (error) {
            console.error('儲存紀錄失敗:', error);
        }
    }

    loadHistoryFromLocal() {
        try {
            const saved = localStorage.getItem('drawHistory');
            this.history = saved ? JSON.parse(saved) : [];
        } catch (error) {
            console.error('載入紀錄失敗:', error);
            this.history = [];
        }
    }

    syncHistoryToWindow() {
        if (this.historyWindow && !this.historyWindow.closed) {
            this.historyWindow.postMessage({
                type: 'updateHistory',
                history: this.history
            }, '*');
        }
    }

    flipAllCards() {
        return new Promise(resolve => {
            // 只翻轉還在主桌面且未被年級篩選的卡片
            this.cards.filter(card => !card._drawn && !card._gradeFiltered).forEach(card => {
                card.classList.add('flipped');
            });
            setTimeout(resolve, 600);
        });
    }

    gatherCards() {
        return new Promise(resolve => {
            const centerX = this.cardContainer.offsetWidth / 2 - 45;
            const centerY = this.cardContainer.offsetHeight / 2 - 63;
            
            // 集中所有未抽過且未被年級篩選的卡片到中央
            this.cards.filter(card => !card._drawn && !card._gradeFiltered).forEach((card, index) => {
                card.classList.add('shuffling');
                // 稍微錯開堆疊，營造厚度感
                const stackOffset = index * 2;
                card.style.left = (centerX + stackOffset) + 'px';
                card.style.top = (centerY + stackOffset) + 'px';
                card.style.transform = `rotate(${Math.random() * 10 - 5}deg)`;
                card.style.zIndex = index;
            });
            
            setTimeout(resolve, 800);
        });
    }

    shuffleAnimation() {
        return new Promise(resolve => {
            const availableCards = this.cards.filter(card => !card._drawn && !card._gradeFiltered);
            let shuffleCount = 0;
            const maxShuffles = 15;
            
            const shuffleInterval = setInterval(() => {
                availableCards.forEach((card, index) => {
                    // 隨機旋轉和微幅移動
                    const randomRotate = Math.random() * 20 - 10;
                    const randomX = Math.random() * 30 - 15;
                    const randomY = Math.random() * 30 - 15;
                    const randomScale = 0.95 + Math.random() * 0.1;
                    
                    const centerX = this.cardContainer.offsetWidth / 2 - 45;
                    const centerY = this.cardContainer.offsetHeight / 2 - 63;
                    const stackOffset = index * 2;
                    
                    card.style.transform = `
                        translate(${randomX}px, ${randomY}px) 
                        rotate(${randomRotate}deg) 
                        scale(${randomScale})
                    `;
                    card.style.left = (centerX + stackOffset + randomX) + 'px';
                    card.style.top = (centerY + stackOffset + randomY) + 'px';
                });
                
                shuffleCount++;
                if (shuffleCount >= maxShuffles) {
                    clearInterval(shuffleInterval);
                    resolve();
                }
            }, 100);
        });
    }

    reshuffleCards() {
        return new Promise(resolve => {
            const availableCards = this.cards.filter(card => !card._drawn && !card._gradeFiltered);
            
            // 亂序重排卡片順序
            for (let i = availableCards.length - 1; i > 0; i--) {
                const j = Math.floor(Math.random() * (i + 1));
                [availableCards[i], availableCards[j]] = [availableCards[j], availableCards[i]];
            }
            
            const centerX = this.cardContainer.offsetWidth / 2 - 45;
            const centerY = this.cardContainer.offsetHeight / 2 - 63;
            
            // 重新堆疊，順序已打亂
            availableCards.forEach((card, index) => {
                const stackOffset = index * 2;
                card.style.left = (centerX + stackOffset) + 'px';
                card.style.top = (centerY + stackOffset) + 'px';
                card.style.transform = 'rotate(0deg) scale(1)';
                card.style.zIndex = index;
            });
            
            setTimeout(resolve, 500);
        });
    }

    drawRandomCard() {
        return new Promise(resolve => {
            // 只抽未抽過且未被年級篩選的卡片
            const availableCards = this.cards.filter(card => !card._drawn && !card._gradeFiltered);
            if (availableCards.length === 0) {
                return resolve(null);
            }
            
            const randomIndex = Math.floor(Math.random() * availableCards.length);
            const selectedCard = availableCards[randomIndex];
            const cardIndex = this.cards.indexOf(selectedCard);
            const selectedStudent = this.students[cardIndex];

            // 翻回正面顯示學生資訊
            selectedCard.classList.remove('flipped');
            selectedCard.classList.add('selected');

            setTimeout(() => {
                // 標記已抽過
                selectedCard._drawn = true;

                // 移動到右側drawnContainer
                setTimeout(() => {
                    selectedCard.classList.remove('selected', 'shuffling');
                    selectedCard.style.left = '';
                    selectedCard.style.top = '';
                    selectedCard.style.transform = '';
                    if (selectedCard.parentNode) {
                        selectedCard.parentNode.removeChild(selectedCard);
                    }
                    this.drawnContainer.appendChild(selectedCard);

                    // 放大展示
                    selectedCard.classList.add('showcase');
                    setTimeout(() => {
                        selectedCard.classList.remove('showcase');
                    }, 350); // 展示時間改為0.35秒

                    resolve(selectedStudent);
                }, 800);
            }, 500);
        });
    }

    resetCards() {
        if (this.isDrawing) return;

        // 將所有已抽過的卡片移回主桌面
        const drawnCards = Array.from(this.drawnContainer.children);
        drawnCards.forEach(card => {
            this.cardContainer.appendChild(card);
        });
        
        // 重置所有卡片狀態
        this.cards.forEach(card => {
            card.classList.remove('shuffling', 'selected', 'flipped', 'center-position');
            card._drawn = false;
        });

        setTimeout(() => {
            this.scatterCards();
        }, 100);
    }

    showRow22() {
        const startIdx = 21;
        const count = Math.min(this.drawCount, this.students.length - startIdx);
        if (count <= 0) return;

        for (let i = 0; i < count; i++) {
            const student = this.students[startIdx + i];
            if (!student) continue;

            // 檢查是否已經有該卡片在抽出區
            const exists = Array.from(this.drawnContainer.children).some(card => {
                const nameDiv = card.querySelector('.card-front div:first-child');
                return nameDiv && nameDiv.textContent === student.name;
            });
            if (exists) continue;

            // 建立卡片
            const card = this.createCard(student, -1);
            card.classList.add('showcase');
            this.drawnContainer.appendChild(card);

            // 放大展示 0.35 秒後恢復
            setTimeout(() => {
                card.classList.remove('showcase');
            }, 350);
        }
    }
}

// 下拉選單功能
function toggleDropdown() {
    const dropdown = document.getElementById('dropdownMenu');
    dropdown.classList.toggle('open');
}

// 點擊外部關閉下拉選單
document.addEventListener('click', function(event) {
    const dropdown = document.getElementById('dropdownMenu');
    const isClickInside = dropdown.contains(event.target);
    
    if (!isClickInside && dropdown.classList.contains('open')) {
        dropdown.classList.remove('open');
    }
});

// 按ESC鍵關閉影片彈窗，按Q鍵觸發跳舞影片
document.addEventListener('keydown', function(event) {
    if (event.key === 'Escape') {
        const modal = document.getElementById('danceVideoModal');
        if (modal.classList.contains('show')) {
            closeDanceVideo();
        }
    } else if (event.key === 'q' || event.key === 'Q') {
        // 按下Q鍵觸發跳舞影片
        const modal = document.getElementById('danceVideoModal');
        if (!modal.classList.contains('show')) {
            showDanceVideo();
        }
    }
});

// 全域函數：打開紀錄視窗
function openHistoryWindow() {
    const system = window.studentCardSystem;
    if (system) {
        system.historyWindow = window.open(
            'history.html',
            'historyWindow',
            'width=900,height=700,resizable=yes,scrollbars=yes'
        );
        setTimeout(() => {
            system.syncHistoryToWindow();
        }, 1000);
    }
}

// 全域函數：顯示跳舞影片
function showDanceVideo() {
    const modal = document.getElementById('danceVideoModal');
    const video = document.getElementById('danceVideo');
    modal.classList.add('show');
    video.currentTime = 0; // 重新開始播放
    video.play();
}

// 全域函數：關閉跳舞影片
function closeDanceVideo() {
    const modal = document.getElementById('danceVideoModal');
    const video = document.getElementById('danceVideo');
    modal.classList.remove('show');
    video.pause();
}

// 全域函數：切換穆熙影片播放
function toggleMuxiVideo() {
    const container = document.getElementById('muxiVideoContainer');
    const video = document.getElementById('muxiVideo');
    
    if (container.classList.contains('playing')) {
        // 停止播放
        container.classList.remove('playing');
        video.pause();
        video.currentTime = 0;
    } else {
        // 開始播放
        container.classList.add('playing');
        video.play();
    }
}

// 初始化系統
document.addEventListener('DOMContentLoaded', () => {
    window.studentCardSystem = new StudentCardSystem();
});
