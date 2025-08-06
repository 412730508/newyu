class HistoryManager {
    constructor() {
        this.history = this.loadHistory();
        this.init();
    }

    init() {
        this.historyList = document.getElementById('historyList');
        this.totalDraws = document.getElementById('totalDraws');
        this.totalStudents = document.getElementById('totalStudents');
        
        this.updateDisplay();
        this.updateStats();
    }

    loadHistory() {
        try {
            const saved = localStorage.getItem('drawHistory');
            return saved ? JSON.parse(saved) : [];
        } catch (error) {
            console.error('載入歷史紀錄失敗:', error);
            return [];
        }
    }

    saveHistory() {
        try {
            localStorage.setItem('drawHistory', JSON.stringify(this.history));
        } catch (error) {
            console.error('儲存歷史紀錄失敗:', error);
        }
    }

    updateDisplay() {
        if (this.history.length === 0) {
            this.historyList.innerHTML = `
                <div class="empty-state">
                    <i>📋</i>
                    <h3>尚無抽籤紀錄</h3>
                    <p>開始使用抽籤系統後，紀錄會顯示在這裡</p>
                </div>
            `;
            return;
        }

        this.historyList.innerHTML = this.history.map(record => `
            <div class="history-item">
                <div class="history-time">${record.time}</div>
                <div class="history-result">${record.result}</div>
            </div>
        `).join('');
    }

    updateStats() {
        this.totalDraws.textContent = this.history.length;
        
        const totalStudents = this.history.reduce((sum, record) => {
            const matches = record.result.match(/、/g);
            return sum + (matches ? matches.length + 1 : 1);
        }, 0);
        
        this.totalStudents.textContent = totalStudents;
    }

    clear() {
        this.history = [];
        this.saveHistory();
        this.updateDisplay();
        this.updateStats();
    }

    export() {
        if (this.history.length === 0) {
            alert('沒有紀錄可以匯出');
            return;
        }

        const csvContent = [
            '時間,抽籤結果',
            ...this.history.map(record => `"${record.time}","${record.result}"`)
        ].join('\n');

        const blob = new Blob(['\ufeff' + csvContent], { type: 'text/csv;charset=utf-8;' });
        const link = document.createElement('a');
        const url = URL.createObjectURL(blob);
        
        link.setAttribute('href', url);
        link.setAttribute('download', `抽籤紀錄_${new Date().toISOString().split('T')[0]}.csv`);
        link.style.visibility = 'hidden';
        
        document.body.appendChild(link);
        link.click();
        document.body.removeChild(link);
    }
}

// 全域函數
function clearHistory() {
    if (confirm('確定要清空所有抽籤紀錄嗎？此操作無法復原。')) {
        historyManager.clear();
    }
}

function exportHistory() {
    historyManager.export();
}

// 初始化
let historyManager;
document.addEventListener('DOMContentLoaded', () => {
    historyManager = new HistoryManager();
});

// 監聽來自主頁面的訊息
window.addEventListener('message', (event) => {
    if (event.data.type === 'updateHistory') {
        historyManager.history = event.data.history;
        historyManager.saveHistory();
        historyManager.updateDisplay();
        historyManager.updateStats();
    }
});
