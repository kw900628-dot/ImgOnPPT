document.addEventListener('DOMContentLoaded', () => {
    // [1] DOM 요소 가져오기 및 Null 체크 (Defensive Coding)
    const els = {
        uploadArea: document.getElementById('uploadArea'),
        fileInput: document.getElementById('fileInput'),
        imageBadge: document.getElementById('imageBadge'),
        previewSection: document.getElementById('previewSection'),
        previewGrid: document.getElementById('previewGrid'),
        downloadSection: document.getElementById('downloadSection'),
        downloadBtn: document.getElementById('downloadBtn'),
        slideCount: document.getElementById('slideCount'),
        loadingContainer: document.getElementById('loadingContainer'),
        clearBtn: document.getElementById('clearBtn')
    };

    // 필수 요소가 없으면 실행 중단
    for (const key in els) {
        if (!els[key]) {
            console.error(`Critical Error: DOM element '${key}' not found.`);
            return;
        }
    }

    // 상태 관리
    let state = {
        imageFiles: []
    };

    // [2] 이벤트 리스너 등록
    
    // 업로드 영역 클릭
    els.uploadArea.addEventListener('click', () => els.fileInput.click());

    // 파일 선택
    els.fileInput.addEventListener('change', (e) => {
        if(e.target.files) handleFiles(e.target.files);
    });

    // 드래그 앤 드롭
    els.uploadArea.addEventListener('dragover', (e) => {
        e.preventDefault();
        els.uploadArea.classList.add('dragover');
    });

    els.uploadArea.addEventListener('dragleave', (e) => {
        e.preventDefault();
        els.uploadArea.classList.remove('dragover');
    });

    els.uploadArea.addEventListener('drop', (e) => {
        e.preventDefault();
        els.uploadArea.classList.remove('dragover');
        if (e.dataTransfer && e.dataTransfer.files) {
            handleFiles(e.dataTransfer.files);
        }
    });

    // 전체 삭제 버튼
    els.clearBtn.addEventListener('click', clearAllImages);

    // 다운로드 버튼
    els.downloadBtn.addEventListener('click', generatePPT);


    // [3] 기능 구현

    function handleFiles(files) {
        const newFiles = Array.from(files).filter(file => 
            file.type.startsWith('image/')
        );

        if (newFiles.length === 0) {
            alert('이미지 파일만 선택해주세요.');
            return;
        }

        state.imageFiles = [...state.imageFiles, ...newFiles];
        updateUI();
    }

    async function updateUI() {
        // 뱃지 업데이트
        els.imageBadge.textContent = state.imageFiles.length;
        if (state.imageFiles.length > 0) els.imageBadge.classList.add('show');
        else els.imageBadge.classList.remove('show');

        // 미리보기 렌더링
        els.previewGrid.innerHTML = '';
        
        // DocumentFragment를 사용하여 리플로우 최소화 (Performance)
        const fragment = document.createDocumentFragment();

        // 비동기 처리를 위해 for loop 사용
        for (let i = 0; i < state.imageFiles.length; i++) {
            try {
                const file = state.imageFiles[i];
                const dataUrl = await readFileAsDataURL(file);
                
                const div = document.createElement('div');
                div.className = 'preview-item slide-up-item'; // 애니메이션 클래스 추가
                // 애니메이션 딜레이를 주어 순차적으로 올라오게 함
                div.style.animationDelay = `${i * 0.05}s`; 

                div.innerHTML = `
                    <div class="index">${i + 1}</div>
                    <img src="${dataUrl}" alt="슬라이드 ${i + 1}">
                `;
                fragment.appendChild(div);
            } catch (err) {
                console.error("이미지 로드 실패:", err);
            }
        }
        els.previewGrid.appendChild(fragment);

        // 섹션 표시 여부
        if (state.imageFiles.length > 0) {
            els.previewSection.classList.add('show');
            els.downloadSection.classList.add('show');
            els.slideCount.textContent = state.imageFiles.length;
        }
    }

    function readFileAsDataURL(file) {
        return new Promise((resolve, reject) => {
            if (!file) reject("File is null");
            const reader = new FileReader();
            reader.onload = (e) => resolve(e.target.result);
            reader.onerror = (e) => reject(e);
            reader.readAsDataURL(file);
        });
    }

    function clearAllImages() {
        if (confirm('모든 이미지를 삭제하고 초기화하시겠습니까?')) {
            state.imageFiles = [];
            els.fileInput.value = ''; // 같은 파일 재선택 가능하게 초기화
            els.previewGrid.innerHTML = '';
            els.previewSection.classList.remove('show');
            els.downloadSection.classList.remove('show');
            els.imageBadge.classList.remove('show');
        }
    }

    // [4] PPT 생성 로직 (PptxGenJS 의존성)
    async function generatePPT() {
        if (state.imageFiles.length === 0) {
            alert('변환할 이미지가 없습니다.');
            return;
        }

        // UI 상태 잠금
        els.downloadBtn.disabled = true;
        els.loadingContainer.classList.add('show');

        try {
            // 라이브러리 존재 확인
            if (typeof PptxGenJS === 'undefined') {
                throw new Error("PptxGenJS 라이브러리가 로드되지 않았습니다.");
            }

            const pptx = new PptxGenJS();
            pptx.layout = 'LAYOUT_16x9';

            for (let i = 0; i < state.imageFiles.length; i++) {
                const file = state.imageFiles[i];
                const dataUrl = await readFileAsDataURL(file);

                const slide = pptx.addSlide();
                
                // 배경색을 아주 연한 틸로 설정 (선택사항)
                slide.background = { color: "F0FDFC" };

                // 이미지 중앙 정렬 배치
                slide.addImage({
                    data: dataUrl,
                    x: '10%', y: '10%', w: '80%', h: '80%',
                    sizing: { type: 'contain', w: '80%', h: '80%' }
                });
            }

            // 파일명 생성
            const date = new Date();
            const dateStr = date.toISOString().slice(0,10).replace(/-/g,"");
            const fileName = `NHHSA_Presentation_${dateStr}.pptx`;

            await pptx.writeFile({ fileName: fileName });

        } catch (error) {
            console.error('PPT 생성 중 오류 발생:', error);
            alert(`오류가 발생했습니다: ${error.message}`);
        } finally {
            // UI 상태 복원
            els.downloadBtn.disabled = false;
            els.loadingContainer.classList.remove('show');
        }
    }
});