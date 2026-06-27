// State management to track read guides
const readCards = new Set();

/**
 * Toggles the read state of a guide card.
 * @param {number} id - The ID of the guide card (1-6)
 */
function toggleRead(id) {
    const card = document.querySelector(`.guide-card[data-id="${id}"]`);
    if (!card) return;

    // Toggle CSS class
    const isRead = card.classList.toggle('is-read');

    // Update read state set and card indicators
    const statusTxt = card.querySelector('.status-txt');
    if (isRead) {
        readCards.add(id);
        if (statusTxt) {
            statusTxt.textContent = '확인 완료';
        }
        
        // Add a micro-interaction animation pop
        card.style.transform = 'scale(0.98)';
        setTimeout(() => {
            card.style.transform = '';
        }, 150);
    } else {
        readCards.delete(id);
        if (statusTxt) {
            statusTxt.textContent = '미확인';
        }
    }

    // Recalculate progress
    updateProgress();
}

/**
 * Updates the visual progress bar, progress text, and agree button state.
 */
function updateProgress() {
    const count = readCards.size;
    const progressText = document.getElementById('progress-text');
    const progressBar = document.getElementById('progress-bar');
    const agreeBtn = document.getElementById('gate-agree-btn');
    const consentWarning = document.getElementById('consent-warning');

    // Update numeric indicator (e.g. "2 / 6")
    if (progressText) {
        progressText.textContent = `${count} / 6`;
    }

    // Update progress bar width
    if (progressBar) {
        const percent = (count / 6) * 100;
        progressBar.style.width = `${percent}%`;
    }

    // Update consent button and warnings
    if (count === 6) {
        agreeBtn.removeAttribute('disabled');
        if (consentWarning) {
            consentWarning.textContent = '윤리 핵심가이드를 모두 읽으셨습니다. 서약 버튼을 눌러 입장해 주세요.';
            consentWarning.classList.add('success');
        }
    } else {
        agreeBtn.setAttribute('disabled', 'true');
        if (consentWarning) {
            consentWarning.textContent = `모든 가이드 카드를 클릭하여 내용을 확인하셔야 동의 버튼이 활성화됩니다. (남은 가이드: ${6 - count}개)`;
            consentWarning.classList.remove('success');
        }
    }
}

/**
 * Transition from Gate screen to Main Activity screen
 */
function enterMainActivity() {
    const gateScreen = document.getElementById('gate-screen');
    const activityScreen = document.getElementById('activity-screen');

    if (readCards.size < 6) return;

    // Apply fade-out animations
    gateScreen.style.transform = 'translateY(-20px)';
    gateScreen.style.opacity = '0';

    setTimeout(() => {
        gateScreen.classList.remove('active');
        activityScreen.classList.add('active');
        
        // Reset inline styling overrides for the next time
        gateScreen.style.transform = '';
        gateScreen.style.opacity = '';

        // Auto scroll to top of page
        window.scrollTo({ top: 0, behavior: 'smooth' });
    }, 400);
}

/**
 * Resets the gate state and transitions back from Main Activity to Gate
 */
function resetGate() {
    const gateScreen = document.getElementById('gate-screen');
    const activityScreen = document.getElementById('activity-screen');

    // Apply fade-out transition to activity screen
    activityScreen.style.transform = 'translateY(20px)';
    activityScreen.style.opacity = '0';

    setTimeout(() => {
        activityScreen.classList.remove('active');
        gateScreen.classList.add('active');

        // Reset inline styling overrides
        activityScreen.style.transform = '';
        activityScreen.style.opacity = '';

        // Reset state variables and clear DOM classes
        readCards.clear();
        const cards = document.querySelectorAll('.guide-card');
        cards.forEach(card => {
            card.classList.remove('is-read');
            const statusTxt = card.querySelector('.status-txt');
            if (statusTxt) {
                statusTxt.textContent = '미확인';
            }
        });

        // Reset progress indicator
        updateProgress();

        // Auto scroll to top
        window.scrollTo({ top: 0, behavior: 'smooth' });
    }, 400);
}

/**
 * Opens a modal popup
 * @param {string} targetId - ID of the modal overlay element
 */
function openModal(targetId) {
    const modal = document.getElementById(targetId);
    if (!modal) return;
    modal.classList.add('is-active');
    document.body.style.overflow = 'hidden'; // Prevent main page scrolling
}

/**
 * Closes a modal popup
 * @param {string} targetId - ID of the modal overlay element
 */
function closeModal(targetId) {
    const modal = document.getElementById(targetId);
    if (!modal) return;
    modal.classList.remove('is-active');
    document.body.style.overflow = ''; // Restore main page scrolling
}

/**
 * Closes modal if user clicks outside the modal box (on overlay)
 * @param {MouseEvent} event - Click event
 * @param {string} targetId - ID of the modal overlay element
 */
function handleOutsideClick(event, targetId) {
    if (event.target === event.currentTarget) {
        closeModal(targetId);
    }
}

// Close active modal on ESC keypress
document.addEventListener('keydown', (event) => {
    if (event.key === 'Escape') {
        const activeModal = document.querySelector('.modal-overlay.is-active');
        if (activeModal) {
            closeModal(activeModal.id);
        }
    }
});

