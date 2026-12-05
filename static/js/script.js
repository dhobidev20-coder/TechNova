/* ============================================================
   TechNova - Electronics Store
   Frontend JavaScript
   ============================================================ */

// Toast notification
function showToast(msg) {
    let toast = $('#tn-toast');
    if (!toast) {
        toast = document.createElement('div');
        toast.id = 'tn-toast';
        toast.style.cssText = 'position:fixed;bottom:24px;right:24px;background:var(--tn-primary);color:#fff;padding:12px 20px;border-radius:10px;box-shadow:var(--tn-shadow);z-index:2000;transform:translateY(100px);transition:transform .3s;';
        document.body.appendChild(toast);
    }
    toast.textContent = msg;
    toast.style.transform = 'translateY(0)';
    setTimeout(() => { toast.style.transform = 'translateY(100px)'; }, 2200);
}

const $ = (sel) => document.querySelector(sel);