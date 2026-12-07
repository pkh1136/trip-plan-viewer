// 대화상자 (네이티브 <dialog>: 포커스 트랩·Esc 닫기·포커스 복귀 내장)
import { $ } from './util.js';

/** 여행 정보 편집. 저장하면 변경 필드 객체, 취소/건너뛰기면 null */
export function editMeta(rec, { first = false } = {}) {
  const dlg = $('dlg-meta'), form = $('meta-form');
  $('meta-title-h').textContent = first ? '여행 정보를 입력해 둘까요?' : '여행 정보 편집';
  $('meta-skip').textContent = first ? '건너뛰기' : '취소';
  form.elements.title.value = rec.title || '';
  form.elements.destination.value = rec.destination || '';
  form.elements.startDate.value = rec.startDate || '';
  form.elements.endDate.value = rec.endDate || '';
  form.elements.memo.value = rec.memo || '';
  $('meta-err').textContent = '';
  return new Promise((resolve) => {
    let result = null;
    const onSubmit = (e) => {
      e.preventDefault();
      const f = form.elements;
      let s = f.startDate.value, en = f.endDate.value;
      if (s && en && en < s) { $('meta-err').textContent = '귀국일이 출발일보다 빠를 수 없어요.'; return; }
      result = { title: f.title.value.trim() || rec.title, destination: f.destination.value.trim(), startDate: s, endDate: en, memo: f.memo.value.trim() };
      dlg.close();
    };
    const onClose = () => {
      form.removeEventListener('submit', onSubmit);
      $('meta-skip').removeEventListener('click', onSkip);
      dlg.removeEventListener('close', onClose);
      resolve(result);
    };
    const onSkip = () => dlg.close();
    form.addEventListener('submit', onSubmit);
    $('meta-skip').addEventListener('click', onSkip);
    dlg.addEventListener('close', onClose);
    dlg.showModal();
    form.elements.destination.focus();
  });
}

/** 확인 대화상자 (confirm() 대체). Promise<boolean> */
export function confirmDialog({ title, message, okText = '확인', danger = false }) {
  const dlg = $('dlg-confirm');
  $('confirm-title').textContent = title; $('confirm-msg').textContent = message || '';
  const ok = $('confirm-ok'); ok.textContent = okText; ok.classList.toggle('danger', danger); ok.classList.toggle('primary', !danger);
  return new Promise((resolve) => {
    let result = false;
    const onOk = () => { result = true; dlg.close(); };
    const onClose = () => { ok.removeEventListener('click', onOk); dlg.removeEventListener('close', onClose); resolve(result); };
    ok.addEventListener('click', onOk);
    dlg.addEventListener('close', onClose);
    dlg.showModal();
    $('confirm-cancel').focus();
  });
}
