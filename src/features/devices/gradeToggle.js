/**
 * Whether grades are shown: the List's five grade columns and the grade bars
 * on a department's machine cards. HIDDEN until somebody turns them on, and
 * one choice for both, remembered per browser, so switching grades on in one
 * place does not leave them off in the other.
 */
export const GRADES_STORAGE_KEY = 'deviceGradeColumns';

export function readShowGrades() {
  try {
    return window.localStorage.getItem(GRADES_STORAGE_KEY) === 'on';
  } catch {
    return false;
  }
}

export function writeShowGrades(on) {
  try {
    window.localStorage.setItem(GRADES_STORAGE_KEY, on ? 'on' : 'off');
  } catch {
    // Not remembered; the toggle still works for this visit.
  }
}
