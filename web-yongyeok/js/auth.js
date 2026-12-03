// Firebase 인증 담당 모듈
import { initializeApp, getApps, getApp } from "https://www.gstatic.com/firebasejs/10.8.0/firebase-app.js";
import {
  getAuth,
  signInWithEmailAndPassword,
  createUserWithEmailAndPassword,
  onAuthStateChanged,
  signOut,
  sendEmailVerification,
  sendPasswordResetEmail,
  EmailAuthProvider,
  reauthenticateWithCredential,
  updatePassword
} from "https://www.gstatic.com/firebasejs/10.8.0/firebase-auth.js";
import { firebaseConfig } from "./firebase-config.js";

const app = getApps().length ? getApp() : initializeApp(firebaseConfig);
export const auth = getAuth(app);

// 로그인
export async function loginUser(email, password) {
  try {
    const userCredential = await signInWithEmailAndPassword(auth, email, password);
    return { success: true, user: userCredential.user };
  } catch (error) {
    return { success: false, error: error.message };
  }
}

// 회원가입 — 계정 생성 직후 인증 메일을 자동 발송한다
export async function registerUser(email, password) {
  try {
    const userCredential = await createUserWithEmailAndPassword(auth, email, password);
    await sendEmailVerification(userCredential.user);
    return { success: true, user: userCredential.user };
  } catch (error) {
    return { success: false, error: error.message };
  }
}

// 인증 메일 재전송
export async function resendVerificationEmail(user) {
  await sendEmailVerification(user);
}

// 비밀번호 재설정 메일 발송 — Firebase Authentication 기본 템플릿 사용
// (Firebase 콘솔 > Authentication > Templates > 비밀번호 재설정 에서 문구/발신자 커스터마이즈 가능)
export async function sendResetPasswordEmail(email) {
  await sendPasswordResetEmail(auth, email);
}

// 로그인 상태 실시간 감지
export function checkAuthState(callback) {
  onAuthStateChanged(auth, (user) => {
    if (user) {
      localStorage.setItem('userEmail', user.email);
      localStorage.setItem('userUid', user.uid);
      callback(user);
    } else {
      localStorage.removeItem('userEmail');
      localStorage.removeItem('userUid');
      callback(null);
    }
  });
}

export async function logoutUser() {
  await signOut(auth);
}

// 비밀번호 변경 — Firebase는 보안상 최근 로그인 상태를 요구하므로,
// 현재 비밀번호로 먼저 재인증한 뒤 새 비밀번호로 교체한다.
export async function changePassword(currentPassword, newPassword) {
  const user = auth.currentUser;
  if (!user) throw new Error("로그인이 필요합니다.");
  const credential = EmailAuthProvider.credential(user.email, currentPassword);
  await reauthenticateWithCredential(user, credential);
  await updatePassword(user, newPassword);
}
