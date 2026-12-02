import { create } from "zustand";
import type { LoginSession } from "../types/login";

interface AuthState {
  session: LoginSession | null;
  isAuthenticated: boolean;
  welcomeShown: boolean;
  setSession: (session: LoginSession) => void;
  dismissWelcome: () => void;
  /** House Keeping > Processing Date: the date and its financial year, for this session. */
  changeProcessingDate: (loginDate: string, financialYearEnd: string) => void;
  logout: () => void;
}

export const useAuthStore = create<AuthState>((set) => ({
  session: null,
  isAuthenticated: false,
  welcomeShown: false,
  setSession: (session) => set({ session, isAuthenticated: true, welcomeShown: false }),
  dismissWelcome: () => set({ welcomeShown: true }),
  changeProcessingDate: (loginDate, financialYearEnd) =>
    set((s) => (s.session ? { session: { ...s.session, loginDate, financialYearEnd } } : s)),
  logout: () => set({ session: null, isAuthenticated: false, welcomeShown: false }),
}));
