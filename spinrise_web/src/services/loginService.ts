import { api, ApiError } from "./api";
import type { CompanyDto, DivisionDto, FinYearDto, UserDto } from "../types/login";

export const loginService = {
  getCompanies: () => api.get<CompanyDto[]>("/Login/companies"),

  getDivisions: () => api.get<DivisionDto[]>("/Login/divisions"),

  async validateFinYear(date: string): Promise<FinYearDto | null> {
    try {
      return await api.get<FinYearDto>(`/Login/finyear?date=${date}`);
    } catch (error) {
      if (error instanceof ApiError && error.status === 400) {
        return null;
      }
      throw error;
    }
  },

  async getUser(divCode: string, userName: string): Promise<UserDto | null> {
    try {
      return await api.post<UserDto>("/Login/username", { divCode, userName });
    } catch (error) {
      if (error instanceof ApiError && (error.status === 404 || error.status === 400)) {
        return null;
      }
      throw error;
    }
  },

  async validatePassword(
    divCode: string,
    userId: string,
    aLevel: string,
    password: string,
  ): Promise<boolean> {
    try {
      await api.post<{ isValid: boolean }>("/Login/password", {
        divCode,
        userId,
        aLevel,
        password,
      });
      return true;
    } catch (error) {
      if (error instanceof ApiError && (error.status === 401 || error.status === 400)) {
        return false;
      }
      throw error;
    }
  },
};
