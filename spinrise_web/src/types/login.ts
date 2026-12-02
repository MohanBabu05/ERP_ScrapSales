export interface CompanyDto {
  databaseNo: string;
  databaseName: string;
}

export interface DivisionDto {
  divCode: string;
  divName: string;
}

export interface UserDto {
  userName: string;
  aLevel: string;
  userId: string;
}

export interface FinYearDto {
  selectedDate: string;
  ayLDate: string;
}

export interface LoginSession {
  company: CompanyDto;
  division: DivisionDto;
  user: UserDto;
  loginDate: string;
  financialYearEnd: string;
}
