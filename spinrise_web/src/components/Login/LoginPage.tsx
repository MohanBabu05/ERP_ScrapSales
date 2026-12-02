import { useEffect, useState } from "react";
import { useNavigate } from "react-router-dom";
import { Button, DatePicker, Form, Input, Select, message } from "antd";
import {
  BankOutlined,
  CalendarOutlined,
  ClusterOutlined,
  GlobalOutlined,
  LockOutlined,
  SoundOutlined,
  UserOutlined,
} from "@ant-design/icons";
import dayjs, { Dayjs } from "dayjs";
import { loginService } from "../../services/loginService";
import { useAuthStore } from "../../store/authStore";
import type { CompanyDto, DivisionDto } from "../../types/login";
import "./LoginPage.css";

interface LoginFormValues {
  databaseNo: string;
  divCode: string;
  loginDate: Dayjs;
  userName: string;
  password: string;
}

export default function LoginPage() {
  const [form] = Form.useForm<LoginFormValues>();
  const [companies, setCompanies] = useState<CompanyDto[]>([]);
  const [divisions, setDivisions] = useState<DivisionDto[]>([]);
  const [loading, setLoading] = useState(false);
  const [loadingLists, setLoadingLists] = useState(true);
  const [now, setNow] = useState(new Date());
  const navigate = useNavigate();
  const setSession = useAuthStore((state) => state.setSession);

  useEffect(() => {
    const timer = setInterval(() => setNow(new Date()), 1000);
    return () => clearInterval(timer);
  }, []);

  useEffect(() => {
    let cancelled = false;

    async function loadLists() {
      try {
        const [companyList, divisionList] = await Promise.all([
          loginService.getCompanies(),
          loginService.getDivisions(),
        ]);
        if (!cancelled) {
          setCompanies(companyList);
          setDivisions(divisionList);
          form.setFieldsValue({
            databaseNo: companyList[0]?.databaseNo,
            divCode: divisionList[0]?.divCode,
          });
        }
      } catch {
        if (!cancelled) {
          message.error("Unable to load Company / Division list. Check API connection.");
        }
      } finally {
        if (!cancelled) {
          setLoadingLists(false);
        }
      }
    }

    loadLists();
    return () => {
      cancelled = true;
    };
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, []);

  const handleReset = () => {
    form.resetFields();
  };

  const handleLogin = async (values: LoginFormValues) => {
    setLoading(true);
    try {
      const selectedDate = values.loginDate.format("YYYY-MM-DD");

      const finYear = await loginService.validateFinYear(selectedDate);
      if (!finYear) {
        message.error("Selected date does not fall within any financial year.");
        return;
      }

      const user = await loginService.getUser(values.divCode, values.userName);
      if (!user) {
        message.error("Invalid User ID for the selected Division.");
        return;
      }

      const isPasswordValid = await loginService.validatePassword(
        values.divCode,
        user.userId,
        user.aLevel,
        values.password,
      );
      if (!isPasswordValid) {
        message.error("Invalid Password.");
        return;
      }

      const company = companies.find((c) => c.databaseNo === values.databaseNo)!;
      const division = divisions.find((d) => d.divCode === values.divCode)!;

      setSession({
        company,
        division,
        user,
        loginDate: selectedDate,
        financialYearEnd: finYear.ayLDate,
      });

      message.success(`Welcome, ${user.userName}`);
      navigate("/main");
    } catch {
      message.error("Login failed. Please check your connection and try again.");
    } finally {
      setLoading(false);
    }
  };

  const topBarDate = now.toLocaleDateString("en-GB", {
    day: "2-digit",
    month: "short",
    year: "numeric",
  });
  const topBarTime = now.toLocaleTimeString("en-US", {
    hour: "2-digit",
    minute: "2-digit",
    second: "2-digit",
    hour12: true,
  });
  const liveTime = topBarTime;

  return (
    <div className="login-page">
      <header className="login-topbar">
        <div className="login-topbar-brand">
          <img
            src="/images/logo.png"
            alt=""
            className="login-topbar-logo"
            onError={(e) => {
              e.currentTarget.style.display = "none";
            }}
          />
          <div className="login-topbar-brand-text">
            <span className="login-topbar-title">SpinRise</span>
            <span className="login-topbar-subtitle">ERP PLATFORM</span>
          </div>
        </div>
        <div className="login-topbar-actions">
          <span className="login-topbar-datetime">
            {topBarDate} &nbsp;|&nbsp; {topBarTime}
          </span>
          <SoundOutlined className="login-topbar-icon" />
          <span className="login-topbar-lang">
            <GlobalOutlined className="login-topbar-icon" /> EN
          </span>
        </div>
      </header>

      <div className="login-backdrop">
        <div className="login-backdrop-overlay" />

        <div className="login-card">
          <div className="login-brand-panel">
            <div className="login-brand-logo-box">
              <img
                src="/images/logo.png"
                alt=""
                className="login-brand-logo"
                onError={(e) => {
                  e.currentTarget.style.display = "none";
                }}
              />
            </div>
            <h1 className="login-brand-company">Kalpatharu Software Ltd</h1>
            <p className="login-brand-subtitle">Enterprise Resource Planning</p>
            <div className="login-brand-divider" />
            <span className="login-brand-badge">
              <span className="login-brand-badge-dot" /> Licensed Portal
            </span>
            <div className="login-brand-footer">SpinRise ERP</div>
          </div>

          <div className="login-form-panel">
            <h2 className="login-form-title">Sign In</h2>
            <p className="login-form-subtitle">Scrap Sales Module</p>

            <Form
              form={form}
              layout="vertical"
              className="login-form"
              onFinish={handleLogin}
              initialValues={{ loginDate: dayjs() }}
              requiredMark="optional"
            >
              <Form.Item
                label="Company"
                name="databaseNo"
                rules={[{ required: true, message: "Please select a Company" }]}
              >
                <Select
                  placeholder="Select Company"
                  loading={loadingLists}
                  className="login-field-select"
                  suffix={<ClusterOutlined className="login-input-icon" />}
                  options={companies.map((c) => ({ label: c.databaseName, value: c.databaseNo }))}
                />
              </Form.Item>

              <Form.Item
                label="Division"
                name="divCode"
                rules={[{ required: true, message: "Please select a Division" }]}
              >
                <Select
                  placeholder="Select Division"
                  loading={loadingLists}
                  className="login-field-select"
                  suffix={<BankOutlined className="login-input-icon" />}
                  options={divisions.map((d) => ({
                    label: `${d.divCode} - ${d.divName}`,
                    value: d.divCode,
                  }))}
                />
              </Form.Item>

              <div className="login-form-divider">
                <span>Credentials</span>
              </div>

              <Form.Item
                label="User ID"
                name="userName"
                rules={[{ required: true, message: "Please enter your User ID" }]}
              >
                <Input
                  placeholder="Enter your User ID"
                  autoComplete="username"
                  prefix={<UserOutlined className="login-input-icon" />}
                />
              </Form.Item>

              <Form.Item
                label="Password"
                name="password"
                rules={[{ required: true, message: "Please enter your Password" }]}
              >
                <Input.Password
                  placeholder="Enter your password"
                  autoComplete="current-password"
                  prefix={<LockOutlined className="login-input-icon" />}
                />
              </Form.Item>

              <div className="login-form-row">
                <Form.Item
                  label="Transaction Date"
                  name="loginDate"
                  rules={[{ required: true, message: "Please select a Date" }]}
                  className="login-date-field"
                >
                  <DatePicker
                    style={{ width: "100%" }}
                    format="DD-MMM-YYYY"
                    suffix={<CalendarOutlined className="login-input-icon" />}
                  />
                </Form.Item>

                <div className="login-live-time">
                  <span className="login-live-time-label">Live Time</span>
                  <span className="login-live-time-value">
                    <span className="login-live-time-dot" />
                    {liveTime}
                  </span>
                </div>
              </div>

              <Form.Item className="login-actions">
                <Button
                  type="primary"
                  htmlType="submit"
                  loading={loading}
                  size="large"
                  block
                  className="login-submit-btn"
                >
                  Log In
                </Button>
              </Form.Item>

              <div className="login-reset-row">
                <button
                  type="button"
                  className="login-reset-link"
                  onClick={handleReset}
                  disabled={loading}
                >
                  Clear form
                </button>
              </div>
            </Form>

            <div className="login-card-footer">
              &copy; {now.getFullYear()} Kalpatharu Software Ltd. All rights reserved.
            </div>
          </div>
        </div>
      </div>
    </div>
  );
}
