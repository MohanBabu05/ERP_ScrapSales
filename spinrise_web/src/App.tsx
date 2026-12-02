import { App as AntApp, ConfigProvider } from "antd";
import AppRouter from "./routes/AppRouter";
import themeConfig from "@/shared/theme/themeConfig";
import { NotificationBridge } from "@/shared/lib/notificationHelper";

// Spinrise's own theme (shared/theme/themeConfig.ts, copied as-is) so every Scrap Sales
// screen already looks the way it will inside Spinrise.
function App() {
  return (
    <ConfigProvider theme={themeConfig}>
      <AntApp>
        <NotificationBridge />
        <AppRouter />
      </AntApp>
    </ConfigProvider>
  );
}

export default App;
