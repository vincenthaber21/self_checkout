// Dynamic app configuration
// This ensures Android allows HTTP traffic for local development

module.exports = {
  expo: {
    name: "Genglo Printing Services",
    slug: "coop-kiosk-mobile",
    version: "1.0.2",
    orientation: "portrait",
    icon: "./assets/icon.png",
    userInterfaceStyle: "light",
    splash: {
      image: "./assets/splash.png",
      resizeMode: "contain",
      backgroundColor: "#ffffff"
    },
    assetBundlePatterns: [
      "**/*"
    ],
    ios: {
      supportsTablet: true,
      bundleIdentifier: "com.coopkiosk.mobile"
    },
    android: {
      adaptiveIcon: {
        foregroundImage: "./assets/adaptive-icon.png",
        backgroundColor: "#1f7a3a"
      },
      package: "com.coopkiosk.mobile",
      // CRITICAL: Allow HTTP (cleartext) traffic for local network connections
      usesCleartextTraffic: true,
      // Network security config to allow HTTP connections
      networkSecurityConfig: {
        cleartextTrafficPermitted: true
      }
    },
    web: {
      favicon: "./assets/favicon.png"
    },
    updates: {
      url: "https://u.expo.dev/4a9bc73a-f026-4cbd-a850-2a6dccbc0222"
    },
    runtimeVersion: {
      policy: "appVersion"
    },
    extra: {
      eas: {
        projectId: "4a9bc73a-f026-4cbd-a850-2a6dccbc0222"
      }
    }
  }
};

