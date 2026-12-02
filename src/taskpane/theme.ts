import {
  BrandVariants,
  Theme,
  createLightTheme,
} from "@fluentui/react-components";

/**
 * PawaTuls brand ramp, anchored to the glossy blue add-in icon with a warm
 * gold accent. Fluent derives every control state (hover, pressed, selected,
 * focus) from this ramp, so the ribbon and task pane stay in sync.
 */
export const pawaBrand: BrandVariants = {
  10: "#000B22",
  20: "#00143D",
  30: "#001D59",
  40: "#002676",
  50: "#063093",
  60: "#0E3BB1",
  70: "#1647CF",
  80: "#1D4ED8",
  90: "#2563EB",
  100: "#3B82F6",
  110: "#60A5FA",
  120: "#93C5FD",
  130: "#BFDBFE",
  140: "#DBEAFE",
  150: "#EFF6FF",
  160: "#F8FBFF",
};

const baseTheme = createLightTheme(pawaBrand);

export const pawaLightTheme: Theme = {
  ...baseTheme,
  fontFamilyBase:
    "'Segoe UI Variable Text', 'Segoe UI', -apple-system, BlinkMacSystemFont, Roboto, 'Helvetica Neue', sans-serif",
  colorNeutralBackground1: "#FFFFFF",
  colorNeutralBackground2: "#F4F7FC",
  colorNeutralBackground3: "#EAF0F9",
  colorNeutralStroke1: "#D8E1F0",
  colorNeutralStroke2: "#E6ECF6",
  colorNeutralForeground1: "#14213A",
  colorNeutralForeground2: "#42526B",
  colorNeutralForeground3: "#66758C",
  borderRadiusMedium: "10px",
  borderRadiusLarge: "14px",
};
