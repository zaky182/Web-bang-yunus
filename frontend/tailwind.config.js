/** @type {import('tailwindcss').Config} */
export default {
  content: ["./index.html", "./src/**/*.{ts,tsx}"],
  theme: {
    extend: {
      fontFamily: {
        sans: ['"Plus Jakarta Sans"', "system-ui", "sans-serif"],
        serif: ['"Newsreader"', "Georgia", "serif"],
      },
      colors: {
        paper: "#F7F6F2",
        ink: "#141619",
        muted: "#5A606A",
        line: "#E3E1DA",
        brand: "#0F2942",
        accent: "#C2410C",
      },
    },
  },
  plugins: [],
};
