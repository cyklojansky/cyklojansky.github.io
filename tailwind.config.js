/** @type {import('tailwindcss').Config} */
const path = require('path')

module.exports = {
  content: [
      "./build/**/*.html",
      "./build/assets/css/github-markdown.css",
      "./node_modules/preline/dist/*.js",
  ],

  darkMode: "class",
  theme: {
    extend: {
      fontFamily: {
        sans: ['Inter', 'ui-sans-serif', 'system-ui', 'sans-serif'],
      },
    },
  },
  plugins: [
    require('preline/plugin'),
  ],
}