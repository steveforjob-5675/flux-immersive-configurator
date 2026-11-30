import { defineConfig } from 'vite'
import react from '@vitejs/plugin-react'

export default defineConfig({
  plugins: [react()],
  // 使用相对路径，保证打包后的 dist/index.html 可以直接双击打开（file:// 协议）
  base: './',
})
