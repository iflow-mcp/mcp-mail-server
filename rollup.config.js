import typescript from '@rollup/plugin-typescript';
import resolve from '@rollup/plugin-node-resolve';
import commonjs from '@rollup/plugin-commonjs';
import terser from '@rollup/plugin-terser';

export default {
  input: 'src/index.ts',
  output: {
    file: 'dist/index.js',
    format: 'es',
    sourcemap: false,
    banner: '#!/usr/bin/env node'
  },
  external: [
    // 外部依赖，不打包进bundle
    '@modelcontextprotocol/sdk',
    '@modelcontextprotocol/sdk/server/index.js',
    '@modelcontextprotocol/sdk/server/stdio.js', 
    '@modelcontextprotocol/sdk/types.js',
    'nodemailer',
    'mailparser',
    'imap',
    'net',
    'tls',
    'events',
    'crypto',
    'fs',
    'path',
    'util',
    'stream',
    'buffer',
    'url'
  ],
  plugins: [
    // 解析 node_modules 中的模块
    resolve({
      preferBuiltins: true
    }),
    // 转换 CommonJS 为 ES6
    commonjs(),
    // TypeScript 编译
    typescript({
      tsconfig: './tsconfig.json',
      sourceMap: false,
      declaration: false
    }),
    // 压缩混淆 - 暂时禁用以避免私有字段语法错误
    // terser({...}),
  ]
};