# 1. 使用 Node.js 20 官方镜像作为基础环境
FROM node:20

# 2. 设置工作目录
WORKDIR /app

# 3. 复制 package.json 并安装基础依赖
COPY package*.json ./
RUN npm install

# 4. 【核心黑科技】以管理员身份安装 Playwright 和它需要的 Linux 浏览器底层依赖库
ENV DEBIAN_FRONTEND=noninteractive
RUN npx playwright install --with-deps chromium

# 5. 复制我们自己写的全部代码到工作目录
COPY . .

# 6. 【Hugging Face 专属设置】平台要求使用非 root 用户运行，且默认暴露 7860 端口
RUN chown -R 1000:1000 /app
USER 1000
EXPOSE 7860
ENV PORT=7860

# 7. 启动服务
CMD ["npm", "start"]