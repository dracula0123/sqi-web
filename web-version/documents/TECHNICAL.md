# Excel to Word 工具 - 技术架构文档

## 1. 架构设计

```mermaid
flowchart TB
    subgraph 前端层["前端层 (HTML/CSS/JavaScript)"]
        A1[主页面组件]
        A2[历年证书页面组件]
        A3[文件上传组件]
        A4[数据预览组件]
        A5[进度显示组件]
    end

    subgraph 库层["第三方库"]
        B1[xlsx.js - Excel解析]
        B2[docx.js - Word生成]
        B3[JSZip - 文件打包]
        B4[FileSaver.js - 文件下载]
    end

    subgraph 数据层["数据处理"]
        C1[Excel解析器]
        C2[字段映射器]
        C3[Word生成器]
        C4[日期格式化器]
    end

    subgraph 存储层["本地存储"]
        D1[SessionStorage]
        D2[LocalStorage]
    end

    A1 --> B1
    A2 --> B1
    A1 --> B2
    A1 --> B3
    A1 --> B4

    B1 --> C1
    C1 --> C2
    C2 --> C3
    C3 --> B2

    A3 --> D1
    A4 --> D1
```

## 2. 技术选型

### 2.1 核心框架
- **纯HTML/CSS/JavaScript**：无框架依赖，降低复杂度
- **单文件应用**：所有代码整合到一个HTML文件，便于部署

### 2.2 第三方库

| 库名称 | 版本 | 用途 | CDN来源 |
|--------|------|------|---------|
| SheetJS (xlsx) | 0.18.5 | 解析Excel文件 | cdnjs |
| docx.js | 7.8.2 | 生成Word文档 | unpkg |
| JSZip | 3.10.1 | 压缩打包文件 | jsdelivr |
| FileSaver.js | 2.0.5 | 文件下载保存 | npmcdn |

### 2.3 样式方案
- **CSS变量**：统一管理主题颜色
- **Flexbox/Grid**：响应式布局
- **CSS动画**：流畅交互动效

## 3. 路由定义

由于是单页应用(SPA)，使用锚点路由：

| 路由 | 页面名称 | 功能描述 |
|------|----------|----------|
| #home | 主页面 | Excel导出Word原始记录 |
| #history | 历年证书页面 | 历年证书改最新 |

## 4. 核心模块设计

### 4.1 文件上传模块

```javascript
// 文件上传处理
const FileUploader = {
    handleExcelFile(file) {
        // 1. 验证文件类型
        // 2. 读取文件内容
        // 3. 解析Excel数据
        // 4. 返回数据数组
    },

    handleWordTemplate(file) {
        // 1. 读取模板文件
        // 2. 解析模板结构
        // 3. 存储模板供后续使用
    }
}
```

### 4.2 字段映射模块

```javascript
// 字段映射配置
const FIELD_MAPPING = {
    '证书单位': '客户名称',
    '证书单位地址': '联络信息',
    '样品名称': '器具名称',
    '型号规格': '型号/规格',
    '出厂编号': '出厂编号',
    '制作厂名': '制造单位',
    '检验地点': '地点',  // 特殊处理：去除"_永嘉路"
    '检测日期': '校准/检定日期'  // 特殊处理：格式化为"YYYY年MM月DD日"
}
```

### 4.3 Word生成模块

```javascript
// Word文档生成
const WordGenerator = {
    createDocument(data, template) {
        // 1. 创建文档实例
        // 2. 设置文档属性
        // 3. 添加标题
        // 4. 遍历字段映射填充数据
        // 5. 返回Word文档对象
    },

    specialProcessing(field, value) {
        // 检验地点：去除"_永嘉路"
        // 检测日期：格式化为"YYYY年MM月DD日"
    }
}
```

### 4.4 数据处理流程

```javascript
// 批量处理流程
async function processExcelData(excelData, options) {
    const results = [];
    const total = excelData.length;

    for (let i = 0; i < total; i++) {
        // 1. 更新进度
        updateProgress((i / total) * 100);

        // 2. 获取单条记录
        const record = excelData[i];

        // 3. 应用字段映射
        const mappedData = applyFieldMapping(record);

        // 4. 特殊数据处理
        const processedData = applySpecialProcessing(mappedData);

        // 5. 生成Word文档
        const doc = WordGenerator.createDocument(processedData);

        // 6. 添加到结果列表
        results.push(doc);
    }

    // 7. 打包下载
    await downloadResults(results);
}
```

## 5. 界面组件结构

```
index.html
├── <head>
│   ├── 元数据
│   ├── 外部库CDN引入
│   └── 内联CSS样式
├── <body>
│   ├── <header> - 导航栏
│   ├── <main>
│   │   ├── <section id="home"> - 主页面
│   │   │   ├── 文件上传区
│   │   │   ├── 数据预览区
│   │   │   ├── 字段映射区
│   │   │   └── 生成控制区
│   │   └── <section id="history"> - 历年证书页面
│   │       ├── 日期选择器
│   │       ├── 文件夹选择器
│   │       └── 进度显示
│   └── <footer> - 页脚
└── <script>
    ├── 库初始化
    ├── 全局变量
    ├── 工具函数
    ├── 组件函数
    └── 事件监听
```

## 6. 数据流设计

```mermaid
flowchart LR
    A[Excel文件] --> B[FileReader API]
    B --> C[SheetJS解析]
    C --> D[JSON数据]
    D --> E[数据预览表格]
    D --> F[用户选择行范围]
    F --> G[字段映射处理]
    G --> H[Word文档生成]
    H --> I[docx.js构建]
    I --> J[Blob对象]
    J --> K[FileSaver下载]
    K --> L[.docx文件]
```

## 7. 浏览器兼容性策略

### 7.1 API支持检测
```javascript
// 检测必要API
const support = {
    fileReader: 'FileReader' in window,
    blob: 'Blob' in window,
    download: 'download' in document.createElement('a')
};
```

### 7.2 降级处理
- 不支持时显示友好错误提示
- 建议用户使用现代浏览器

## 8. GitHub Pages部署

### 8.1 部署结构
```
web-version/
├── index.html          # 主页面（单文件包含所有代码）
├── README.md           # 项目说明
└── documents/
    └── PRD.md          # 产品需求文档
```

### 8.2 部署步骤
1. 创建GitHub仓库
2. 将web-version文件夹内容推送到仓库
3. 在仓库Settings中启用GitHub Pages
4. 选择main分支作为源
5. 等待部署完成（约2分钟）
6. 访问 https://username.github.io/repo-name/

### 8.3 自定义域名（可选）
- 在仓库Settings中添加自定义域名
- 配置DNS记录
- 等待SSL证书自动生成

## 9. 性能优化

### 9.1 文件处理
- 大文件分块读取
- 使用Web Worker处理计算密集任务
- 显示加载动画改善用户体验

### 9.2 渲染优化
- 使用DocumentFragment批量DOM操作
- 虚拟滚动处理大表格
- 防抖处理输入事件

### 9.3 缓存策略
- 启用浏览器缓存
- 使用localStorage缓存常用配置
