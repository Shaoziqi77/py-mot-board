# 网页设计样式规范

## 1. 基础框架

### 1.1 依赖库
```html
<!-- Tailwind CSS -->
<script src="https://cdn.tailwindcss.com"></script>

<!-- SheetJS Excel处理 -->
<script src="https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js"></script>

<!-- html2canvas 截图 -->
<script src="https://cdn.jsdelivr.net/npm/html2canvas@1.4.1/dist/html2canvas.min.js"></script>
```

### 1.2 字体设置
```css
body { 
  font-family: "PingFang SC", "Microsoft YaHei", system-ui, sans-serif; 
}
```

---

## 2. 颜色系统

### 2.1 主色调
| 用途 | 色值 | Tailwind |
|------|------|----------|
| 蓝色主按钮 | `#2563eb` | `bg-blue-600` |
| 蓝色悬停 | `#1d4ed8` | `hover:bg-blue-700` |
| 绿色成功 | `#10b981` | `border-emerald-500` |
| 黄色警告 | `#f59e0b` | `bg-amber-500` |
| 靛蓝复制 | `#4f46e5` | `bg-indigo-500` |
| 深灰下载 | `#1f2937` | `bg-slate-800` |

### 2.2 背景色
```css
页面背景: bg-slate-50
卡片背景: bg-white
悬停背景: hover:bg-blue-50
成功加载: bg-emerald-50 (#ecfdf5)
拖拽悬停: bg-eff6ff (#eff6ff)
```

---

## 3. 卡片组件

### 3.1 上传卡片样式
```css
.upload-card {
  transition: all .2s ease;
  border: 2px dashed border-slate-200;
  border-radius: 0.5rem (rounded-lg);
  padding: 1rem (p-4);
}
.upload-card.loaded {
  border-color: #10b981;
  background: #ecfdf5;
}
.upload-card.drag-over {
  border-color: #3b82f6;
  background: #eff6ff;
}
```

### 3.2 标签/徽章样式
```css
.pill {
  display: inline-flex;
  align-items: center;
  gap: 4px;
  padding: 2px 8px;
  border-radius: 9999px;
  font-size: 11px;
}
```

---

## 4. 表格样式

### 4.1 预览表格
```css
.preview-table {
  border-collapse: collapse;
  font-size: 12px;
}
.preview-table th, .preview-table td {
  border: 1px solid #d1d5db;
  padding: 6px 10px;
  white-space: nowrap;
}
.preview-table th {
  background: #f3f4f6;
  font-weight: 600;
  position: sticky;
  top: 0;
}
.preview-table tr:nth-child(even) td {
  background: #fafafa;
}
.total-row td {
  background: #fef3c7 !important;
  font-weight: 600;
}
```

### 4.2 单元格热力色阶
```css
.heat-green { background: #d1fae5; color: #065f46; }
.heat-yellow { background: #fef3c7; color: #92400e; }
.heat-red { background: #fee2e2; color: #991b1b; }
```

---

## 5. 按钮样式

### 5.1 主按钮
```css
.bg-blue-600.hover\:bg-blue-700 {
  background: #2563eb;
  color: #ffffff;
  padding: 8px 16px;
  border-radius: 6px;
  font-size: 14px;
  font-weight: 500;
}
```

### 5.2 次要按钮
```css
.bg-white.hover\:bg-slate-100 {
  background: #ffffff;
  border: 1px solid #d1d5db;
  color: #374151;
  padding: 8px 16px;
  border-radius: 6px;
}
```

---

## 6. 弹窗/提示

### 6.1 遮罩层
```css
.modal-mask {
  background: rgba(15, 23, 42, 0.55);
}
```

### 6.2 Toast 提示
```css
.clip-toast {
  position: fixed;
  bottom: 24px;
  left: 50%;
  transform: translateX(-50%) translateY(20px);
  background: #111827;
  color: #fff;
  padding: 10px 18px;
  border-radius: 8px;
  font-size: 14px;
  opacity: 0;
  pointer-events: none;
  transition: all .25s;
  z-index: 9999;
}
.clip-toast.show {
  opacity: 1;
  transform: translateX(-50%) translateY(0);
}
```

---

## 7. 排行榜背景色

```css
.rank-bg-1 { background: #fef9c3; }  /* 金色 */
.rank-bg-2 { background: #e0f2fe; }  /* 蓝色 */
.rank-bg-3 { background: #fce7f3; }  /* 粉色 */
```

---

## 8. 布局容器

```css
主容器: max-w-[1400px] mx-auto p-6
卡片: bg-white rounded-xl shadow-sm border border-slate-200 p-5
标题: text-lg font-semibold flex items-center gap-2
标题装饰: .w-1.5 .h-5 .rounded-full
```

---

## 9. Sheet Tab 切换

```css
.sheet-tab.active {
  background: #2563eb;
  color: #ffffff;
  border-color: #2563eb;
}
```

---

## 10. Chip 小标签

```css
.chip {
  padding: 4px 8px;
  background: #fff;
  border: 1px solid #e5e7eb;
  border-radius: 6px;
  font-size: 12px;
}
```