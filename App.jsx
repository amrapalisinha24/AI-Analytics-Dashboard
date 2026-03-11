import React, { useState, useEffect, useRef, useMemo } from 'react';
import { 
  BarChart, Bar, XAxis, YAxis, CartesianGrid, Tooltip, ResponsiveContainer, 
  LineChart, Line, PieChart, Pie, Cell, AreaChart, Area, 
  Treemap, ComposedChart
} from 'recharts';
import { 
  Upload, Database, MessageSquare, Send, Brain, LayoutDashboard, 
  Table as TableIcon, Activity, Plus, Trash2, X, 
  TrendingUp, Globe, Search, PieChart as PieIcon,
  BarChart2, Activity as GaugeIcon, Filter, Layers, Download, FileText,
  Sun, Moon, AlertCircle
} from 'lucide-react';
import * as XLSX from 'xlsx';
import html2canvas from 'html2canvas';
import { jsPDF } from 'jspdf';
import PptxGenJS from 'pptxgenjs';

// --- Configuration & Constants ---
const apiKey = "AIzaSyDeBaH_inj1SDDR3hDDQitGOo_lci3Kh9k"; // API Key Credentials

const CHART_TYPES = [
  { id: 'Bar', icon: <BarChart2 size={14}/>, desc: 'Compare categories' },
  { id: 'Line', icon: <TrendingUp size={14}/>, desc: 'Trends over time' },
  { id: 'Pie', icon: <PieIcon size={14}/>, desc: 'Part-to-whole' },
  { id: 'Area', icon: <Layers size={14}/>, desc: 'Volume over time' },
  { id: 'Waterfall', icon: <Activity size={14}/>, desc: 'Running totals' },
  { id: 'Funnel', icon: <Filter size={14}/>, desc: 'Sequential stages' },
  { id: 'Gauge', icon: <GaugeIcon size={14}/>, desc: 'Progress to goal' },
  { id: 'Treemap', icon: <LayoutDashboard size={14}/>, desc: 'Hierarchical data' },
  { id: 'WorldMap', icon: <Globe size={14}/>, desc: 'Geographic distribution' }
];

const COLORS = {
  dark: ['#6366f1', '#22d3ee', '#f43f5e', '#fbbf24', '#10b981', '#8b5cf6', '#ec4899'],
  light: ['#4f46e5', '#0891b2', '#dc2626', '#d97706', '#059669', '#7c3aed', '#db2777']
};

// Enhanced world map SVG with better visibility
const WorldMapSVG = ({ data, colors, isDarkMode }) => {
  const continents = [
    { name: 'North America', path: 'M100,150 L250,120 L280,180 L240,250 L120,230 L80,180 Z', color: colors[0] },
    { name: 'South America', path: 'M200,300 L280,280 L320,350 L260,400 L180,380 L160,320 Z', color: colors[1] },
    { name: 'Europe', path: 'M450,130 L520,120 L550,160 L530,200 L470,210 L430,170 Z', color: colors[2] },
    { name: 'Africa', path: 'M480,250 L550,240 L600,300 L540,360 L460,350 L440,280 Z', color: colors[3] },
    { name: 'Asia', path: 'M600,150 L720,140 L780,200 L740,280 L640,270 L580,200 Z', color: colors[4] },
    { name: 'Australia', path: 'M750,350 L820,340 L850,390 L780,420 L720,400 L710,360 Z', color: colors[5] }
  ];

  const bgColor = isDarkMode ? '#0f172a' : '#f8fafc';
  const strokeColor = isDarkMode ? '#334155' : '#cbd5e1';
  const textColor = isDarkMode ? 'white' : '#0f172a';

  return (
    <svg viewBox="0 0 1000 500" className="w-full h-full">
      <rect width="1000" height="500" fill={bgColor} />
      
      {continents.map((continent, i) => (
        <path
          key={i}
          d={continent.path}
          fill={continent.color}
          opacity={isDarkMode ? "0.3" : "0.2"}
          stroke={strokeColor}
          strokeWidth="1"
        />
      ))}
      
      {data.map((item, i) => {
        const hash = item.name.split('').reduce((a, b) => a + b.charCodeAt(0), 0);
        const x = 150 + (hash % 700);
        const y = 100 + (hash % 300);
        const size = Math.min(30, 15 + (item.value / 5000));
        
        return (
          <g key={i} className="cursor-pointer">
            <circle
              cx={x}
              cy={y}
              r={size + 2}
              fill={textColor}
              opacity="0.3"
            />
            <circle
              cx={x}
              cy={y}
              r={size}
              fill={colors[i % colors.length]}
              stroke={textColor}
              strokeWidth="2"
              opacity="0.9"
            />
            <text
              x={x}
              y={y - size - 5}
              textAnchor="middle"
              fill={textColor}
              fontSize="10"
              fontWeight="bold"
              stroke={bgColor}
              strokeWidth="0.5"
            >
              {item.name}
            </text>
            <text
              x={x}
              y={y + 4}
              textAnchor="middle"
              fill={textColor}
              fontSize="8"
              fontWeight="bold"
            >
              {item.value}
            </text>
          </g>
        );
      })}
    </svg>
  );
};

const App = () => {
  // --- State Management ---
  const [data, setData] = useState([]);
  const [columns, setColumns] = useState([]);
  const [fileName, setFileName] = useState("");
  const [fileType, setFileType] = useState("");
  const [activeTab, setActiveTab] = useState('Dashboard');
  const [isAnalyzing, setIsAnalyzing] = useState(false);
  const [messages, setMessages] = useState([{ role: 'assistant', content: 'Neural handshake established. Ingest a dataset to begin visual synthesis.' }]);
  const [widgets, setWidgets] = useState([]);
  const [showAddModal, setShowAddModal] = useState(false);
  const [showDownloadModal, setShowDownloadModal] = useState(false);
  const [searchQuery, setSearchQuery] = useState("");
  const [inputValue, setInputValue] = useState("");
  const [isDarkMode, setIsDarkMode] = useState(true);

  const fileInputRef = useRef(null);
  const chatEndRef = useRef(null);
  const dashboardRef = useRef(null);

  // current theme colors
  const currentColors = isDarkMode ? COLORS.dark : COLORS.light;
  const themeClasses = {
    bg: isDarkMode ? 'bg-[#0a0a0f]' : 'bg-gray-50',
    bgSecondary: isDarkMode ? 'bg-gray-900/40' : 'bg-white',
    border: isDarkMode ? 'border-gray-800' : 'border-gray-200',
    text: isDarkMode ? 'text-gray-200' : 'text-gray-800',
    textSecondary: isDarkMode ? 'text-gray-400' : 'text-gray-600',
    textMuted: isDarkMode ? 'text-gray-500' : 'text-gray-500',
    hover: isDarkMode ? 'hover:bg-white/5' : 'hover:bg-gray-100',
    card: isDarkMode ? 'bg-gray-900/40 border-gray-800' : 'bg-white border-gray-200 shadow-sm',
    input: isDarkMode ? 'bg-gray-800/50 border-gray-700 text-gray-300' : 'bg-white border-gray-300 text-gray-800',
    button: isDarkMode ? 'bg-white text-gray-900 hover:bg-indigo-400 hover:text-white' : 'bg-indigo-600 text-white hover:bg-indigo-700',
  };

  // Download Functions 
  
// Helper function to capture dashboard
const captureDashboard = async () => {
  if (!dashboardRef.current) return null;
  
  try {
    // Wait a bit for any pending renders to complete
    await new Promise(resolve => setTimeout(resolve, 100));
    
    // CSS we want to apply to the cloned document used by html2canvas
    const injectedCSS = `
      /* Force all colors to use RGB/HEX format */
      * {
        color: inherit !important;
        background-color: inherit !important;
        border-color: inherit !important;
      }
      
      /* Override any potential oklch colors with hex/rgb equivalents */
      .bg-indigo-600 { background-color: #4f46e5 !important; }
      .bg-indigo-600\\/10 { background-color: rgba(79, 70, 229, 0.1) !important; }
      .bg-green-600\\/10 { background-color: rgba(22, 163, 74, 0.1) !important; }
      .bg-gray-900\\/40 { background-color: ${isDarkMode ? 'rgba(17, 24, 39, 0.4)' : 'rgba(255, 255, 255, 0.4)'} !important; }
      .bg-gray-800\\/50 { background-color: ${isDarkMode ? 'rgba(31, 41, 55, 0.5)' : 'rgba(243, 244, 246, 0.5)'} !important; }
      .bg-gray-900\\/50 { background-color: ${isDarkMode ? 'rgba(17, 24, 39, 0.5)' : 'rgba(249, 250, 251, 0.5)'} !important; }
      
      /* Text colors */
      .text-indigo-400 { color: #818cf8 !important; }
      .text-gray-200 { color: ${isDarkMode ? '#e5e7eb' : '#1f2937'} !important; }
      .text-gray-300 { color: ${isDarkMode ? '#d1d5db' : '#374151'} !important; }
      .text-gray-400 { color: ${isDarkMode ? '#9ca3af' : '#4b5563'} !important; }
      .text-gray-500 { color: #6b7280 !important; }
      .text-gray-900 { color: #111827 !important; }
      .text-white { color: #ffffff !important; }
      
      /* Border colors */
      .border-gray-700 { border-color: #374151 !important; }
      .border-gray-800 { border-color: #1f2937 !important; }
      .border-gray-200 { border-color: #e5e7eb !important; }
      .border-indigo-500\\/30 { border-color: rgba(99, 102, 241, 0.3) !important; }
      .border-green-500\\/30 { border-color: rgba(34, 197, 94, 0.3) !important; }
      
      /* Custom scrollbar styles */
      .custom-scrollbar::-webkit-scrollbar { 
        width: 6px; 
        height: 6px; 
      } 
      .custom-scrollbar::-webkit-scrollbar-thumb { 
        background: ${isDarkMode ? '#4b5563' : '#9ca3af'}; 
        border-radius: 10px; 
      }
      .custom-scrollbar::-webkit-scrollbar-track { 
        background: ${isDarkMode ? '#1f2937' : '#f3f4f6'}; 
      }
      
      /* Recharts text colors */
      .recharts-text { 
        fill: ${isDarkMode ? '#e5e7eb' : '#4b5563'} !important; 
      }
      .recharts-legend-item-text { 
        color: ${isDarkMode ? '#e5e7eb' : '#4b5563'} !important; 
      }
    `;

    const canvas = await html2canvas(dashboardRef.current, {
      scale: 2,
      backgroundColor: isDarkMode ? '#0a0a0f' : '#f9fafb',
      logging: false,
      allowTaint: true,
      useCORS: true,
      windowWidth: dashboardRef.current.scrollWidth,
      windowHeight: dashboardRef.current.scrollHeight,
      //  handle unsupported color formats
      onclone: (clonedDoc) => {
        try {
          // Inject our CSS to override oklch colors
          const styleEl = clonedDoc.createElement('style');
          styleEl.setAttribute('data-injected-by', 'captureDashboard');
          styleEl.textContent = injectedCSS;
          clonedDoc.head.appendChild(styleEl);
          
          // remove any backdrop blur that might cause issues
          const blurElements = clonedDoc.querySelectorAll('.backdrop-blur-sm');
          blurElements.forEach(el => {
            el.style.backdropFilter = 'none';
          });
        } catch (e) {
          console.warn('Failed to inject styles into html2canvas clone', e);
        }
      }
    });

    return canvas;
  } catch (error) {
    console.error('Error capturing dashboard:', error);
    
    // Fallback: Create a simple canvas with basic info
    try {
      console.log('Using fallback canvas generation...');
      const fallbackCanvas = document.createElement('canvas');
      fallbackCanvas.width = 1200;
      fallbackCanvas.height = 800;
      const ctx = fallbackCanvas.getContext('2d');
      
      // background
      ctx.fillStyle = isDarkMode ? '#0a0a0f' : '#f9fafb';
      ctx.fillRect(0, 0, fallbackCanvas.width, fallbackCanvas.height);
      
      // header
      ctx.fillStyle = '#4f46e5';
      ctx.fillRect(0, 0, fallbackCanvas.width, 60);
      
      ctx.fillStyle = '#ffffff';
      ctx.font = 'bold 24px system-ui, -apple-system, sans-serif';
      ctx.fillText('ALPHA Analytics', 20, 40);
      
      // content
      ctx.fillStyle = isDarkMode ? '#ffffff' : '#111827';
      ctx.font = 'bold 20px system-ui, sans-serif';
      ctx.fillText(`Dashboard Export: ${fileName || 'Untitled'}`, 20, 120);
      
      ctx.font = '16px system-ui, sans-serif';
      ctx.fillText(`Records: ${data.length}`, 20, 170);
      ctx.fillText(`Columns: ${columns.length}`, 20, 200);
      ctx.fillText(`Visualizations: ${widgets.length}`, 20, 230);
      
      // simple representation of charts
      ctx.fillStyle = isDarkMode ? '#1f2937' : '#f3f4f6';
      ctx.fillRect(20, 270, 1140, 400);
      
      ctx.fillStyle = isDarkMode ? '#9ca3af' : '#4b5563';
      ctx.font = '14px system-ui, sans-serif';
      ctx.fillText('Dashboard preview (simplified export)', 500, 470);
      
      ctx.fillStyle = isDarkMode ? '#6b7280' : '#6b7280';
      ctx.font = '12px system-ui, sans-serif';
      ctx.fillText(`Generated: ${new Date().toLocaleString()}`, 20, 750);
      
      return fallbackCanvas;
    } catch (fallbackError) {
      console.error('Fallback also failed:', fallbackError);
      throw error;
    }
  }
};

  // Dashboard Export Functions
  const downloadDashboardAsPDF = async () => {
    if (!dashboardRef.current) {
      alert('Dashboard not found');
      return;
    }
    
    if (!data.length) {
      alert('No data to export');
      return;
    }
    
    try {
      console.log('Capturing dashboard for PDF...');
      const canvas = await captureDashboard();
      if (!canvas) return;
      
      const imgData = canvas.toDataURL('image/png');
      
      // Calculate PDF dimensions (landscape orientation)
      const imgWidth = 297; // A4 width in mm
      const imgHeight = (canvas.height * imgWidth) / canvas.width;
      
      const pdf = new jsPDF({
        orientation: imgHeight > imgWidth ? 'portrait' : 'landscape',
        unit: 'mm'
      });
      
      pdf.addImage(imgData, 'PNG', 0, 0, imgWidth, imgHeight);
      pdf.save(`${fileName.replace(/\.[^/.]+$/, '') || 'dashboard'}_dashboard.pdf`);
      setShowDownloadModal(false);
      
      console.log('PDF generated successfully');
    } catch (error) {
      console.error('Error generating PDF:', error);
      alert('Error generating PDF: ' + error.message);
    }
  };

  const downloadDashboardAsImage = async (format = 'png') => {
    if (!dashboardRef.current) {
      alert('Dashboard not found');
      return;
    }
    
    if (!data.length) {
      alert('No data to export');
      return;
    }
    
    try {
      console.log(`Capturing dashboard for ${format.toUpperCase()}...`);
      const canvas = await captureDashboard();
      if (!canvas) return;
      
      const link = document.createElement('a');
      link.download = `${fileName.replace(/\.[^/.]+$/, '') || 'dashboard'}_dashboard.${format}`;
      link.href = canvas.toDataURL(`image/${format}`);
      link.click();
      setShowDownloadModal(false);
      
      console.log(`${format.toUpperCase()} generated successfully`);
    } catch (error) {
      console.error(`Error generating ${format}:`, error);
      alert(`Error generating ${format}: ` + error.message);
    }
  };

  const downloadDashboardAsHTML = async () => {
    if (!dashboardRef.current) {
      alert('Dashboard not found');
      return;
    }
    
    if (!data.length) {
      alert('No data to export');
      return;
    }
    
    try {
      console.log('Generating HTML presentation...');
      const canvas = await captureDashboard();
      if (!canvas) return;
      
      const imgData = canvas.toDataURL('image/png');
      
      // current CSS styles
      const styles = Array.from(document.styleSheets)
        .map(sheet => {
          try {
            return Array.from(sheet.cssRules || [])
              .map(rule => rule.cssText)
              .join('');
          } catch (e) {
            return '';
          }
        })
        .join('');
      
      // comprehensive HTML presentation
      const pptContent = `
        <!DOCTYPE html>
        <html>
          <head>
            <title>${fileName || 'Dashboard'} Export</title>
            <meta charset="UTF-8">
            <meta name="viewport" content="width=device-width, initial-scale=1.0">
            <style>
              * { margin: 0; padding: 0; box-sizing: border-box; }
              body { 
                font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, sans-serif; 
                margin: 0; 
                padding: 20px; 
                background: ${isDarkMode ? '#0a0a0f' : '#f5f5f5'}; 
              }
              .presentation {
                max-width: 1200px;
                margin: 0 auto;
              }
              .slide { 
                background: ${isDarkMode ? '#1a1a1f' : 'white'}; 
                padding: 30px; 
                border-radius: 12px; 
                box-shadow: 0 4px 20px rgba(0,0,0,0.15); 
                margin-bottom: 30px; 
                page-break-after: always;
              }
              .header { 
                border-bottom: 2px solid ${isDarkMode ? '#6366f1' : '#4f46e5'}; 
                padding-bottom: 15px;
                margin-bottom: 20px;
                display: flex;
                justify-content: space-between;
                align-items: center;
              }
              h1 { 
                color: ${isDarkMode ? '#6366f1' : '#4f46e5'}; 
                font-size: 24px;
                font-weight: bold;
              }
              .stats {
                display: grid;
                grid-template-columns: repeat(auto-fit, minmax(150px, 1fr));
                gap: 15px;
                margin: 20px 0;
                color: ${isDarkMode ? '#94a3b8' : '#64748b'};
                font-size: 14px;
              }
              .stat-card {
                background: ${isDarkMode ? '#0f172a' : '#f8fafc'};
                padding: 10px;
                border-radius: 8px;
                text-align: center;
              }
              .dashboard-image { 
                margin: 20px 0;
                border: 2px solid ${isDarkMode ? '#334155' : '#e2e8f0'}; 
                border-radius: 8px; 
                overflow: hidden;
              }
              img { 
                max-width: 100%; 
                display: block;
              }
              .footer { 
                color: ${isDarkMode ? '#64748b' : '#94a3b8'}; 
                font-size: 11px; 
                margin-top: 30px;
                text-align: center;
                padding-top: 20px;
                border-top: 1px solid ${isDarkMode ? '#334155' : '#e2e8f0'};
              }
              .watermark {
                position: fixed;
                bottom: 20px;
                right: 20px;
                opacity: 0.1;
                font-size: 50px;
                font-weight: bold;
                color: ${isDarkMode ? '#fff' : '#000'};
                pointer-events: none;
                z-index: 1000;
                transform: rotate(-15deg);
              }
            </style>
            <style>${styles}</style>
          </head>
          <body>
            <div class="watermark">ALPHA ANALYTICS</div>
            <div class="presentation">
              <div class="slide">
                <div class="header">
                  <h1>📊 ${fileName || 'Dashboard'} Export</h1>
                  <div class="date">${new Date().toLocaleDateString()}</div>
                </div>
                
                <div class="stats">
                  <div class="stat-card">
                    <div style="font-size: 20px; font-weight: bold; color: ${isDarkMode ? '#6366f1' : '#4f46e5'}">${data.length}</div>
                    <div>Total Records</div>
                  </div>
                  <div class="stat-card">
                    <div style="font-size: 20px; font-weight: bold; color: ${isDarkMode ? '#10b981' : '#059669'}">${columns.length}</div>
                    <div>Data Columns</div>
                  </div>
                  <div class="stat-card">
                    <div style="font-size: 20px; font-weight: bold; color: ${isDarkMode ? '#f43f5e' : '#dc2626'}">${widgets.length}</div>
                    <div>Visualizations</div>
                  </div>
                </div>
                
                <div class="dashboard-image">
                  <img src="${imgData}" alt="Dashboard Screenshot" />
                </div>
                
                <div class="footer">
                  Generated by ALPHA Analytics on ${new Date().toLocaleString()}<br>
                  ${fileName} • ${data.length} records • ${columns.join(', ')}
                </div>
              </div>
            </div>
          </body>
        </html>
      `;
      
      const blob = new Blob([pptContent], { type: 'text/html' });
      const url = URL.createObjectURL(blob);
      const link = document.createElement('a');
      link.href = url;
      link.download = `${fileName.replace(/\.[^/.]+$/, '') || 'dashboard'}_presentation.html`;
      link.click();
      URL.revokeObjectURL(url);
      setShowDownloadModal(false);
      
      console.log('HTML presentation generated successfully');
    } catch (error) {
      console.error('Error generating presentation:', error);
      alert('Error generating presentation: ' + error.message);
    }
  };

  // PowerPoint export using pptxgenjs
  const downloadDashboardAsPPT = async () => {
    if (!dashboardRef.current) {
      alert('Dashboard not found');
      return;
    }
    
    if (!data.length) {
      alert('No data to export');
      return;
    }
    
    try {
      console.log('Generating PowerPoint presentation...');
      
      // Show loading message
      alert('Generating PowerPoint presentation. This may take a few seconds...');
      
      const canvas = await captureDashboard();
      if (!canvas) return;
      
      // Convert canvas to base64 image
      const imgData = canvas.toDataURL('image/png');
      
      // Create new PowerPoint presentation
      const pptx = new PptxGenJS();
      
      // Set presentation properties
      pptx.title = `${fileName || 'Dashboard'} Export`;
      pptx.subject = 'ALPHA Analytics Dashboard Export';
      pptx.author = 'ALPHA Analytics';
      pptx.company = 'ALPHA';
      
      // Add a title slide
      const titleSlide = pptx.addSlide();
      titleSlide.background = { fill: isDarkMode ? 'F1F1F1' : 'FFFFFF' };
      
      // Add title
      titleSlide.addText('ALPHA Analytics Dashboard', {
        x: 0.5,
        y: 0.5,
        w: '90%',
        h: 1,
        fontSize: 32,
        bold: true,
        color: '4f46e5',
        align: 'center'
      });
      
      titleSlide.addText(`File: ${fileName || 'Untitled'}`, {
        x: 0.5,
        y: 1.8,
        w: '90%',
        h: 0.5,
        fontSize: 16,
        color: isDarkMode ? '363636' : '666666',
        align: 'center'
      });
      
      titleSlide.addText(`Generated: ${new Date().toLocaleString()}`, {
        x: 0.5,
        y: 2.3,
        w: '90%',
        h: 0.5,
        fontSize: 14,
        color: isDarkMode ? '363636' : '666666',
        align: 'center'
      });
      
      // Add stats slide
      const statsSlide = pptx.addSlide();
      statsSlide.background = { fill: isDarkMode ? 'F1F1F1' : 'FFFFFF' };
      
      statsSlide.addText('Dataset Statistics', {
        x: 0.5,
        y: 0.3,
        w: '90%',
        h: 0.8,
        fontSize: 24,
        bold: true,
        color: '4f46e5'
      });
      
      // Stats boxes
      const stats = [
        { label: 'Total Records', value: data.length, color: '4f46e5' },
        { label: 'Data Columns', value: columns.length, color: '10b981' },
        { label: 'Visualizations', value: widgets.length, color: 'f43f5e' }
      ];
      
      stats.forEach((stat, index) => {
        const x = 0.5 + (index * 3.2);
        statsSlide.addShape(pptx.ShapeType.rect, {
          x: x,
          y: 1.5,
          w: 2.8,
          h: 1.8,
          fill: { color: stat.color, transparency: 90 },
          line: { color: stat.color, width: 1 }
        });
        
        statsSlide.addText(stat.value.toString(), {
          x: x,
          y: 1.8,
          w: 2.8,
          h: 0.8,
          fontSize: 28,
          bold: true,
          color: stat.color,
          align: 'center'
        });
        
        statsSlide.addText(stat.label, {
          x: x,
          y: 2.8,
          w: 2.8,
          h: 0.5,
          fontSize: 12,
          color: isDarkMode ? '363636' : '666666',
          align: 'center'
        });
      });
      
      // Add dashboard image slide
      const imageSlide = pptx.addSlide();
      imageSlide.background = { fill: isDarkMode ? 'F1F1F1' : 'FFFFFF' };
      
      imageSlide.addText('Dashboard Visualization', {
        x: 0.5,
        y: 0.3,
        w: '90%',
        h: 0.8,
        fontSize: 20,
        bold: true,
        color: '4f46e5'
      });
      
      // Add the dashboard screenshot
      imageSlide.addImage({
        data: imgData,
        x: 0.5,
        y: 1.2,
        w: 9,
        h: 5.5
      });
      
      // Add summary of widgets
      if (widgets.length > 0) {
        const summarySlide = pptx.addSlide();
        summarySlide.background = { fill: isDarkMode ? 'F1F1F1' : 'FFFFFF' };
        
        summarySlide.addText('Visualizations Summary', {
          x: 0.5,
          y: 0.3,
          w: '90%',
          h: 0.8,
          fontSize: 24,
          bold: true,
          color: '4f46e5'
        });
        
        // Count chart types
        const chartCounts = {};
        widgets.forEach(w => {
          chartCounts[w.type] = (chartCounts[w.type] || 0) + 1;
        });
        
        let yPos = 1.5;
        Object.entries(chartCounts).forEach(([type, count]) => {
          summarySlide.addText(`${type}: ${count} chart${count > 1 ? 's' : ''}`, {
            x: 0.5,
            y: yPos,
            w: '90%',
            h: 0.4,
            fontSize: 16,
            bullet: true,
            color: isDarkMode ? '363636' : '666666'
          });
          yPos += 0.5;
        });
        
        // Add column names
        summarySlide.addText('Data Columns:', {
          x: 0.5,
          y: 3.5,
          w: '90%',
          h: 0.4,
          fontSize: 16,
          bold: true,
          color: '4f46e5'
        });
        
        const colText = columns.slice(0, 10).join(', ') + (columns.length > 10 ? ` and ${columns.length - 10} more` : '');
        summarySlide.addText(colText, {
          x: 0.5,
          y: 4.0,
          w: '90%',
          h: 1.0,
          fontSize: 12,
          color: isDarkMode ? '363636' : '666666'
        });
      }
      
      // Add footer slide
      const footerSlide = pptx.addSlide();
      footerSlide.background = { fill: isDarkMode ? 'F1F1F1' : 'FFFFFF' };
      
      footerSlide.addText('Generated by ALPHA Analytics', {
        x: 0.5,
        y: 2.5,
        w: '90%',
        h: 0.5,
        fontSize: 18,
        color: '4f46e5',
        align: 'center'
      });
      
      footerSlide.addText(new Date().toLocaleString(), {
        x: 0.5,
        y: 3.2,
        w: '90%',
        h: 0.5,
        fontSize: 14,
        color: isDarkMode ? '363636' : '666666',
        align: 'center'
      });
      
      // Save the presentation
      await pptx.writeFile({
        fileName: `${fileName.replace(/\.[^/.]+$/, '') || 'dashboard'}_presentation.pptx`
      });
      
      setShowDownloadModal(false);
      console.log('PowerPoint presentation generated successfully');
      
    } catch (error) {
      console.error('Error generating PowerPoint:', error);
      alert('Error generating PowerPoint: ' + error.message);
    }
  };

  // Data Export Functions
  const downloadDataAsExcel = () => {
    if (!data.length) {
      alert('No data to export');
      return;
    }
    
    try {
      console.log('Generating Excel from data...');
      const ws = XLSX.utils.json_to_sheet(data);
      const wb = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(wb, ws, 'Data');
      XLSX.writeFile(wb, `${fileName.replace(/\.[^/.]+$/, '') || 'data'}_data.xlsx`);
      setShowDownloadModal(false);
      console.log('Excel generated successfully');
    } catch (error) {
      console.error('Error generating Excel:', error);
      alert('Error generating Excel file: ' + error.message);
    }
  };

  const downloadDataAsJSON = () => {
    if (!data.length) {
      alert('No data to export');
      return;
    }
    
    try {
      console.log('Generating JSON...');
      const jsonStr = JSON.stringify(data, null, 2);
      const blob = new Blob([jsonStr], { type: 'application/json' });
      const url = URL.createObjectURL(blob);
      const link = document.createElement('a');
      link.href = url;
      link.download = `${fileName.replace(/\.[^/.]+$/, '') || 'data'}_data.json`;
      link.click();
      URL.revokeObjectURL(url);
      setShowDownloadModal(false);
      console.log('JSON generated successfully');
    } catch (error) {
      console.error('Error generating JSON:', error);
      alert('Error generating JSON file: ' + error.message);
    }
  };

  const downloadDataAsCSV = () => {
    if (!data.length || !columns.length) {
      alert('No data to export');
      return;
    }
    
    try {
      console.log('Generating CSV...');
      const csvRows = [];
      csvRows.push(columns.join(','));
      
      data.forEach(row => {
        const values = columns.map(col => {
          const val = row[col]?.toString() || '';
          return val.includes(',') ? `"${val}"` : val;
        });
        csvRows.push(values.join(','));
      });
      
      const csvStr = csvRows.join('\n');
      const blob = new Blob([csvStr], { type: 'text/csv' });
      const url = URL.createObjectURL(blob);
      const link = document.createElement('a');
      link.href = url;
      link.download = `${fileName.replace(/\.[^/.]+$/, '') || 'data'}_data.csv`;
      link.click();
      URL.revokeObjectURL(url);
      setShowDownloadModal(false);
      console.log('CSV generated successfully');
    } catch (error) {
      console.error('Error generating CSV:', error);
      alert('Error generating CSV file: ' + error.message);
    }
  };

  const downloadDataAsTXT = () => {
    if (!data.length) {
      alert('No data to export');
      return;
    }
    
    try {
      console.log('Generating TXT...');
      const content = [];
      content.push('='.repeat(60));
      content.push(`ALPHA ANALYTICS - DATA EXPORT`);
      content.push('='.repeat(60));
      content.push(`File: ${fileName}`);
      content.push(`Date: ${new Date().toLocaleString()}`);
      content.push(`Records: ${data.length}`);
      content.push(`Columns: ${columns.join(', ')}`);
      content.push('-'.repeat(60));
      content.push('');
      
      data.slice(0, 50).forEach((row, i) => {
        content.push(`[Row ${i + 1}]`);
        columns.forEach(col => {
          const value = row[col];
          content.push(`  ${col}: ${value !== undefined && value !== null ? value : 'N/A'}`);
        });
        content.push('');
      });
      
      if (data.length > 50) {
        content.push(`... and ${data.length - 50} more rows`);
      }
      
      content.push('');
      content.push('='.repeat(60));
      content.push('End of export');
      
      const blob = new Blob([content.join('\n')], { type: 'text/plain' });
      const url = URL.createObjectURL(blob);
      const link = document.createElement('a');
      link.href = url;
      link.download = `${fileName.replace(/\.[^/.]+$/, '') || 'data'}_export.txt`;
      link.click();
      URL.revokeObjectURL(url);
      setShowDownloadModal(false);
      console.log('TXT generated successfully');
    } catch (error) {
      console.error('Error generating TXT:', error);
      alert('Error generating text file: ' + error.message);
    }
  };

  // AI Core Logic 
  const callGemini = async (prompt, system = "Expert data analyst") => {
    try {
      const response = await fetch(`https://generativelanguage.googleapis.com/v1beta/models/gemini-1.5-flash:generateContent?key=${apiKey}`, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          contents: [{ parts: [{ text: prompt }] }],
          systemInstruction: { parts: [{ text: system }] }
        })
      });
      const json = await response.json();
      return json.candidates?.[0]?.content?.parts?.[0]?.text || "Communication timeout.";
    } catch (e) {
      return "Neural link failed. Ensure API key is active.";
    }
  };

  // --- File Processing ---
  const processExcelFile = async (file) => { 
    return new Promise((resolve, reject) => {
      const reader = new FileReader();
      reader.onload = (e) => {
        try {
          const data = new Uint8Array(e.target.result);
          const workbook = XLSX.read(data, { type: 'array' });
          const firstSheet = workbook.Sheets[workbook.SheetNames[0]];
          const jsonData = XLSX.utils.sheet_to_json(firstSheet);
          resolve(jsonData);
        } catch (error) {
          reject(error);
        }
      };
      reader.readAsArrayBuffer(file);
    });
  };

  const processPDFFile = async (file) => {
    return new Promise((resolve, reject) => {
      const reader = new FileReader();
      reader.onload = (e) => {
        try {
          const text = e.target.result;
          const lines = text.split('\n').filter(line => line.trim());
          const jsonData = lines.map((line, index) => ({
            id: index + 1,
            content: line.trim(),
            length: line.length
          }));
          resolve(jsonData);
        } catch (error) {
          reject(error);
        }
      };
      reader.readAsText(file);
    });
  };

  const handleFileUpload = async (e) => {
    const file = e.target.files[0];
    if (!file) return;
    
    setFileName(file.name);
    setFileType(file.type);

    try {
      let jsonData = [];
      let headers = [];
      
      const fileExt = file.name.split('.').pop().toLowerCase();
      
      if (fileExt === 'csv') {
        const reader = new FileReader();
        reader.onload = (event) => {
          const rows = event.target.result.split('\n').filter(row => row.trim());
          if (rows.length > 0) {
            headers = rows[0].split(',').map(h => h.trim().replace(/^["']|["']$/g, ''));
            jsonData = rows.slice(1).map(row => {
              const values = row.split(',').map(v => v.trim().replace(/^["']|["']$/g, ''));
              const obj = {};
              headers.forEach((h, i) => {
                const val = values[i];
                obj[h] = val && !isNaN(val) && val !== "" ? Number(val) : val;
              });
              return obj;
            }).filter(row => Object.keys(row).length > 0);
          }
          processData(jsonData, headers, file.name);
        };
        reader.readAsText(file);
        return;
      } 
      else if (fileExt === 'json') {
        const reader = new FileReader();
        reader.onload = (event) => {
          try {
            jsonData = JSON.parse(event.target.result);
            if (!Array.isArray(jsonData)) jsonData = [jsonData];
            headers = Object.keys(jsonData[0] || {});
          } catch (e) {
            console.error("Invalid JSON file");
          }
          processData(jsonData, headers, file.name);
        };
        reader.readAsText(file);
        return;
      }
      else if (fileExt === 'txt') {
        const reader = new FileReader();
        reader.onload = (event) => {
          const lines = event.target.result.split('\n').filter(line => line.trim());
          jsonData = lines.map(line => ({ content: line.trim() }));
          headers = ['content'];
          processData(jsonData, headers, file.name);
        };
        reader.readAsText(file);
        return;
      }
      else if (fileExt === 'xlsx' || fileExt === 'xls') {
        jsonData = await processExcelFile(file);
        if (jsonData.length > 0) {
          headers = Object.keys(jsonData[0]);
        }
        processData(jsonData, headers, file.name);
        return;
      }
      else if (fileExt === 'pdf') {
        jsonData = await processPDFFile(file);
        headers = ['id', 'content', 'length'];
        processData(jsonData, headers, file.name);
        return;
      }
      else {
        alert(`File type .${fileExt} is not supported yet. Please use CSV, JSON, TXT, Excel, or PDF.`);
      }
      
    } catch (error) {
      console.error("Error processing file:", error);
      alert("Error processing file. Please check the file format.");
    }
  };

  const processData = (jsonData, headers, fileName) => {
    if (jsonData.length > 0) {
      setData(jsonData);
      setColumns(headers);
      setWidgets([]);
      
      setTimeout(() => {
        const newWidgets = generateDashboardFromData(jsonData, headers);
        setWidgets(newWidgets);
      }, 100);
      
      setMessages(prev => [...prev, { 
        role: 'assistant', 
        content: `Dataset "${fileName}" ingested. Found ${jsonData.length} records with ${headers.length} columns.` 
      }]);
    } else {
      alert("No valid data found in file");
    }
  };

  const generateDashboardFromData = (dataset, cols) => {
    if (!dataset || !dataset.length || !cols || !cols.length) return [];
    
    const firstRow = dataset[0];
    const numericCols = cols.filter(col => typeof firstRow[col] === 'number');
    const categoricalCols = cols.filter(col => typeof firstRow[col] === 'string');
    const dateCols = cols.filter(col => 
      typeof firstRow[col] === 'string' && 
      (firstRow[col].match(/^\d{4}-\d{2}-\d{2}/) || firstRow[col].match(/^\d{1,2}\/\d{1,2}\/\d{4}/))
    );
    
    const widgets = [];
    
    const aggregateByCategory = (categoryCol, valueCol, limit = 5) => {
      const map = new Map();
      dataset.forEach(item => {
        const category = item[categoryCol];
        const value = Number(item[valueCol]) || 0;
        if (category) {
          map.set(category, (map.get(category) || 0) + value);
        }
      });
      return Array.from(map.entries())
        .map(([name, value]) => ({ name, value }))
        .sort((a, b) => b.value - a.value)
        .slice(0, limit);
    };
    
    // Bar Chart
    if (categoricalCols.length > 0 && numericCols.length > 0) {
      widgets.push({
        id: '1',
        type: 'Bar',
        title: `Top ${categoricalCols[0]}`,
        data: aggregateByCategory(categoricalCols[0], numericCols[0]),
        size: 'half'
      });
    }
    
    // Line Chart
    if ((dateCols.length > 0 || dataset.length >= 5) && numericCols.length > 0) {
      const lineData = dataset.slice(0, 8).map((item, index) => ({
        name: dateCols[0] ? item[dateCols[0]] : `Item ${index + 1}`,
        value: Number(item[numericCols[0] || cols[0]]) || 0
      }));
      
      widgets.push({
        id: '2',
        type: 'Line',
        title: dateCols[0] ? `${numericCols[0]} over Time` : 'Data Trend',
        data: lineData,
        size: 'half'
      });
    }
    
    // Pie Chart
    if (categoricalCols.length > 0 && numericCols.length > 0) {
      widgets.push({
        id: '3',
        type: 'Pie',
        title: `${categoricalCols[0]} Distribution`,
        data: aggregateByCategory(categoricalCols[0], numericCols[0], 5),
        size: 'half'
      });
    }
    
    // Area Chart
    if (numericCols.length > 0) {
      const areaData = dataset.slice(0, 8).map((item, index) => ({
        name: `Point ${index + 1}`,
        value: Number(item[numericCols[0]]) || 0
      }));
      
      widgets.push({
        id: '4',
        type: 'Area',
        title: 'Volume Over Time',
        data: areaData,
        size: 'half'
      });
    }
    
    // World Map
    const hasGeoData = cols.some(c => 
      c.toLowerCase().includes('country') || 
      c.toLowerCase().includes('nation') || 
      c.toLowerCase().includes('region') ||
      c.toLowerCase().includes('state') ||
      c.toLowerCase().includes('city')
    );
    
    if (hasGeoData && numericCols.length > 0) {
      const geoCol = cols.find(c => 
        c.toLowerCase().includes('country') || 
        c.toLowerCase().includes('nation') || 
        c.toLowerCase().includes('region') ||
        c.toLowerCase().includes('state') ||
        c.toLowerCase().includes('city')
      ) || categoricalCols[0];
      
      const mapData = aggregateByCategory(geoCol, numericCols[0], 8);
      
      widgets.push({
        id: '5',
        type: 'WorldMap',
        title: 'Geographic Distribution',
        data: mapData,
        size: 'full'
      });
    }
    
    // Waterfall
    if (numericCols.length > 0) {
      const waterfallData = dataset.slice(0, 5).map((item, index) => ({
        name: `Step ${index + 1}`,
        value: Number(item[numericCols[0]]) || 0
      }));
      
      widgets.push({
        id: '6',
        type: 'Waterfall',
        title: 'Running Total',
        data: waterfallData,
        size: 'half'
      });
    }
    
    // Funnel
    if (categoricalCols.length > 0 && numericCols.length > 0) {
      const funnelData = aggregateByCategory(categoricalCols[0], numericCols[0], 5);
      
      widgets.push({
        id: '7',
        type: 'Funnel',
        title: 'Stage Analysis',
        data: funnelData,
        size: 'half'
      });
    }
    
    // Gauge
    if (numericCols.length > 0) {
      widgets.push({
        id: '8',
        type: 'Gauge',
        title: `${numericCols[0]} Progress`,
        data: [{ name: 'Value', value: Number(dataset[0][numericCols[0]]) || 75 }],
        size: 'half'
      });
    }
    
    // Treemap
    if (numericCols.length > 0) {
      const treeData = dataset.slice(0, 8).map((item, index) => ({
        name: item[categoricalCols[0] || cols[0]] || `Item ${index + 1}`,
        value: Number(item[numericCols[0]]) || 1
      }));
      
      widgets.push({
        id: '9',
        type: 'Treemap',
        title: 'Data Composition',
        data: treeData,
        size: 'full'
      });
    }
    
    return widgets;
  };

  const addWidget = (type) => {
    if (!data.length || !columns.length) return;
    
    const firstRow = data[0];
    const numericCols = columns.filter(col => typeof firstRow[col] === 'number');
    const categoricalCols = columns.filter(col => typeof firstRow[col] === 'string');
    
    let widgetData = [];
    
    if (type === 'Bar' || type === 'Pie' || type === 'Funnel' || type === 'WorldMap') {
      const map = new Map();
      data.slice(0, 50).forEach(item => {
        const category = item[categoricalCols[0] || columns[0]];
        const value = Number(item[numericCols[0] || columns[0]]) || 1;
        if (category) {
          map.set(category, (map.get(category) || 0) + value);
        }
      });
      widgetData = Array.from(map.entries())
        .map(([name, value]) => ({ name, value }))
        .sort((a, b) => b.value - a.value)
        .slice(0, 5);
    } 
    else if (type === 'Waterfall') {
      widgetData = data.slice(0, 5).map((item, index) => ({
        name: `Step ${index + 1}`,
        value: Number(item[numericCols[0] || columns[0]]) || 0
      }));
    }
    else if (type === 'Gauge') {
      widgetData = [{ name: 'Value', value: Number(data[0][numericCols[0] || columns[0]]) || 75 }];
    }
    else {
      widgetData = data.slice(0, 8).map((item, index) => ({
        name: `Item ${index + 1}`,
        value: Number(item[numericCols[0] || columns[0]]) || 0
      }));
    }
    
    const newWidget = {
      id: Date.now().toString(),
      type,
      title: `Custom ${type}`,
      data: widgetData,
      size: (type === 'Treemap' || type === 'WorldMap') ? 'full' : 'half'
    };
    
    setWidgets([...widgets, newWidget]);
    setShowAddModal(false);
  };

  // Chart Rendering  
  const renderChart = (widget) => {
    if (!widget.data || !widget.data.length) {
      return <div className={`h-full flex items-center justify-center ${themeClasses.textMuted} text-xs`}>No data available</div>;
    }
    
    const axisColor = isDarkMode ? '#e2e8f0' : '#475569';
    const gridColor = isDarkMode ? '#334155' : '#e2e8f0';
    const tooltipBg = isDarkMode ? '#1e293b' : '#ffffff';
    const tooltipBorder = isDarkMode ? '#475569' : '#e2e8f0';
    const tooltipText = isDarkMode ? '#f8fafc' : '#0f172a';
    
    try {
      switch(widget.type) {
        case 'Bar':
          return (
            <ResponsiveContainer width="100%" height={200}>
              <BarChart data={widget.data} layout="vertical">
                <CartesianGrid stroke={gridColor} horizontal={false}/>
                <XAxis 
                  type="number" 
                  tick={{fontSize: 10, fill: axisColor}}
                  tickLine={{stroke: axisColor}}
                  axisLine={{stroke: axisColor}}
                />
                <YAxis 
                  type="category" 
                  dataKey="name" 
                  tick={{fontSize: 10, fill: axisColor}}
                  tickLine={{stroke: axisColor}}
                  axisLine={{stroke: axisColor}}
                  width={60}
                />
                <Tooltip 
                  contentStyle={{
                    backgroundColor: tooltipBg, 
                    border: `1px solid ${tooltipBorder}`, 
                    color: tooltipText,
                    fontSize: '11px',
                    padding: '8px',
                    borderRadius: '6px'
                  }}
                  labelStyle={{color: tooltipText, fontWeight: 'bold'}}
                  formatter={(value) => [value.toLocaleString(), 'Value']}
                />
                <Bar dataKey="value" radius={[0, 4, 4, 0]}>
                  {widget.data.map((_, index) => (
                    <Cell key={index} fill={currentColors[index % currentColors.length]} />
                  ))}
                </Bar>
              </BarChart>
            </ResponsiveContainer>
          );
          
        case 'Line':
          return (
            <ResponsiveContainer width="100%" height={200}>
              <LineChart data={widget.data}>
                <CartesianGrid stroke={gridColor} vertical={false}/>
                <XAxis 
                  dataKey="name" 
                  tick={{fontSize: 10, fill: axisColor}}
                  tickLine={{stroke: axisColor}}
                  axisLine={{stroke: axisColor}}
                />
                <YAxis 
                  tick={{fontSize: 10, fill: axisColor}}
                  tickLine={{stroke: axisColor}}
                  axisLine={{stroke: axisColor}}
                />
                <Tooltip 
                  contentStyle={{
                    backgroundColor: tooltipBg, 
                    border: `1px solid ${tooltipBorder}`, 
                    color: tooltipText,
                    fontSize: '11px',
                    padding: '8px',
                    borderRadius: '6px'
                  }}
                  labelStyle={{color: tooltipText, fontWeight: 'bold'}}
                  formatter={(value) => [value.toLocaleString(), 'Value']}
                />
                <Line 
                  type="monotone" 
                  dataKey="value" 
                  stroke="#22d3ee" 
                  strokeWidth={2} 
                  dot={{fill: '#22d3ee', r: 4, stroke: '#fff', strokeWidth: 1}}
                  activeDot={{r: 6}}
                />
              </LineChart>
            </ResponsiveContainer>
          );
          
        case 'Pie':
          return (
            <div className="h-full flex">
              <div className="w-1/2">
                <ResponsiveContainer width="100%" height={150}>
                  <PieChart>
                    <Pie 
                      data={widget.data} 
                      cx="50%" 
                      cy="50%" 
                      innerRadius={30} 
                      outerRadius={50} 
                      dataKey="value" 
                      nameKey="name"
                      paddingAngle={2}
                    >
                      {widget.data.map((_, index) => (
                        <Cell key={index} fill={currentColors[index % currentColors.length]} />
                      ))}
                    </Pie>
                    <Tooltip 
                      contentStyle={{
                        backgroundColor: tooltipBg, 
                        border: `1px solid ${tooltipBorder}`, 
                        color: tooltipText,
                        fontSize: '11px',
                        padding: '8px',
                        borderRadius: '6px'
                      }}
                      labelStyle={{color: tooltipText, fontWeight: 'bold'}}
                      formatter={(value) => [value.toLocaleString(), 'Value']}
                    />
                  </PieChart>
                </ResponsiveContainer>
              </div>
              <div className="w-1/2 pl-2 overflow-y-auto">
                {widget.data.map((item, index) => (
                  <div key={index} className="flex items-center mb-1 text-[10px]">
                    <div className="w-2 h-2 rounded-full mr-1 flex-shrink-0" style={{ backgroundColor: currentColors[index % currentColors.length] }}/>
                    <span className={`truncate flex-1 ${themeClasses.text}`}>{item.name}</span>
                    <span className="text-indigo-400 ml-1 font-medium">{item.value.toLocaleString()}</span>
                  </div>
                ))}
              </div>
            </div>
          );
          
        case 'Area':
          return (
            <ResponsiveContainer width="100%" height={200}>
              <AreaChart data={widget.data}>
                <CartesianGrid stroke={gridColor} vertical={false}/>
                <XAxis 
                  dataKey="name" 
                  tick={{fontSize: 10, fill: axisColor}}
                  tickLine={{stroke: axisColor}}
                  axisLine={{stroke: axisColor}}
                />
                <YAxis 
                  tick={{fontSize: 10, fill: axisColor}}
                  tickLine={{stroke: axisColor}}
                  axisLine={{stroke: axisColor}}
                />
                <Tooltip 
                  contentStyle={{
                    backgroundColor: tooltipBg, 
                    border: `1px solid ${tooltipBorder}`, 
                    color: tooltipText,
                    fontSize: '11px',
                    padding: '8px',
                    borderRadius: '6px'
                  }}
                  labelStyle={{color: tooltipText, fontWeight: 'bold'}}
                  formatter={(value) => [value.toLocaleString(), 'Value']}
                />
                <Area 
                  type="monotone" 
                  dataKey="value" 
                  stroke="#8b5cf6" 
                  fill="#8b5cf6" 
                  fillOpacity={0.3}
                />
              </AreaChart>
            </ResponsiveContainer>
          );
          
        case 'Waterfall':
          return (
            <ResponsiveContainer width="100%" height={200}>
              <BarChart data={widget.data}>
                <CartesianGrid stroke={gridColor} vertical={false}/>
                <XAxis 
                  dataKey="name" 
                  tick={{fontSize: 10, fill: axisColor}}
                  tickLine={{stroke: axisColor}}
                  axisLine={{stroke: axisColor}}
                />
                <YAxis 
                  tick={{fontSize: 10, fill: axisColor}}
                  tickLine={{stroke: axisColor}}
                  axisLine={{stroke: axisColor}}
                />
                <Tooltip 
                  contentStyle={{
                    backgroundColor: tooltipBg, 
                    border: `1px solid ${tooltipBorder}`, 
                    color: tooltipText,
                    fontSize: '11px',
                    padding: '8px',
                    borderRadius: '6px'
                  }}
                  labelStyle={{color: tooltipText, fontWeight: 'bold'}}
                  formatter={(value) => [value.toLocaleString(), 'Value']}
                />
                <Bar dataKey="value" radius={[4, 4, 0, 0]}>
                  {widget.data.map((entry, index) => (
                    <Cell key={index} fill={entry.value >= 0 ? '#10b981' : '#f43f5e'} />
                  ))}
                </Bar>
              </BarChart>
            </ResponsiveContainer>
          );
          
        case 'Funnel':
          const maxValue = Math.max(...widget.data.map(d => d.value));
          return (
            <div className="h-full flex flex-col justify-center space-y-2">
              {widget.data.map((item, i) => (
                <div key={i} className="relative">
                  <div className="flex justify-between text-[10px] mb-0.5">
                    <span className={themeClasses.text}>{item.name}</span>
                    <span className="text-indigo-400 font-medium">{item.value.toLocaleString()}</span>
                  </div>
                  <div className="w-full bg-gray-700 rounded-full h-2">
                    <div 
                      className="h-2 rounded-full transition-all"
                      style={{ 
                        width: `${(item.value / maxValue) * 100}%`,
                        backgroundColor: currentColors[i % currentColors.length]
                      }}
                    />
                  </div>
                </div>
              ))}
            </div>
          );
          
        case 'Gauge':
          const value = widget.data[0]?.value || 75;
          const percentage = Math.min(100, Math.max(0, value));
          return (
            <div className="h-full flex flex-col items-center justify-center">
              <div className="relative w-24 h-24">
                <svg viewBox="0 0 100 100" className="w-full h-full">
                  <circle
                    cx="50"
                    cy="50"
                    r="40"
                    fill="none"
                    stroke="#334155"
                    strokeWidth="8"
                  />
                  <circle
                    cx="50"
                    cy="50"
                    r="40"
                    fill="none"
                    stroke="#6366f1"
                    strokeWidth="8"
                    strokeDasharray={`${2 * Math.PI * 40}`}
                    strokeDashoffset={`${2 * Math.PI * 40 * (1 - percentage / 100)}`}
                    transform="rotate(-90 50 50)"
                    strokeLinecap="round"
                  />
                  <text x="50" y="55" textAnchor="middle" fill={axisColor} fontSize="12" fontWeight="bold">
                    {percentage.toFixed(0)}%
                  </text>
                </svg>
              </div>
              <p className={`text-[9px] ${themeClasses.textMuted} mt-1`}>Progress</p>
            </div>
          );
          
        case 'WorldMap':
          return (
            <div className="h-full flex flex-col">
              <div className={`relative w-full h-[180px] ${isDarkMode ? 'bg-gray-900' : 'bg-gray-100'} rounded-lg overflow-hidden border ${isDarkMode ? 'border-gray-700' : 'border-gray-300'}`}>
                <WorldMapSVG data={widget.data} colors={currentColors} isDarkMode={isDarkMode} />
              </div>
              <div className="mt-3 grid grid-cols-2 gap-2 text-xs">
                {widget.data.map((item, i) => (
                  <div key={i} className={`flex items-center gap-2 p-1.5 ${isDarkMode ? 'bg-gray-800/50 border-gray-700' : 'bg-gray-100 border-gray-300'} rounded border`}>
                    <div className="w-3 h-3 rounded-full" style={{ backgroundColor: currentColors[i % currentColors.length] }}/>
                    <span className={`flex-1 ${themeClasses.text}`}>{item.name}</span>
                    <span className="text-indigo-400 font-medium">{item.value.toLocaleString()}</span>
                  </div>
                ))}
              </div>
            </div>
          );
          
        case 'Treemap':
          return (
            <ResponsiveContainer width="100%" height={200}>
              <Treemap 
                data={widget.data} 
                dataKey="value" 
                nameKey="name" 
                stroke={isDarkMode ? '#0f172a' : '#f8fafc'} 
                fill="#6366f1"
              >
                <Tooltip 
                  contentStyle={{
                    backgroundColor: tooltipBg, 
                    border: `1px solid ${tooltipBorder}`, 
                    color: tooltipText,
                    fontSize: '11px',
                    padding: '8px',
                    borderRadius: '6px'
                  }}
                  labelStyle={{color: tooltipText, fontWeight: 'bold'}}
                  formatter={(value) => [value.toLocaleString(), 'Value']}
                />
              </Treemap>
            </ResponsiveContainer>
          );
          
        default:
          return null;
      }
    } catch (error) {
      console.error("Error rendering widget:", error);
      return <div className="h-full flex items-center justify-center text-red-400 text-xs">Error rendering chart</div>;
    }
  };

  // Effect for auto-generation
  useEffect(() => {
    if (data.length > 0 && columns.length > 0 && widgets.length === 0) {
      const newWidgets = generateDashboardFromData(data, columns);
      setWidgets(newWidgets);
    }
  }, [data, columns]);
  return (
    <div className={`flex h-screen ${themeClasses.bg} ${themeClasses.text} font-sans overflow-hidden transition-colors duration-300`}>
      {/* Sidebar */}
      <aside className={`w-56 border-r ${themeClasses.border} ${themeClasses.bg} flex flex-col p-4 gap-4`}>
        <div className="flex items-center gap-2">
          <div className="bg-indigo-600 p-1.5 rounded-lg"><Brain size={18} className="text-white"/></div>
          <div>
            <h1 className={`font-black tracking-tighter text-base ${isDarkMode ? 'text-white' : 'text-gray-900'}`}>ALPHA</h1>
            <p className="text-[7px] text-indigo-400 font-bold tracking-widest">ANALYTICS</p>
          </div>
        </div>

        <nav className="flex flex-col gap-1">
          {[
            { id: 'Dashboard', icon: <LayoutDashboard size={14}/> },
            { id: 'Raw Data', icon: <TableIcon size={14}/> },
            { id: 'AI Analyst', icon: <MessageSquare size={14}/> }
          ].map(tab => (
            <button 
              key={tab.id} 
              onClick={() => setActiveTab(tab.id)} 
              className={`flex items-center gap-2 px-3 py-2 rounded-lg text-xs font-bold transition-all ${
                activeTab === tab.id 
                  ? 'bg-indigo-600 text-white' 
                  : `${themeClasses.textSecondary} ${themeClasses.hover}`
              }`}
            >
              {tab.icon} {tab.id}
            </button>
          ))}
        </nav>

        <div className="mt-auto space-y-2">
          <div className={`p-3 ${isDarkMode ? 'bg-gray-900/50' : 'bg-gray-100'} border ${themeClasses.border} rounded-lg`}>
            <p className={`text-[7px] font-bold ${themeClasses.textMuted} uppercase tracking-wider`}>Active Source</p>
            <p className={`text-xs font-bold ${themeClasses.text} truncate`}>{fileName || "No file"}</p>
            {fileType && <p className={`text-[7px] ${themeClasses.textMuted} mt-1`}>{fileType}</p>}
          </div>
          
          {/* Toggle - Light and Dark mode */}
          <button 
            onClick={() => setIsDarkMode(!isDarkMode)} 
            className={`w-full py-2 rounded-lg text-xs font-bold flex items-center justify-center gap-1 ${isDarkMode ? 'bg-gray-800 text-gray-300' : 'bg-gray-200 text-gray-800'}`}
          >
            {isDarkMode ? <Sun size={12}/> : <Moon size={12}/>}
            {isDarkMode ? 'Light Mode' : 'Dark Mode'}
          </button>
          
          <button 
            onClick={() => fileInputRef.current.click()} 
            className={`w-full ${themeClasses.button} py-2 rounded-lg text-xs font-bold uppercase tracking-wider flex items-center justify-center gap-1 transition-all`}
          >
            <Upload size={12}/> Upload
          </button>
          <input 
            type="file" 
            ref={fileInputRef} 
            className="hidden" 
            accept=".csv,.json,.txt,.xlsx,.xls,.pdf" 
            onChange={handleFileUpload}
          />
          <p className={`text-[7px] ${themeClasses.textMuted} text-center`}>CSV, JSON, TXT, Excel, PDF</p>
        </div>
      </aside>

      {/* Main Content */}
      <main className={`flex-1 flex flex-col overflow-hidden ${themeClasses.bg}`}>
        <header className={`h-12 border-b ${themeClasses.border} flex items-center justify-between px-4 ${isDarkMode ? 'bg-gray-900/30' : 'bg-white/80'}`}>
          <h2 className={`text-xs font-bold uppercase tracking-wider ${themeClasses.textSecondary}`}>{activeTab}</h2>
          <div className="flex items-center gap-2">
            {activeTab === 'Dashboard' && data.length > 0 && (
              <>
                <button 
                  onClick={() => setShowDownloadModal(true)} 
                  className="bg-green-600/10 text-green-400 border border-green-500/30 px-3 py-1.5 rounded-lg text-xs font-bold flex items-center gap-1 hover:bg-green-600 hover:text-white transition-all"
                >
                  <Download size={12}/> Export
                </button>
                <button 
                  onClick={() => setShowAddModal(true)} 
                  className="bg-indigo-600/10 text-indigo-400 border border-indigo-500/30 px-3 py-1.5 rounded-lg text-xs font-bold flex items-center gap-1 hover:bg-indigo-600 hover:text-white transition-all"
                >
                  <Plus size={12}/> Add Chart
                </button>
              </>
            )}
            <div className="flex -space-x-2">
              {[1, 2, 3].map(i => (
                <div key={i} className={`w-6 h-6 rounded-full border-2 ${isDarkMode ? 'border-[#0a0a0f] bg-gray-800' : 'border-white bg-gray-300'} flex items-center justify-center text-[8px] font-bold ${themeClasses.text}`}>
                  U{i}
                </div>
              ))}
            </div>
          </div>
        </header>

        <div className="flex-1 overflow-x-auto overflow-y-auto custom-scrollbar">
          <div className="min-w-[800px] p-4">
            {!data.length ? (
              <div className="h-full flex flex-col items-center justify-center text-center">
                <Database size={40} className={`${themeClasses.textMuted} mb-3`}/>
                <h3 className={`text-lg font-bold ${themeClasses.text}`}>System Idle</h3>
                <p className={`${themeClasses.textMuted} text-xs max-w-xs`}>Upload a CSV, JSON, TXT, Excel, or PDF file to begin</p>
              </div>
            ) : (
              <>
                {activeTab === 'Dashboard' && (
                  <div ref={dashboardRef} className="grid grid-cols-2 gap-4">
                    {widgets.map(widget => (
                      <div 
                        key={widget.id} 
                        className={`${
                          widget.size === 'full' ? 'col-span-2' : 'col-span-1'
                        } ${themeClasses.card} p-3 rounded-lg relative group hover:border-indigo-500/40 transition-all`}
                      >
                        <div className="flex justify-between items-center mb-2">
                          <div>
                            <p className="text-[8px] font-bold text-indigo-500 uppercase tracking-wider">{widget.type}</p>
                            <h3 className={`text-xs font-bold ${themeClasses.text}`}>{widget.title}</h3>
                          </div>
                          <button 
                            onClick={() => setWidgets(widgets.filter(w => w.id !== widget.id))}
                            className="opacity-0 group-hover:opacity-100 p-1 text-gray-500 hover:text-red-400"
                          >
                            <Trash2 size={12}/>
                          </button>
                        </div>
                        <div className="h-[200px]">
                          {renderChart(widget)}
                        </div>
                      </div>
                    ))}
                  </div>
                )}

                {activeTab === 'Raw Data' && (
                  <div className={`${themeClasses.card} rounded-lg h-[calc(100vh-120px)] flex flex-col`}>
                    <div className={`p-3 border-b ${themeClasses.border} flex justify-between items-center`}>
                      <div>
                        <h3 className={`font-bold text-sm ${themeClasses.text}`}>{data.length} Records</h3>
                      </div>
                      <div className="relative">
                        <Search size={12} className="absolute left-2 top-2 text-gray-500"/>
                        <input 
                          type="text" 
                          placeholder="Filter..." 
                          className={`${themeClasses.input} text-xs rounded-lg pl-7 pr-2 py-1.5 outline-none w-48`}
                          value={searchQuery} 
                          onChange={e => setSearchQuery(e.target.value)}
                        />
                      </div>
                    </div>
                    <div className="overflow-auto flex-1">
                      <table className="w-full text-xs">
                        <thead className={`${isDarkMode ? 'bg-gray-900/80' : 'bg-gray-100'} sticky top-0`}>
                          <tr>
                            {columns.map(c => (
                              <th key={c} className={`px-3 py-2 text-left font-bold ${themeClasses.textMuted} text-[9px] uppercase border-b ${themeClasses.border}`}>
                                {c}
                              </th>
                            ))}
                          </tr>
                        </thead>
                        <tbody>
                          {data.filter(r => JSON.stringify(r).toLowerCase().includes(searchQuery.toLowerCase()))
                            .slice(0, 50)
                            .map((row, i) => (
                              <tr key={i} className="hover:bg-indigo-600/5 border-b border-gray-800/30">
                                {columns.map(c => (
                                  <td key={c} className={`px-3 py-1.5 ${themeClasses.textSecondary}`}>
                                    {row[c]?.toString() || ''}
                                  </td>
                                ))}
                              </tr>
                            ))}
                        </tbody>
                      </table>
                    </div>
                  </div>
                )}

                {activeTab === 'AI Analyst' && (
                  <div className={`max-w-2xl mx-auto h-[calc(100vh-120px)] flex flex-col ${themeClasses.card} rounded-lg`}>
                    <div className={`p-3 border-b ${themeClasses.border} flex items-center gap-2`}>
                      <div className="p-1.5 bg-indigo-600 rounded"><MessageSquare size={14} className="text-white"/></div>
                      <span className={`text-xs font-bold ${themeClasses.text}`}>{fileName}</span>
                    </div>
                    <div className="flex-1 overflow-y-auto p-3 space-y-3">
                      {messages.map((m, i) => (
                        <div key={i} className={`flex ${m.role === 'user' ? 'justify-end' : 'justify-start'}`}>
                          <div className={`max-w-[80%] rounded-lg px-3 py-2 text-xs ${
                            m.role === 'user' 
                              ? 'bg-indigo-600 text-white' 
                              : isDarkMode ? 'bg-gray-800 text-gray-300' : 'bg-gray-200 text-gray-800'
                          }`}>
                            {m.content}
                          </div>
                        </div>
                      ))}
                      {isAnalyzing && <div className="text-[8px] text-indigo-400 animate-pulse">Processing...</div>}
                      <div ref={chatEndRef}/>
                    </div>
                    <div className={`p-3 border-t ${themeClasses.border}`}>
                      <form onSubmit={async (e) => {
                        e.preventDefault();
                        if (!inputValue.trim()) return;
                        setMessages(p => [...p, { role: 'user', content: inputValue }]);
                        setIsAnalyzing(true);
                        const res = await callGemini(`Dataset summary: ${data.length} records, columns: ${columns.join(', ')}. First few rows: ${JSON.stringify(data.slice(0, 2))}. Question: ${inputValue}`);
                        setMessages(p => [...p, { role: 'assistant', content: res }]);
                        setIsAnalyzing(false);
                        setInputValue("");
                      }} className="flex gap-2">
                        <input 
                          value={inputValue} 
                          onChange={e => setInputValue(e.target.value)} 
                          placeholder="Ask about your data..." 
                          className={`flex-1 ${themeClasses.input} rounded-lg px-3 py-2 text-xs outline-none focus:border-indigo-500`}
                        />
                        <button type="submit" className={`${themeClasses.button} px-3 rounded-lg text-xs font-bold transition-all`}>
                          <Send size={12}/>
                        </button>
                      </form>
                    </div>
                  </div>
                )}
              </>
            )}
          </div>
        </div>
      </main>

      {/* Chart Modal */}
      {showAddModal && (
        <div className="fixed inset-0 bg-black/80 backdrop-blur-sm z-50 flex items-center justify-center p-4">
          <div className={`${isDarkMode ? 'bg-gray-900 border-gray-800' : 'bg-white border-gray-200'} border w-full max-w-md rounded-lg p-4`}>
            <div className="flex justify-between items-center mb-3">
              <h2 className={`text-sm font-bold ${themeClasses.text}`}>Add Chart</h2>
              <button onClick={() => setShowAddModal(false)} className={`${themeClasses.textMuted} hover:text-white`}>
                <X size={14}/>
              </button>
            </div>
            <div className="grid grid-cols-2 gap-2">
              {CHART_TYPES.map(t => (
                <button 
                  key={t.id} 
                  onClick={() => addWidget(t.id)} 
                  className={`p-2 ${isDarkMode ? 'bg-gray-800/40 border-gray-700' : 'bg-gray-100 border-gray-300'} border rounded-lg text-left hover:border-indigo-500 hover:bg-indigo-600/10 transition-all`}
                >
                  <div className="flex items-center gap-2 mb-1">
                    <div className={`p-1 ${isDarkMode ? 'bg-gray-800' : 'bg-white'} rounded ${themeClasses.textMuted}`}>{t.icon}</div>
                    <span className={`font-bold text-[10px] uppercase ${themeClasses.text}`}>{t.id}</span>
                  </div>
                  <p className={`${themeClasses.textMuted} text-[8px]`}>{t.desc}</p>
                </button>
              ))}
            </div>
          </div>
        </div>
      )}

      {/* Download Modal */}
      {showDownloadModal && (
        <div className="fixed inset-0 bg-black/80 backdrop-blur-sm z-50 flex items-center justify-center p-4">
          <div className={`${isDarkMode ? 'bg-gray-900 border-gray-800' : 'bg-white border-gray-200'} border w-full max-w-md rounded-lg p-4`}>
            <div className="flex justify-between items-center mb-3">
              <h2 className={`text-sm font-bold ${themeClasses.text}`}>Export Options</h2>
              <button onClick={() => setShowDownloadModal(false)} className={`${themeClasses.textMuted} hover:text-white`}>
                <X size={14}/>
              </button>
            </div>
            
            {/* Dashboard Export Section */}
            <div className="mb-4">
              <h3 className={`text-xs font-bold ${themeClasses.textMuted} mb-2`}>📊 DASHBOARD EXPORTS</h3>
              <div className="grid grid-cols-4 gap-2">
                <button 
                  onClick={downloadDashboardAsPDF}
                  className={`p-2 ${isDarkMode ? 'bg-gray-800/40 border-gray-700' : 'bg-gray-100 border-gray-300'} border rounded-lg text-center hover:border-red-500 hover:bg-red-600/10 transition-all`}
                >
                  <FileText size={16} className="mx-auto mb-1 text-red-400"/>
                  <span className={`text-[9px] font-bold ${themeClasses.text}`}>PDF</span>
                </button>
                
                <button 
                  onClick={() => downloadDashboardAsImage('png')}
                  className={`p-2 ${isDarkMode ? 'bg-gray-800/40 border-gray-700' : 'bg-gray-100 border-gray-300'} border rounded-lg text-center hover:border-green-500 hover:bg-green-600/10 transition-all`}
                >
                  <Download size={16} className="mx-auto mb-1 text-green-400"/>
                  <span className={`text-[9px] font-bold ${themeClasses.text}`}>PNG</span>
                </button>
                
                <button 
                  onClick={downloadDashboardAsHTML}
                  className={`p-2 ${isDarkMode ? 'bg-gray-800/40 border-gray-700' : 'bg-gray-100 border-gray-300'} border rounded-lg text-center hover:border-orange-500 hover:bg-orange-600/10 transition-all`}
                >
                  <LayoutDashboard size={16} className="mx-auto mb-1 text-orange-400"/>
                  <span className={`text-[9px] font-bold ${themeClasses.text}`}>HTML</span>
                </button>
                
                <button 
                  onClick={downloadDashboardAsPPT}
                  className={`p-2 ${isDarkMode ? 'bg-gray-800/40 border-gray-700' : 'bg-gray-100 border-gray-300'} border rounded-lg text-center hover:border-purple-500 hover:bg-purple-600/10 transition-all`}
                >
                  <LayoutDashboard size={16} className="mx-auto mb-1 text-purple-400"/>
                  <span className={`text-[9px] font-bold ${themeClasses.text}`}>PPT</span>
                </button>
              </div>
            </div>
            
            {/* Data Export Section */}
            <div>
              <h3 className={`text-xs font-bold ${themeClasses.textMuted} mb-2`}>📁 DATA EXPORTS</h3>
              <div className="grid grid-cols-3 gap-2">
                <button 
                  onClick={downloadDataAsExcel}
                  className={`p-2 ${isDarkMode ? 'bg-gray-800/40 border-gray-700' : 'bg-gray-100 border-gray-300'} border rounded-lg text-center hover:border-green-700 hover:bg-green-800/10 transition-all`}
                >
                  <TableIcon size={16} className="mx-auto mb-1 text-green-600"/>
                  <span className={`text-[9px] font-bold ${themeClasses.text}`}>Excel</span>
                </button>
                
                <button 
                  onClick={downloadDataAsJSON}
                  className={`p-2 ${isDarkMode ? 'bg-gray-800/40 border-gray-700' : 'bg-gray-100 border-gray-300'} border rounded-lg text-center hover:border-yellow-500 hover:bg-yellow-600/10 transition-all`}
                >
                  <Database size={16} className="mx-auto mb-1 text-yellow-400"/>
                  <span className={`text-[9px] font-bold ${themeClasses.text}`}>JSON</span>
                </button>
                
                <button 
                  onClick={downloadDataAsCSV}
                  className={`p-2 ${isDarkMode ? 'bg-gray-800/40 border-gray-700' : 'bg-gray-100 border-gray-300'} border rounded-lg text-center hover:border-blue-500 hover:bg-blue-600/10 transition-all`}
                >
                  <FileText size={16} className="mx-auto mb-1 text-blue-400"/>
                  <span className={`text-[9px] font-bold ${themeClasses.text}`}>CSV</span>
                </button>
                
                <button 
                  onClick={downloadDataAsTXT}
                  className={`p-2 col-span-3 ${isDarkMode ? 'bg-gray-800/40 border-gray-700' : 'bg-gray-100 border-gray-300'} border rounded-lg text-center hover:border-purple-500 hover:bg-purple-600/10 transition-all`}
                >
                  <FileText size={16} className="mx-auto mb-1 text-purple-400"/>
                  <span className={`text-[9px] font-bold ${themeClasses.text}`}>TXT</span>
                </button>
              </div>
            </div>
          </div>
        </div>
      )}
      
      <style>{`
        .custom-scrollbar::-webkit-scrollbar { 
          width: 6px; 
          height: 6px; 
        } 
        .custom-scrollbar::-webkit-scrollbar-thumb { 
          background: ${isDarkMode ? '#334155' : '#cbd5e1'}; 
          border-radius: 10px; 
        }
        .custom-scrollbar::-webkit-scrollbar-track { 
          background: ${isDarkMode ? '#1e293b' : '#f1f5f9'}; 
        }
        
        /* Ensure all text is visible in both modes */
        .recharts-text {
          fill: ${isDarkMode ? '#e2e8f0' : '#234e8bff'} !important;
        }
        .recharts-legend-item-text {
          color: ${isDarkMode ? '#e2e8f0' : '#475569'} !important;
        }
        .recharts-tooltip-label {
          color: ${isDarkMode ? '#f8fafc' : '#0f172a'} !important;
        }
        .recharts-tooltip-item {
          color: ${isDarkMode ? '#f8fafc' : '#0f172a'} !important;
        }
        
        .light-mode-text {
          color: ${isDarkMode ? '#e2e8f0' : '#1e293b'} !important;
        }

        .text-gray-200, .text-gray-300, .text-gray-400 {
          color: ${isDarkMode ? '' : '#1e293b'} !important;
        }
      `}</style>
    </div>
  );
};

export default App;