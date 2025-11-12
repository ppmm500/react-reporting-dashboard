import React, { useState, useEffect } from 'react';
import * as XLSX from 'xlsx';
import {
  BarChart,
  Bar,
  LineChart,
  Line,
  PieChart,
  Pie,
  Cell,
  XAxis,
  YAxis,
  CartesianGrid,
  Tooltip,
  Legend,
  ResponsiveContainer,
  ComposedChart,
} from 'recharts';

function ComprehensiveDefectTracker() {
  // Add comprehensive print styles
  React.useEffect(() => {
    const style = document.createElement('style');
    style.textContent = `
      @media print {
        @page {
          size: A4 portrait;
          margin: 0.5cm;
        }
        
        * {
          -webkit-print-color-adjust: exact !important;
          print-color-adjust: exact !important;
          color-adjust: exact !important;
        }
        
        body, html {
          width: 210mm !important;
          margin: 0 !important;
          padding: 0 !important;
        }
        
        /* Hide all interactive elements */
        button, select, input[type="text"], input[type="number"], 
        .relative > button, nav, .fixed, .sticky {
          display: none !important;
          visibility: hidden !important;
        }
        
        /* Force single column layout for print */
        .grid {
          display: block !important;
        }
        
        .grid > div {
          width: 100% !important;
          max-width: 100% !important;
          margin-bottom: 1cm !important;
          page-break-inside: avoid !important;
          break-inside: avoid !important;
        }
        
        /* Chart containers - force consistent sizing */
        .bg-gray-50.p-6.rounded-lg {
          page-break-inside: avoid !important;
          break-inside: avoid !important;
          width: 100% !important;
          max-width: 190mm !important;
          height: auto !important;
          margin-bottom: 0.5cm !important;
        }
        
        .recharts-wrapper {
          width: 100% !important;
          max-width: 100% !important;
          height: auto !important;
        }
        
        .recharts-surface {
          width: 100% !important;
        }
        
        /* Tables */
        table {
          width: 100% !important;
          page-break-inside: auto !important;
        }
        
        thead {
          display: table-header-group !important;
        }
        
        tr {
          page-break-inside: avoid !important;
          break-inside: avoid !important;
        }
        
        /* Headers and sections */
        h1, h2, h3 {
          page-break-after: avoid !important;
          break-after: avoid !important;
        }
        
        /* Reduce margins for print */
        .p-8 {
          padding: 0.5cm !important;
        }
        
        .mb-8, .mb-6 {
          margin-bottom: 0.5cm !important;
        }
        
        .gap-6 {
          gap: 0.5cm !important;
        }
        
        /* Ensure everything stays in portrait */
        .min-h-screen {
          min-height: auto !important;
        }
        
        /* Remove backgrounds that waste ink */
        .bg-gradient-to-br, .bg-gradient-to-r {
          background: white !important;
        }
      }
    `;
    document.head.appendChild(style);

    return () => {
      document.head.removeChild(style);
    };
  }, []);

  const loadFromLocalStorage = () => {
    const savedData = localStorage.getItem('defectTrackerData');
    const savedWeeks = localStorage.getItem('defectTrackerWeeks');

    if (savedData && savedWeeks) {
      try {
        return {
          data: JSON.parse(savedData),
          weeks: JSON.parse(savedWeeks),
        };
      } catch (e) {
        console.error('Error loading saved data:', e);
      }
    }
    return null;
  };

  const saved = loadFromLocalStorage();

  const [weeks, setWeeks] = useState(
    saved?.weeks || [
      '6-Oct-25',
      '13-Oct-25',
      '20-Oct-25',
      '27-Oct-25',
      '3-Nov-25',
    ]
  );
  const [selectedPlatform, setSelectedPlatform] = useState('Firmware');
  const [editMode, setEditMode] = useState(false);
  const [downloading, setDownloading] = useState(false);
  const [downloadingScreenshot, setDownloadingScreenshot] = useState(false);
  const [showWeeklyData, setShowWeeklyData] = useState(true);
  const [showDefectStatusTable, setShowDefectStatusTable] = useState(true);
  const [newWeek, setNewWeek] = useState('');

  const [viewMode, setViewMode] = useState('full');
  const [compareMode, setCompareMode] = useState(false);
  const [showTooltip, setShowTooltip] = useState(null);

  const [showDateRangePicker, setShowDateRangePicker] = useState(false);
  const [dateRangePreset, setDateRangePreset] = useState('all');
  const [startWeekIndex, setStartWeekIndex] = useState(0);
  const [endWeekIndex, setEndWeekIndex] = useState(null);

  const [severityView, setSeverityView] = useState('cumulative');
  const [severityWeek, setSeverityWeek] = useState(weeks[weeks.length - 1]);
  const [testCaseView, setTestCaseView] = useState('cumulative');
  const [testCaseWeek, setTestCaseWeek] = useState(weeks[weeks.length - 1]);
  const [statusView, setStatusView] = useState('cumulative');
  const [statusWeek, setStatusWeek] = useState(weeks[weeks.length - 1]);
  const [defectStatusChartView, setDefectStatusChartView] =
    useState('cumulative');

  const initialPlatformData = saved?.data || {
    Firmware: {
      testCases: {
        total: [400, 420, 450, 480, 500],
        passed: [380, 400, 425, 455, 475],
        failed: [20, 20, 25, 25, 25],
      },
      defects: {
        Open: [4, 4, 9, 2, 0],
        Fixed: [0, 0, 0, 0, 12],
        Closed: [0, 0, 0, 0, 0],
        'Fix Later': [0, 0, 0, 0, 0],
      },
      priority: {
        P1: [2, 2, 4, 1, 0],
        P2: [1, 1, 3, 1, 0],
        P3: [1, 1, 2, 0, 0],
        'P4/P5': [0, 0, 0, 0, 0],
      },
      age: {
        '0-7 days': [3, 2, 5, 2, 0],
        '8-14 days': [1, 2, 3, 0, 0],
        '15-30 days': [0, 0, 1, 0, 0],
        '30+ days': [0, 0, 0, 0, 0],
      },
    },
    Hardware: {
      testCases: {
        total: [300, 320, 340, 360, 380],
        passed: [285, 305, 325, 345, 365],
        failed: [15, 15, 15, 15, 15],
      },
      defects: {
        Open: [3, 2, 5, 1, 0],
        Fixed: [0, 0, 0, 0, 8],
        Closed: [0, 0, 0, 0, 0],
        'Fix Later': [0, 0, 0, 0, 0],
      },
      priority: {
        P1: [1, 1, 2, 1, 0],
        P2: [1, 1, 2, 0, 0],
        P3: [1, 0, 1, 0, 0],
        'P4/P5': [0, 0, 0, 0, 0],
      },
      age: {
        '0-7 days': [2, 1, 3, 1, 0],
        '8-14 days': [1, 1, 2, 0, 0],
        '15-30 days': [0, 0, 0, 0, 0],
        '30+ days': [0, 0, 0, 0, 0],
      },
    },
    'Vision Platform': {
      testCases: {
        total: [250, 270, 290, 310, 330],
        passed: [240, 260, 280, 300, 320],
        failed: [10, 10, 10, 10, 10],
      },
      defects: {
        Open: [2, 3, 6, 1, 0],
        Fixed: [0, 0, 0, 0, 10],
        Closed: [0, 0, 0, 0, 0],
        'Fix Later': [0, 0, 0, 0, 0],
      },
      priority: {
        P1: [1, 1, 3, 1, 0],
        P2: [1, 1, 2, 0, 0],
        P3: [0, 1, 1, 0, 0],
        'P4/P5': [0, 0, 0, 0, 0],
      },
      age: {
        '0-7 days': [2, 2, 4, 1, 0],
        '8-14 days': [0, 1, 2, 0, 0],
        '15-30 days': [0, 0, 0, 0, 0],
        '30+ days': [0, 0, 0, 0, 0],
      },
    },
  };

  const [platformData, setPlatformData] = useState(initialPlatformData);

  // Auto-save platformData and weeks to localStorage
  useEffect(() => {
    localStorage.setItem('defectTrackerData', JSON.stringify(platformData));
  }, [platformData]);

  useEffect(() => {
    localStorage.setItem('defectTrackerWeeks', JSON.stringify(weeks));
  }, [weeks]);

  useEffect(() => {
    if (endWeekIndex === null) {
      setEndWeekIndex(weeks.length - 1);
    }
  }, [weeks, endWeekIndex]);

  const applyDateRangePreset = (preset) => {
    setDateRangePreset(preset);
    const weekCount = weeks.length;

    switch (preset) {
      case 'all':
        setStartWeekIndex(0);
        setEndWeekIndex(weekCount - 1);
        break;
      case 'last4':
        setStartWeekIndex(Math.max(0, weekCount - 4));
        setEndWeekIndex(weekCount - 1);
        break;
      case 'quarter':
        setStartWeekIndex(Math.max(0, weekCount - 13));
        setEndWeekIndex(weekCount - 1);
        break;
      case 'half':
        setStartWeekIndex(Math.max(0, weekCount - 26));
        setEndWeekIndex(weekCount - 1);
        break;
      default:
        break;
    }
  };

  const getFilteredWeeks = () => {
    const end = endWeekIndex !== null ? endWeekIndex : weeks.length - 1;
    return weeks.slice(startWeekIndex, end + 1);
  };

  const filteredWeeks = getFilteredWeeks();
  const currentData = platformData[selectedPlatform];

  const getFilteredData = (dataArray) => {
    const end = endWeekIndex !== null ? endWeekIndex : weeks.length - 1;
    return dataArray.slice(startWeekIndex, end + 1);
  };

  const validateAndSetValue = (category, field, weekIndex, value) => {
    const numValue = parseInt(value) || 0;

    if (category === 'testCases') {
      if (field === 'passed' || field === 'failed') {
        const total = currentData.testCases.total[weekIndex];
        const other =
          field === 'passed'
            ? currentData.testCases.failed[weekIndex]
            : currentData.testCases.passed[weekIndex];
        if (numValue + other > total) {
          alert(`Passed + Failed cannot exceed Total (${total})`);
          return false;
        }
      }
    }

    return true;
  };

  // FIXED: Calculate weekly reported defects (all new defects that week)
  const getWeeklyReported = () => {
    return filteredWeeks.map((_, idx) => {
      const globalIdx = startWeekIndex + idx;
      return (
        currentData.defects['Open'][globalIdx] +
        currentData.defects['Fixed'][globalIdx] +
        currentData.defects['Closed'][globalIdx] +
        currentData.defects['Fix Later'][globalIdx]
      );
    });
  };

  // FIXED: Calculate cumulative totals correctly
  const getTotals = () => {
    const totals = { found: [], fixed: [], closed: [] };
    const weeklyReported = getWeeklyReported();
    let foundSum = 0,
      fixedSum = 0,
      closedSum = 0;

    const filteredFixed = getFilteredData(currentData.defects['Fixed']);
    const filteredClosed = getFilteredData(currentData.defects['Closed']);

    filteredWeeks.forEach((_, idx) => {
      foundSum += weeklyReported[idx];
      fixedSum += filteredFixed[idx];
      closedSum += filteredClosed[idx];

      totals.found.push(foundSum);
      totals.fixed.push(fixedSum);
      totals.closed.push(closedSum);
    });

    return totals;
  };

  // Updated calculateMetrics() with balanced health score penalty weights

  const calculateMetrics = () => {
    const filteredOpen = getFilteredData(currentData.defects['Open']);
    const filteredFixed = getFilteredData(currentData.defects['Fixed']);
    const filteredClosed = getFilteredData(currentData.defects['Closed']);

    // Calculate totals (sum of all visible weeks)
    const totalOpen = filteredOpen.reduce((a, b) => a + b, 0);
    const totalFixed = filteredFixed.reduce((a, b) => a + b, 0);
    const totalClosed = filteredClosed.reduce((a, b) => a + b, 0);

    // ✅ Remaining Open = cumulative Open - cumulative Fixed
    const remainingOpen = Math.max(0, totalOpen - totalFixed);

    // Helper for cumulative sum
    const cumSumTo = (arr, i) => {
      let s = 0;
      for (let k = 0; k <= i; k++) s += arr[k] || 0;
      return s;
    };

    const lastWeekIdx = filteredWeeks.length - 1;
    const prevWeekIdx = lastWeekIdx - 1;

    // ✅ Compare cumulative Remaining Open week-over-week
    const remainingCurrent =
      cumSumTo(filteredOpen, lastWeekIdx) -
      cumSumTo(filteredFixed, lastWeekIdx);

    const remainingPrev =
      prevWeekIdx >= 0
        ? cumSumTo(filteredOpen, prevWeekIdx) -
          cumSumTo(filteredFixed, prevWeekIdx)
        : 0;

    const remainingChange = remainingCurrent - remainingPrev;

    // --- Existing metrics ---
    const filteredTotal = getFilteredData(currentData.testCases.total);
    const filteredPassed = getFilteredData(currentData.testCases.passed);
    const totalTests = filteredTotal.reduce((a, b) => a + b, 0);
    const passedTests = filteredPassed.reduce((a, b) => a + b, 0);
    const passRate =
      totalTests > 0 ? ((passedTests / totalTests) * 100).toFixed(1) : 0;

    const allAges = Object.values(currentData.age).map((arr) =>
      getFilteredData(arr).reduce((a, b) => a + b, 0)
    );
    const totalDefectsForAge = allAges.reduce((a, b) => a + b, 0);
    const weightedAge =
      totalDefectsForAge > 0
        ? (
            (allAges[0] * 3.5 +
              allAges[1] * 11 +
              allAges[2] * 22.5 +
              allAges[3] * 45) /
            totalDefectsForAge
          ).toFixed(1)
        : 0;

    // ✅ Use last week's snapshot (10-Nov-25) for P1 and Over30Days
    const weekIdx = weeks.indexOf('10-Nov-25');
    const totalP1 =
      weekIdx !== -1 ? currentData.priority['P1'][weekIdx] || 0 : 0;
    const over30Days =
      weekIdx !== -1 ? currentData.age['30+ days'][weekIdx] || 0 : 0;

    const totalReported = totalOpen + totalFixed + totalClosed;
    const criticalPercentage =
      totalReported > 0 ? ((totalP1 / totalReported) * 100).toFixed(1) : 0;

    const avgFixedPerWeek =
      filteredFixed.reduce((a, b) => a + b, 0) / filteredFixed.length;
    const mttr = avgFixedPerWeek > 0 ? (7 / avgFixedPerWeek).toFixed(1) : 0;

    const fixedChange =
      prevWeekIdx >= 0
        ? filteredFixed[lastWeekIdx] - filteredFixed[prevWeekIdx]
        : 0;

    // --- Balanced health score computation ---
    let healthStatus = 'good';
    let healthScore = 100;

    if (parseFloat(passRate) < 90) healthScore -= 20;
    if (totalP1 > 2) healthScore -= 15;
    if (remainingOpen > 10) healthScore -= 15;
    if (over30Days > 0) healthScore -= 10;
    if (parseFloat(mttr) > 14) healthScore -= 10;

    if (healthScore >= 80) healthStatus = 'good';
    else if (healthScore >= 60) healthStatus = 'warning';
    else healthStatus = 'critical';

    return {
      passRate,
      totalOpen,
      totalFixed,
      totalClosed,
      remainingOpen,
      weightedAge,
      over30Days,
      totalReported,
      criticalPercentage,
      totalP1,
      mttr,
      openChange: remainingChange, // used by UI to display week-over-week change
      fixedChange,
      healthStatus,
      healthScore,
    };
  };
  const metrics = calculateMetrics();

  const generateInsights = () => {
    const insights = [];

    // Test Pass Rate insights
    if (parseFloat(metrics.passRate) >= 95) {
      insights.push({
        type: 'success',
        text: `Excellent test pass rate at ${metrics.passRate}%`,
      });
    } else if (parseFloat(metrics.passRate) >= 90) {
      insights.push({
        type: 'success',
        text: `Good test pass rate at ${metrics.passRate}%`,
      });
    } else if (parseFloat(metrics.passRate) < 85) {
      insights.push({
        type: 'warning',
        text: `Test pass rate needs attention (${metrics.passRate}%)`,
      });
    } else {
      insights.push({
        type: 'info',
        text: `Test pass rate at ${metrics.passRate}%`,
      });
    }

    // P1 Critical Defects
    if (metrics.totalP1 > 3) {
      insights.push({
        type: 'critical',
        text: `${metrics.totalP1} critical P1 defects require immediate action`,
      });
    } else if (metrics.totalP1 > 0) {
      insights.push({
        type: 'warning',
        text: `${metrics.totalP1} P1 defect(s) need attention`,
      });
    } else {
      insights.push({ type: 'success', text: `No critical P1 defects` });
    }

    // Aged defects
    if (metrics.over30Days > 0) {
      insights.push({
        type: 'warning',
        text: `${metrics.over30Days} defects aged over 30 days - review required`,
      });
    } else if (metrics.over30Days === 0 && metrics.totalReported > 0) {
      insights.push({
        type: 'success',
        text: `No defects over 30 days old - good maintenance`,
      });
    }

    // Week over week trend
    if (metrics.openChange > 0) {
      insights.push({
        type: 'info',
        text: `${metrics.openChange} more open defects than last week`,
      });
    } else if (metrics.openChange < 0) {
      insights.push({
        type: 'success',
        text: `${Math.abs(
          metrics.openChange
        )} fewer open defects than last week`,
      });
    }

    // Resolution velocity
    if (metrics.fixedChange > 5) {
      insights.push({
        type: 'success',
        text: `Strong resolution velocity: ${metrics.fixedChange} defects fixed last week`,
      });
    } else if (metrics.fixedChange > 0) {
      insights.push({
        type: 'info',
        text: `${metrics.fixedChange} defects fixed last week`,
      });
    } else if (metrics.fixedChange === 0 && metrics.remainingOpen > 0) {
      insights.push({
        type: 'warning',
        text: `No defects fixed last week - action needed`,
      });
    }

    // MTTR insights
    if (parseFloat(metrics.mttr) < 7) {
      insights.push({
        type: 'success',
        text: `Fast resolution time: ${metrics.mttr} days average`,
      });
    } else if (parseFloat(metrics.mttr) > 14) {
      insights.push({
        type: 'warning',
        text: `Slow resolution time: ${metrics.mttr} days average - needs improvement`,
      });
    } else if (parseFloat(metrics.mttr) > 0) {
      insights.push({
        type: 'info',
        text: `Resolution time: ${metrics.mttr} days average`,
      });
    }

    // Remaining open defects
    if (metrics.remainingOpen === 0 && metrics.totalReported > 0) {
      insights.push({
        type: 'success',
        text: `All defects resolved! Great job team`,
      });
    } else if (metrics.remainingOpen > 20) {
      insights.push({
        type: 'warning',
        text: `High backlog: ${metrics.remainingOpen} defects remaining open`,
      });
    } else if (metrics.remainingOpen > 0) {
      insights.push({
        type: 'info',
        text: `${metrics.remainingOpen} defects remaining to be resolved`,
      });
    }

    // Health score insight
    if (metrics.healthScore >= 90) {
      insights.push({
        type: 'success',
        text: `Excellent overall health score: ${metrics.healthScore}/100`,
      });
    } else if (metrics.healthScore < 60) {
      insights.push({
        type: 'critical',
        text: `Health score critical: ${metrics.healthScore}/100 - immediate action required`,
      });
    }

    return insights;
  };

  const insights = generateInsights();

  const handleCellChange = (category, field, weekIndex, value) => {
    if (!validateAndSetValue(category, field, weekIndex, value)) return;

    setPlatformData((prev) => ({
      ...prev,
      [selectedPlatform]: {
        ...prev[selectedPlatform],
        [category]: {
          ...prev[selectedPlatform][category],
          [field]: prev[selectedPlatform][category][field].map((v, i) =>
            i === weekIndex ? parseInt(value) || 0 : v
          ),
        },
      },
    }));
  };

  const addNewWeek = () => {
    if (!newWeek.trim()) {
      alert('Please enter a week date (e.g., 10-Nov-25)');
      return;
    }

    const updatedWeeks = [...weeks, newWeek];
    setWeeks(updatedWeeks);

    setPlatformData((prev) => {
      const updated = { ...prev };
      Object.keys(updated).forEach((platform) => {
        updated[platform] = {
          testCases: {
            total: [...updated[platform].testCases.total, 0],
            passed: [...updated[platform].testCases.passed, 0],
            failed: [...updated[platform].testCases.failed, 0],
          },
          defects: {
            Open: [...updated[platform].defects['Open'], 0],
            Fixed: [...updated[platform].defects['Fixed'], 0],
            Closed: [...updated[platform].defects['Closed'], 0],
            'Fix Later': [...updated[platform].defects['Fix Later'], 0],
          },
          priority: {
            P1: [...updated[platform].priority['P1'], 0],
            P2: [...updated[platform].priority['P2'], 0],
            P3: [...updated[platform].priority['P3'], 0],
            'P4/P5': [...updated[platform].priority['P4/P5'], 0],
          },
          age: {
            '0-7 days': [...updated[platform].age['0-7 days'], 0],
            '8-14 days': [...updated[platform].age['8-14 days'], 0],
            '15-30 days': [...updated[platform].age['15-30 days'], 0],
            '30+ days': [...updated[platform].age['30+ days'], 0],
          },
        };
      });
      return updated;
    });
    setNewWeek('');
    setEndWeekIndex(updatedWeeks.length - 1);
  };

  const removeLastWeek = () => {
    if (weeks.length <= 1) {
      alert('Cannot remove the last remaining week');
      return;
    }

    const updatedWeeks = weeks.slice(0, -1);
    setWeeks(updatedWeeks);

    setPlatformData((prev) => {
      const updated = { ...prev };
      Object.keys(updated).forEach((platform) => {
        updated[platform] = {
          testCases: {
            total: updated[platform].testCases.total.slice(0, -1),
            passed: updated[platform].testCases.passed.slice(0, -1),
            failed: updated[platform].testCases.failed.slice(0, -1),
          },
          defects: {
            Open: updated[platform].defects['Open'].slice(0, -1),
            Fixed: updated[platform].defects['Fixed'].slice(0, -1),
            Closed: updated[platform].defects['Closed'].slice(0, -1),
            'Fix Later': updated[platform].defects['Fix Later'].slice(0, -1),
          },
          priority: {
            P1: updated[platform].priority['P1'].slice(0, -1),
            P2: updated[platform].priority['P2'].slice(0, -1),
            P3: updated[platform].priority['P3'].slice(0, -1),
            'P4/P5': updated[platform].priority['P4/P5'].slice(0, -1),
          },
          age: {
            '0-7 days': updated[platform].age['0-7 days'].slice(0, -1),
            '8-14 days': updated[platform].age['8-14 days'].slice(0, -1),
            '15-30 days': updated[platform].age['15-30 days'].slice(0, -1),
            '30+ days': updated[platform].age['30+ days'].slice(0, -1),
          },
        };
      });
      return updated;
    });

    if (endWeekIndex >= updatedWeeks.length) {
      setEndWeekIndex(updatedWeeks.length - 1);
    }
  };

  const downloadExcel = () => {
    setDownloading(true);
    try {
      const wb = XLSX.utils.book_new();
      const exportData = [
        ['Platform:', selectedPlatform],
        [
          'Date Range:',
          `${filteredWeeks[0]} to ${filteredWeeks[filteredWeeks.length - 1]}`,
        ],
        [],
        ['Week', ...filteredWeeks],
        ['Test Cases Total', ...getFilteredData(currentData.testCases.total)],
        ['Test Cases Passed', ...getFilteredData(currentData.testCases.passed)],
        ['Test Cases Failed', ...getFilteredData(currentData.testCases.failed)],
        [],
        ['Defect Status'],
        ['Open', ...getFilteredData(currentData.defects['Open'])],
        ['Fixed', ...getFilteredData(currentData.defects['Fixed'])],
        ['Closed', ...getFilteredData(currentData.defects['Closed'])],
        ['Fix Later', ...getFilteredData(currentData.defects['Fix Later'])],
        [],
        ['Priority Breakdown'],
        ['P1', ...getFilteredData(currentData.priority['P1'])],
        ['P2', ...getFilteredData(currentData.priority['P2'])],
        ['P3', ...getFilteredData(currentData.priority['P3'])],
        ['P4/P5', ...getFilteredData(currentData.priority['P4/P5'])],
        [],
        ['Age Analysis'],
        ['0-7 days', ...getFilteredData(currentData.age['0-7 days'])],
        ['8-14 days', ...getFilteredData(currentData.age['8-14 days'])],
        ['15-30 days', ...getFilteredData(currentData.age['15-30 days'])],
        ['30+ days', ...getFilteredData(currentData.age['30+ days'])],
      ];

      const ws = XLSX.utils.aoa_to_sheet(exportData);
      ws['!cols'] = [{ wch: 20 }, ...filteredWeeks.map(() => ({ wch: 12 }))];
      XLSX.utils.book_append_sheet(wb, ws, selectedPlatform);

      const wbout = XLSX.write(wb, { bookType: 'xlsx', type: 'array' });
      const blob = new Blob([wbout], {
        type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      });
      const url = window.URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = `${selectedPlatform}_Defects_Report.xlsx`;
      document.body.appendChild(a);
      a.click();

      setTimeout(() => {
        document.body.removeChild(a);
        window.URL.revokeObjectURL(url);
        setDownloading(false);
      }, 100);
    } catch (error) {
      console.error('Download error:', error);
      alert('Error downloading file.');
      setDownloading(false);
    }
  };

  const downloadScreenshot = async () => {
    setDownloadingScreenshot(true);
    try {
      const wasWeeklyDataHidden = !showWeeklyData;
      const wasStatusTableHidden = !showDefectStatusTable;

      if (wasWeeklyDataHidden) setShowWeeklyData(true);
      if (wasStatusTableHidden) setShowDefectStatusTable(true);

      await new Promise((resolve) => setTimeout(resolve, 200));

      const html2canvas = (await import('html2canvas')).default;
      const element = document.getElementById('dashboard-content');
      const canvas = await html2canvas(element, {
        scale: 2,
        backgroundColor: '#ffffff',
        logging: false,
        windowHeight: element.scrollHeight + 100,
        y: 0,
        scrollY: -window.scrollY,
      });

      if (wasWeeklyDataHidden) setShowWeeklyData(false);
      if (wasStatusTableHidden) setShowDefectStatusTable(false);

      canvas.toBlob((blob) => {
        const url = URL.createObjectURL(blob);
        const a = document.createElement('a');
        a.href = url;
        a.download = `${selectedPlatform}_Dashboard.png`;
        document.body.appendChild(a);
        a.click();
        document.body.removeChild(a);
        URL.revokeObjectURL(url);
        setDownloadingScreenshot(false);
      });
    } catch (error) {
      console.error('Screenshot error:', error);
      alert('Error capturing screenshot.');
      setDownloadingScreenshot(false);
    }
  };

  const printView = () => {
    // Temporarily show all tables for complete print
    const wasWeeklyDataHidden = !showWeeklyData;
    const wasStatusTableHidden = !showDefectStatusTable;

    if (wasWeeklyDataHidden) setShowWeeklyData(true);
    if (wasStatusTableHidden) setShowDefectStatusTable(true);

    // Small delay to ensure tables are rendered
    setTimeout(() => {
      window.print();

      // Restore previous state after printing
      setTimeout(() => {
        if (wasWeeklyDataHidden) setShowWeeklyData(false);
        if (wasStatusTableHidden) setShowDefectStatusTable(false);
      }, 100);
    }, 300);
  };

  const calculateTrendLine = (data) => {
    const n = data.length;
    let sumX = 0,
      sumY = 0,
      sumXY = 0,
      sumXX = 0;

    data.forEach((point, i) => {
      sumX += i;
      sumY += point.Fixed;
      sumXY += i * point.Fixed;
      sumXX += i * i;
    });

    const slope = (n * sumXY - sumX * sumY) / (n * sumXX - sumX * sumX);
    const intercept = (sumY - slope * sumX) / n;

    return data.map((_, i) => ({
      week: data[i].week,
      Predicted: Math.max(0, Math.round(slope * i + intercept)),
    }));
  };

  // FIXED: Found vs Fixed data
  const foundVsFixedData = filteredWeeks.map((week, idx) => {
    const totals = getTotals();
    return {
      week,
      Found: totals.found[idx],
      Fixed: totals.fixed[idx] + totals.closed[idx],
    };
  });

  const trendLine = calculateTrendLine(foundVsFixedData);

  // FIXED: Burndown chart data
  const burndownData = filteredWeeks.map((week, idx) => {
    const totals = getTotals();
    const totalDefects = totals.found[totals.found.length - 1];
    const ideal =
      totalDefects - (totalDefects / filteredWeeks.length) * (idx + 1);
    const remaining =
      totals.found[idx] - totals.fixed[idx] - totals.closed[idx];

    return {
      week,
      Ideal: Math.max(0, Math.round(ideal)),
      Actual: Math.max(0, remaining),
    };
  });

  const getDefectStatusBarData = () => {
    if (defectStatusChartView === 'weekly') {
      return filteredWeeks.map((week, idx) => {
        const globalIdx = startWeekIndex + idx;
        return {
          week,
          Open: currentData.defects['Open'][globalIdx],
          Fixed: currentData.defects['Fixed'][globalIdx],
          Closed: currentData.defects['Closed'][globalIdx],
          'Fix Later': currentData.defects['Fix Later'][globalIdx],
        };
      });
    } else {
      return filteredWeeks.map((week, idx) => {
        let cumulativeOpen = 0,
          cumulativeFixed = 0,
          cumulativeClosed = 0,
          cumulativeFixLater = 0;

        for (let i = 0; i <= idx; i++) {
          const globalIdx = startWeekIndex + i;
          cumulativeOpen += currentData.defects['Open'][globalIdx];
          cumulativeFixed += currentData.defects['Fixed'][globalIdx];
          cumulativeClosed += currentData.defects['Closed'][globalIdx];
          cumulativeFixLater += currentData.defects['Fix Later'][globalIdx];
        }

        return {
          week,
          Open: cumulativeOpen,
          Fixed: cumulativeFixed,
          Closed: cumulativeClosed,
          'Fix Later': cumulativeFixLater,
        };
      });
    }
  };

  const getSeverityData = () => {
    if (severityView === 'weekly') {
      const weekIdx = weeks.indexOf(severityWeek);
      return [
        { name: 'P1', value: currentData.priority['P1'][weekIdx] || 0 },
        { name: 'P2', value: currentData.priority['P2'][weekIdx] || 0 },
        { name: 'P3', value: currentData.priority['P3'][weekIdx] || 0 },
        { name: 'P4/P5', value: currentData.priority['P4/P5'][weekIdx] || 0 },
      ].filter((item) => item.value > 0);
    } else {
      const filteredP1 = getFilteredData(currentData.priority['P1']);
      const filteredP2 = getFilteredData(currentData.priority['P2']);
      const filteredP3 = getFilteredData(currentData.priority['P3']);
      const filteredP4P5 = getFilteredData(currentData.priority['P4/P5']);

      return [
        { name: 'P1', value: filteredP1.reduce((a, b) => a + b, 0) },
        { name: 'P2', value: filteredP2.reduce((a, b) => a + b, 0) },
        { name: 'P3', value: filteredP3.reduce((a, b) => a + b, 0) },
        { name: 'P4/P5', value: filteredP4P5.reduce((a, b) => a + b, 0) },
      ].filter((item) => item.value > 0);
    }
  };

  const getTestCaseData = () => {
    if (testCaseView === 'weekly') {
      const weekIdx = weeks.indexOf(testCaseWeek);
      const passed = currentData.testCases.passed[weekIdx] || 0;
      const failed = currentData.testCases.failed[weekIdx] || 0;
      return [
        { name: 'Passed', value: passed, color: '#10B981' },
        { name: 'Failed', value: failed, color: '#EF4444' },
      ].filter((item) => item.value > 0);
    } else {
      const filteredPassed = getFilteredData(currentData.testCases.passed);
      const filteredFailed = getFilteredData(currentData.testCases.failed);

      const passed = filteredPassed.reduce((a, b) => a + b, 0);
      const failed = filteredFailed.reduce((a, b) => a + b, 0);
      return [
        { name: 'Passed', value: passed, color: '#10B981' },
        { name: 'Failed', value: failed, color: '#EF4444' },
      ].filter((item) => item.value > 0);
    }
  };

  const getStatusData = () => {
    if (statusView === 'weekly') {
      const weekIdx = weeks.indexOf(statusWeek);
      return [
        { name: 'Open', value: currentData.defects['Open'][weekIdx] || 0 },
        { name: 'Fixed', value: currentData.defects['Fixed'][weekIdx] || 0 },
        { name: 'Closed', value: currentData.defects['Closed'][weekIdx] || 0 },
        {
          name: 'Fix Later',
          value: currentData.defects['Fix Later'][weekIdx] || 0,
        },
      ].filter((item) => item.value > 0);
    } else {
      const filteredOpen = getFilteredData(currentData.defects['Open']);
      const filteredFixed = getFilteredData(currentData.defects['Fixed']);
      const filteredClosed = getFilteredData(currentData.defects['Closed']);
      const filteredFixLater = getFilteredData(
        currentData.defects['Fix Later']
      );

      return [
        { name: 'Open', value: filteredOpen.reduce((a, b) => a + b, 0) },
        { name: 'Fixed', value: filteredFixed.reduce((a, b) => a + b, 0) },
        { name: 'Closed', value: filteredClosed.reduce((a, b) => a + b, 0) },
        {
          name: 'Fix Later',
          value: filteredFixLater.reduce((a, b) => a + b, 0),
        },
      ].filter((item) => item.value > 0);
    }
  };

  const getAgeData = () => {
    const weekIdx = weeks.indexOf('10-Nov-25');
    if (weekIdx === -1) return [];

    return [
      { name: '0-7 days', value: currentData.age['0-7 days'][weekIdx] || 0 },
      { name: '8-14 days', value: currentData.age['8-14 days'][weekIdx] || 0 },
      {
        name: '15-30 days',
        value: currentData.age['15-30 days'][weekIdx] || 0,
      },
      { name: '30+ days', value: currentData.age['30+ days'][weekIdx] || 0 },
    ].filter((item) => item.value > 0);
  };

  const severityColors = ['#DC2626', '#F97316', '#FBBF24', '#84CC16'];
  const statusColors = ['#EF4444', '#10B981', '#6366F1', '#F59E0B'];

  const InfoTooltip = ({ text }) => (
    <div className="relative inline-block ml-2">
      <svg
        className="w-4 h-4 text-gray-400 cursor-help inline"
        fill="none"
        stroke="currentColor"
        viewBox="0 0 24 24"
        onMouseEnter={() => setShowTooltip(text)}
        onMouseLeave={() => setShowTooltip(null)}
      >
        <path
          strokeLinecap="round"
          strokeLinejoin="round"
          strokeWidth={2}
          d="M13 16h-1v-4h-1m1-4h.01M21 12a9 9 0 11-18 0 9 9 0 0118 0z"
        />
      </svg>
      {showTooltip === text && (
        <div className="absolute z-50 w-80 p-3 text-sm bg-gray-900 text-white rounded-lg shadow-2xl -top-2 left-6 whitespace-pre-line">
          {text}
        </div>
      )}
    </div>
  );

  const HealthBadge = () => {
    const colors = {
      good: 'bg-green-100 text-green-800 border-green-300',
      warning: 'bg-yellow-100 text-yellow-800 border-yellow-300',
      critical: 'bg-red-100 text-red-800 border-red-300',
    };

    const icons = {
      good: '✓',
      warning: '⚠',
      critical: '✕',
    };

    const healthTooltip = `Health Score Calculation:
    • Starts at 100 points
    • Pass Rate < 90%: -30 points
    • P1 Defects > 2: -20 points
    • Currently Open > 10: -20 points
    • Defects > 30 days old: -15 points
    • MTTR > 14 days: -15 points
    
    Score ≥80: Good ✓
    Score 60-79: Warning ⚠
    Score <60: Critical ✕`;

    return (
      <div className="inline-flex items-center">
        <div
          className={`inline-flex items-center px-3 py-1 rounded-full border ${
            colors[metrics.healthStatus]
          }`}
        >
          <span className="font-bold mr-1">{icons[metrics.healthStatus]}</span>
          <span className="text-sm font-semibold capitalize">
            {metrics.healthStatus}
          </span>
          <span className="text-xs ml-2">({metrics.healthScore}/100)</span>
        </div>
        <InfoTooltip text={healthTooltip} />
      </div>
    );
  };

  // Compare platforms view
  if (compareMode) {
    const platforms = ['Firmware', 'Hardware', 'Vision Platform'];
    const comparisonData = platforms.map((platform) => {
      const data = platformData[platform];
      const totalOpen = data.defects['Open'].reduce((a, b) => a + b, 0);
      const totalFixed = data.defects['Fixed'].reduce((a, b) => a + b, 0);
      const totalClosed = data.defects['Closed'].reduce((a, b) => a + b, 0);
      const totalTests = data.testCases.total.reduce((a, b) => a + b, 0);
      const passedTests = data.testCases.passed.reduce((a, b) => a + b, 0);
      const passRate =
        totalTests > 0 ? ((passedTests / totalTests) * 100).toFixed(1) : 0;
      const totalP1 = data.priority['P1'].reduce((a, b) => a + b, 0);

      return {
        name: platform,
        'Total Open': totalOpen,
        'Total Fixed': totalFixed,
        'Total Closed': totalClosed,
        'Pass Rate': parseFloat(passRate),
        'P1 Defects': totalP1,
        Remaining: totalOpen - totalFixed - totalClosed,
      };
    });

    return (
      <div className="min-h-screen bg-gradient-to-br from-blue-50 to-indigo-100 p-8">
        <div className="max-w-7xl mx-auto">
          <div className="bg-white rounded-lg shadow-xl p-8">
            <div className="flex justify-between items-center mb-6">
              <h1 className="text-3xl font-bold text-gray-900">
                Platform Comparison
              </h1>
              <button
                onClick={() => setCompareMode(false)}
                className="bg-gray-600 hover:bg-gray-700 text-white px-6 py-2 rounded-lg"
              >
                Back to Dashboard
              </button>
            </div>

            <div className="grid grid-cols-1 md:grid-cols-2 gap-6 mb-6">
              <div className="bg-gray-50 p-6 rounded-lg">
                <h2 className="text-xl font-semibold mb-4">
                  Defects by Platform
                </h2>
                <ResponsiveContainer width="100%" height={300}>
                  <BarChart data={comparisonData}>
                    <CartesianGrid strokeDasharray="3 3" />
                    <XAxis dataKey="name" />
                    <YAxis />
                    <Tooltip />
                    <Legend />
                    <Bar dataKey="Total Open" fill="#EF4444" />
                    <Bar dataKey="Total Fixed" fill="#10B981" />
                    <Bar dataKey="Total Closed" fill="#6366F1" />
                  </BarChart>
                </ResponsiveContainer>
              </div>

              <div className="bg-gray-50 p-6 rounded-lg">
                <h2 className="text-xl font-semibold mb-4">
                  Pass Rate Comparison
                </h2>
                <ResponsiveContainer width="100%" height={300}>
                  <BarChart data={comparisonData}>
                    <CartesianGrid strokeDasharray="3 3" />
                    <XAxis dataKey="name" />
                    <YAxis domain={[0, 100]} />
                    <Tooltip />
                    <Bar dataKey="Pass Rate" fill="#3B82F6" />
                  </BarChart>
                </ResponsiveContainer>
              </div>

              <div className="bg-gray-50 p-6 rounded-lg">
                <h2 className="text-xl font-semibold mb-4">
                  Critical Defects (P1)
                </h2>
                <ResponsiveContainer width="100%" height={300}>
                  <BarChart data={comparisonData}>
                    <CartesianGrid strokeDasharray="3 3" />
                    <XAxis dataKey="name" />
                    <YAxis />
                    <Tooltip />
                    <Bar dataKey="P1 Defects" fill="#DC2626" />
                  </BarChart>
                </ResponsiveContainer>
              </div>

              <div className="bg-gray-50 p-6 rounded-lg">
                <h2 className="text-xl font-semibold mb-4">
                  Remaining Open Defects
                </h2>
                <ResponsiveContainer width="100%" height={300}>
                  <BarChart data={comparisonData}>
                    <CartesianGrid strokeDasharray="3 3" />
                    <XAxis dataKey="name" />
                    <YAxis />
                    <Tooltip />
                    <Bar dataKey="Remaining" fill="#F59E0B" />
                  </BarChart>
                </ResponsiveContainer>
              </div>
            </div>

            <div className="bg-gray-50 p-6 rounded-lg">
              <h2 className="text-xl font-semibold mb-4">
                Detailed Comparison Table
              </h2>
              <table className="min-w-full border">
                <thead className="bg-gray-100">
                  <tr>
                    <th className="border px-4 py-2">Platform</th>
                    <th className="border px-4 py-2">Total Open</th>
                    <th className="border px-4 py-2">Total Fixed</th>
                    <th className="border px-4 py-2">Total Closed</th>
                    <th className="border px-4 py-2">Remaining</th>
                    <th className="border px-4 py-2">P1 Defects</th>
                    <th className="border px-4 py-2">Pass Rate</th>
                  </tr>
                </thead>
                <tbody>
                  {comparisonData.map((row, idx) => (
                    <tr
                      key={idx}
                      className={idx % 2 === 0 ? 'bg-white' : 'bg-gray-50'}
                    >
                      <td className="border px-4 py-2 font-semibold">
                        {row.name}
                      </td>
                      <td className="border px-4 py-2 text-center">
                        {row['Total Open']}
                      </td>
                      <td className="border px-4 py-2 text-center">
                        {row['Total Fixed']}
                      </td>
                      <td className="border px-4 py-2 text-center">
                        {row['Total Closed']}
                      </td>
                      <td className="border px-4 py-2 text-center">
                        {row.Remaining}
                      </td>
                      <td className="border px-4 py-2 text-center">
                        {row['P1 Defects']}
                      </td>
                      <td className="border px-4 py-2 text-center">
                        {row['Pass Rate']}%
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </div>
        </div>
      </div>
    );
  }

  // Executive Dashboard View
  if (viewMode === 'executive') {
    return (
      <div className="min-h-screen bg-gradient-to-br from-blue-50 to-indigo-100 p-8">
        <div className="max-w-7xl mx-auto">
          <div
            id="dashboard-content"
            className="bg-white rounded-lg shadow-xl p-8"
          >
            <div className="flex justify-between items-center mb-6">
              <div>
                <h1 className="text-3xl font-bold text-gray-900">
                  Executive Summary - {selectedPlatform}
                </h1>
                <div className="flex items-center space-x-3 mt-2">
                  <HealthBadge />
                  <span className="text-sm text-gray-600">
                    {filteredWeeks[0]} to{' '}
                    {filteredWeeks[filteredWeeks.length - 1]}
                  </span>
                </div>
              </div>
              <div className="flex space-x-3">
                <select
                  value={selectedPlatform}
                  onChange={(e) => setSelectedPlatform(e.target.value)}
                  className="border rounded px-4 py-2"
                >
                  <option value="Firmware">Firmware</option>
                  <option value="Hardware">Hardware</option>
                  <option value="Vision Platform">Vision Platform</option>
                </select>
                <button
                  onClick={() => setViewMode('full')}
                  className="bg-gray-600 hover:bg-gray-700 text-white px-6 py-2 rounded-lg"
                >
                  Full Dashboard
                </button>
                <button
                  onClick={printView}
                  className="bg-blue-600 hover:bg-blue-700 text-white px-6 py-2 rounded-lg"
                >
                  Print
                </button>
                <button
                  onClick={downloadScreenshot}
                  className="bg-purple-600 hover:bg-purple-700 text-white px-6 py-2 rounded-lg"
                >
                  Screenshot
                </button>
              </div>
            </div>

            {/* Key Insights Panel */}
            <div className="mb-6 bg-gradient-to-r from-blue-50 to-indigo-50 p-4 rounded-lg border border-blue-200">
              <h3 className="font-semibold text-gray-900 mb-3 flex items-center">
                <svg
                  className="w-5 h-5 mr-2 text-blue-600"
                  fill="none"
                  stroke="currentColor"
                  viewBox="0 0 24 24"
                >
                  <path
                    strokeLinecap="round"
                    strokeLinejoin="round"
                    strokeWidth={2}
                    d="M13 16h-1v-4h-1m1-4h.01M21 12a9 9 0 11-18 0 9 9 0 0118 0z"
                  />
                </svg>
                Key Insights & Action Items
              </h3>
              <div className="grid grid-cols-1 md:grid-cols-2 gap-3">
                {insights.map((insight, idx) => {
                  const colors = {
                    success: 'bg-green-50 border-green-300 text-green-800',
                    warning: 'bg-yellow-50 border-yellow-300 text-yellow-800',
                    critical: 'bg-red-50 border-red-300 text-red-800',
                    info: 'bg-blue-50 border-blue-300 text-blue-800',
                  };
                  return (
                    <div
                      key={idx}
                      className={`p-3 rounded border ${colors[insight.type]}`}
                    >
                      <div className="text-sm font-medium">{insight.text}</div>
                    </div>
                  );
                })}
              </div>
            </div>

            {/* Executive Metrics */}
            <div className="grid grid-cols-1 md:grid-cols-4 gap-4 mb-8">
              <div className="bg-gradient-to-br from-blue-50 to-blue-100 p-6 rounded-lg border-l-4 border-blue-500">
                <div className="text-blue-800 text-sm font-medium">
                  Test Success Rate
                </div>
                <div className="text-4xl font-bold text-blue-900">
                  {metrics.passRate}%
                </div>
                <InfoTooltip text="Percentage of test cases that passed" />
              </div>
              <div className="bg-gradient-to-br from-green-50 to-green-100 p-6 rounded-lg border-l-4 border-green-500">
                <div className="text-green-800 text-sm font-medium">
                  Remaining Open
                </div>
                <div className="text-4xl font-bold text-green-900">
                  {metrics.remainingOpen}
                </div>
                <div
                  className={`text-sm ${
                    metrics.openChange > 0 ? 'text-red-600' : 'text-green-600'
                  }`}
                >
                  {metrics.openChange > 0 ? '↑' : '↓'}{' '}
                  {Math.abs(metrics.openChange)} vs last week
                </div>
              </div>
              <div className="bg-gradient-to-br from-purple-50 to-purple-100 p-6 rounded-lg border-l-4 border-purple-500">
                <div className="text-purple-800 text-sm font-medium">
                  MTTR (Days)
                </div>
                <div className="text-4xl font-bold text-purple-900">
                  {metrics.mttr}
                </div>
                <InfoTooltip text="Mean Time to Resolution - average days to fix a defect" />
              </div>
              <div className="bg-gradient-to-br from-red-50 to-red-100 p-6 rounded-lg border-l-4 border-red-500">
                <div className="text-red-800 text-sm font-medium">
                  Critical (P1)
                </div>
                <div className="text-4xl font-bold text-red-900">
                  {metrics.totalP1}
                </div>
                <div className="text-sm text-red-800">
                  {metrics.criticalPercentage}% of total
                </div>
              </div>
            </div>

            {/* All Charts Grid */}
            <div className="grid grid-cols-1 md:grid-cols-2 gap-6 mb-8">
              {/* Defect Status by Week Bar Chart */}
              <div className="bg-gray-50 p-6 rounded-lg">
                <h2 className="text-xl font-semibold mb-4">
                  Defect Status by Week
                </h2>
                <ResponsiveContainer width="100%" height={300}>
                  <BarChart data={getDefectStatusBarData()}>
                    <CartesianGrid strokeDasharray="3 3" />
                    <XAxis dataKey="week" />
                    <YAxis />
                    <Tooltip />
                    <Legend />
                    <Bar dataKey="Open" fill="#EF4444" />
                    <Bar dataKey="Fixed" fill="#10B981" />
                    <Bar dataKey="Closed" fill="#6366F1" />
                    <Bar dataKey="Fix Later" fill="#F59E0B" />
                  </BarChart>
                </ResponsiveContainer>
              </div>

              {/* Priority Breakdown */}
              <div className="bg-gray-50 p-6 rounded-lg">
                <h2 className="text-xl font-semibold mb-4">
                  Priority Breakdown
                </h2>
                <ResponsiveContainer width="100%" height={300}>
                  <PieChart>
                    <Pie
                      data={getSeverityData()}
                      cx="50%"
                      cy="50%"
                      labelLine={true}
                      label={({ name, value }) => `${name}: ${value}`}
                      outerRadius={100}
                      fill="#8884d8"
                      dataKey="value"
                    >
                      {getSeverityData().map((entry, index) => (
                        <Cell
                          key={`cell-${index}`}
                          fill={severityColors[index % severityColors.length]}
                        />
                      ))}
                    </Pie>
                    <Tooltip />
                    <Legend />
                  </PieChart>
                </ResponsiveContainer>
              </div>

              {/* Test Case Results */}
              <div className="bg-gray-50 p-6 rounded-lg">
                <h2 className="text-xl font-semibold mb-4">
                  Test Case Results
                </h2>
                <ResponsiveContainer width="100%" height={300}>
                  <PieChart>
                    <Pie
                      data={getTestCaseData()}
                      cx="50%"
                      cy="50%"
                      labelLine={true}
                      label={({ name, value }) => `${name}: ${value}`}
                      outerRadius={100}
                      fill="#8884d8"
                      dataKey="value"
                    >
                      {getTestCaseData().map((entry, index) => (
                        <Cell key={`cell-${index}`} fill={entry.color} />
                      ))}
                    </Pie>
                    <Tooltip />
                    <Legend />
                  </PieChart>
                </ResponsiveContainer>
              </div>

              {/* Defect Status Distribution */}
              <div className="bg-gray-50 p-6 rounded-lg">
                <h2 className="text-xl font-semibold mb-4">
                  Defect Status Distribution
                </h2>
                <ResponsiveContainer width="100%" height={300}>
                  <PieChart>
                    <Pie
                      data={getStatusData()}
                      cx="50%"
                      cy="50%"
                      labelLine={true}
                      label={({ name, value }) => `${name}: ${value}`}
                      outerRadius={100}
                      fill="#8884d8"
                      dataKey="value"
                    >
                      {getStatusData().map((entry, index) => (
                        <Cell
                          key={`cell-${index}`}
                          fill={statusColors[index % statusColors.length]}
                        />
                      ))}
                    </Pie>
                    <Tooltip />
                    <Legend />
                  </PieChart>
                </ResponsiveContainer>
              </div>

              {/* Age Analysis */}
              <div className="bg-gray-50 p-6 rounded-lg">
                <h2 className="text-xl font-semibold mb-4">Age Analysis</h2>
                <ResponsiveContainer width="100%" height={300}>
                  <PieChart>
                    <Pie
                      data={getAgeData()}
                      cx="50%"
                      cy="50%"
                      labelLine={true}
                      label={({ name, value }) => `${name}: ${value}`}
                      outerRadius={100}
                      fill="#8884d8"
                      dataKey="value"
                    >
                      {getAgeData().map((entry, index) => (
                        <Cell
                          key={`cell-${index}`}
                          fill={
                            ['#10B981', '#FBBF24', '#F97316', '#DC2626'][index]
                          }
                        />
                      ))}
                    </Pie>
                    <Tooltip />
                    <Legend />
                  </PieChart>
                </ResponsiveContainer>
              </div>

              {/* Burndown Chart */}
              <div className="bg-gray-50 p-6 rounded-lg">
                <div className="flex items-center mb-4">
                  <h2 className="text-xl font-semibold text-gray-800">
                    Burndown Chart
                  </h2>
                  <InfoTooltip text="Shows ideal vs actual defect resolution rate. Ideal line (dashed) shows expected progress at constant pace. Actual line (solid) shows real remaining work. If actual is above ideal, you're behind schedule. If below, you're ahead." />
                </div>
                <ResponsiveContainer width="100%" height={300}>
                  <LineChart data={burndownData}>
                    <CartesianGrid strokeDasharray="3 3" />
                    <XAxis dataKey="week" />
                    <YAxis />
                    <Tooltip />
                    <Legend />
                    <Line
                      type="monotone"
                      dataKey="Ideal"
                      stroke="#9CA3AF"
                      strokeDasharray="5 5"
                      strokeWidth={2}
                    />
                    <Line
                      type="monotone"
                      dataKey="Actual"
                      stroke="#EF4444"
                      strokeWidth={3}
                      dot={{ fill: '#EF4444', r: 6 }}
                    />
                  </LineChart>
                </ResponsiveContainer>
              </div>

              {/* Priority Trend */}
              <div className="bg-gray-50 p-6 rounded-lg">
                <h2 className="text-xl font-semibold mb-4">
                  Priority Trend Over Time
                </h2>
                <ResponsiveContainer width="100%" height={300}>
                  <BarChart
                    data={filteredWeeks.map((week, idx) => {
                      const globalIdx = startWeekIndex + idx;
                      return {
                        week,
                        P1: currentData.priority['P1'][globalIdx],
                        P2: currentData.priority['P2'][globalIdx],
                        P3: currentData.priority['P3'][globalIdx],
                        'P4/P5': currentData.priority['P4/P5'][globalIdx],
                      };
                    })}
                  >
                    <CartesianGrid strokeDasharray="3 3" />
                    <XAxis dataKey="week" />
                    <YAxis />
                    <Tooltip />
                    <Legend />
                    <Bar dataKey="P1" stackId="a" fill="#DC2626" />
                    <Bar dataKey="P2" stackId="a" fill="#F97316" />
                    <Bar dataKey="P3" stackId="a" fill="#FBBF24" />
                    <Bar dataKey="P4/P5" stackId="a" fill="#84CC16" />
                  </BarChart>
                </ResponsiveContainer>
              </div>
            </div>

            {/* Found vs Fixed */}
            <div className="bg-gray-50 p-6 rounded-lg mb-8">
              <div className="flex items-center mb-4">
                <h2 className="text-xl font-semibold text-gray-800">
                  Defects Found vs Fixed with Trend
                </h2>
                <InfoTooltip text="Shows cumulative defects found (red) vs fixed (green). The Predicted line (blue dashed) uses linear regression to forecast future trends based on historical fix rate. This helps predict when all defects might be resolved." />
              </div>
              <ResponsiveContainer width="100%" height={400}>
                <ComposedChart data={foundVsFixedData}>
                  <CartesianGrid strokeDasharray="3 3" />
                  <XAxis dataKey="week" />
                  <YAxis />
                  <Tooltip />
                  <Legend />
                  <Line
                    type="monotone"
                    dataKey="Found"
                    stroke="#EF4444"
                    strokeWidth={3}
                  />
                  <Line
                    type="monotone"
                    dataKey="Fixed"
                    stroke="#10B981"
                    strokeWidth={3}
                  />
                  <Line
                    type="monotone"
                    data={trendLine}
                    dataKey="Predicted"
                    stroke="#3B82F6"
                    strokeDasharray="5 5"
                    strokeWidth={2}
                  />
                </ComposedChart>
              </ResponsiveContainer>
            </div>

            {/* Defect Status Table */}
            <div className="mb-8">
              <div className="flex items-center justify-between mb-4">
                <h2 className="text-xl font-semibold text-gray-800">
                  Defect Status
                </h2>
                <button
                  onClick={() =>
                    setShowDefectStatusTable(!showDefectStatusTable)
                  }
                  className="bg-gray-600 hover:bg-gray-700 text-white px-4 py-2 rounded-lg text-sm flex items-center space-x-2"
                >
                  <span>{showDefectStatusTable ? 'Hide' : 'Show'} Table</span>
                  <svg
                    className={`w-4 h-4 transform transition-transform ${
                      showDefectStatusTable ? 'rotate-180' : ''
                    }`}
                    fill="none"
                    stroke="currentColor"
                    viewBox="0 0 24 24"
                  >
                    <path
                      strokeLinecap="round"
                      strokeLinejoin="round"
                      strokeWidth={2}
                      d="M19 9l-7 7-7-7"
                    />
                  </svg>
                </button>
              </div>

              {showDefectStatusTable && (
                <div className="overflow-x-auto">
                  <table className="min-w-full divide-y divide-gray-200 border">
                    <thead className="bg-gray-50">
                      <tr>
                        <th className="px-6 py-3 text-left text-xs font-medium text-gray-700 uppercase border">
                          Status
                        </th>
                        {filteredWeeks.map((week, idx) => (
                          <th
                            key={idx}
                            className="px-6 py-3 text-center text-xs font-medium text-gray-700 uppercase border"
                          >
                            {week}
                          </th>
                        ))}
                      </tr>
                    </thead>
                    <tbody className="bg-white divide-y divide-gray-200">
                      {Object.keys(currentData.defects).map(
                        (status, statusIdx) => {
                          let bgColor =
                            status === 'Open'
                              ? 'bg-yellow-50'
                              : status === 'Fixed'
                              ? 'bg-green-50'
                              : status === 'Closed'
                              ? 'bg-blue-50'
                              : 'bg-orange-50';
                          return (
                            <tr key={statusIdx} className={bgColor}>
                              <td className="px-6 py-4 whitespace-nowrap text-sm font-semibold text-gray-900 border">
                                {status}
                              </td>
                              {filteredWeeks.map((_, idx) => {
                                const globalIdx = startWeekIndex + idx;
                                return (
                                  <td
                                    key={idx}
                                    className="px-6 py-4 whitespace-nowrap text-sm text-gray-700 border text-center"
                                  >
                                    {currentData.defects[status][globalIdx]}
                                  </td>
                                );
                              })}
                            </tr>
                          );
                        }
                      )}
                    </tbody>
                  </table>
                </div>
              )}
            </div>

            {/* Weekly Tracking Data */}
            <div className="mb-8">
              <div className="flex items-center justify-between mb-4">
                <div className="flex items-center">
                  <h2 className="text-xl font-semibold text-gray-800">
                    Weekly Tracking Data
                  </h2>
                  <InfoTooltip text="All data shown is cumulative - each week includes the sum of all previous weeks plus the current week's data" />
                </div>
                <button
                  onClick={() => setShowWeeklyData(!showWeeklyData)}
                  className="bg-gray-600 hover:bg-gray-700 text-white px-4 py-2 rounded-lg text-sm flex items-center space-x-2"
                >
                  <span>{showWeeklyData ? 'Hide' : 'Show'} Data</span>
                  <svg
                    className={`w-4 h-4 transform transition-transform ${
                      showWeeklyData ? 'rotate-180' : ''
                    }`}
                    fill="none"
                    stroke="currentColor"
                    viewBox="0 0 24 24"
                  >
                    <path
                      strokeLinecap="round"
                      strokeLinejoin="round"
                      strokeWidth={2}
                      d="M19 9l-7 7-7-7"
                    />
                  </svg>
                </button>
              </div>

              {showWeeklyData && (
                <div className="overflow-x-auto">
                  <table className="min-w-full divide-y divide-gray-200 border">
                    <thead className="bg-gray-50">
                      <tr>
                        <th className="px-4 py-3 text-left text-xs font-medium text-gray-700 uppercase border">
                          Category
                        </th>
                        {filteredWeeks.map((week, idx) => (
                          <th
                            key={idx}
                            className="px-4 py-3 text-center text-xs font-medium text-gray-700 uppercase border"
                          >
                            {week}
                          </th>
                        ))}
                      </tr>
                    </thead>
                    <tbody className="bg-white divide-y divide-gray-200">
                      <tr className="bg-blue-50">
                        <td className="px-4 py-2 font-semibold text-sm text-gray-900 border">
                          Total Test Cases
                        </td>
                        {filteredWeeks.map((_, idx) => {
                          const globalIdx = startWeekIndex + idx;
                          return (
                            <td
                              key={idx}
                              className="px-4 py-2 text-center text-sm text-gray-700 border"
                            >
                              {currentData.testCases.total[globalIdx]}
                            </td>
                          );
                        })}
                      </tr>
                      <tr className="bg-green-50">
                        <td className="px-4 py-2 font-semibold text-sm text-gray-900 border">
                          Test Cases Passed
                        </td>
                        {filteredWeeks.map((_, idx) => {
                          const globalIdx = startWeekIndex + idx;
                          return (
                            <td
                              key={idx}
                              className="px-4 py-2 text-center text-sm text-gray-700 border"
                            >
                              {currentData.testCases.passed[globalIdx]}
                            </td>
                          );
                        })}
                      </tr>
                      <tr className="bg-red-50">
                        <td className="px-4 py-2 font-semibold text-sm text-gray-900 border">
                          Test Cases Failed
                        </td>
                        {filteredWeeks.map((_, idx) => {
                          const globalIdx = startWeekIndex + idx;
                          return (
                            <td
                              key={idx}
                              className="px-4 py-2 text-center text-sm text-gray-700 border"
                            >
                              {currentData.testCases.failed[globalIdx]}
                            </td>
                          );
                        })}
                      </tr>
                      {Object.keys(currentData.priority).map((priority) => (
                        <tr key={priority} className="bg-orange-50">
                          <td className="px-4 py-2 font-semibold text-sm text-gray-900 border">
                            Priority {priority}
                          </td>
                          {filteredWeeks.map((_, idx) => {
                            const globalIdx = startWeekIndex + idx;
                            return (
                              <td
                                key={idx}
                                className="px-4 py-2 text-center text-sm text-gray-700 border"
                              >
                                {currentData.priority[priority][globalIdx]}
                              </td>
                            );
                          })}
                        </tr>
                      ))}
                      {Object.keys(currentData.age).map((ageRange) => (
                        <tr key={ageRange} className="bg-purple-50">
                          <td className="px-4 py-2 font-semibold text-sm text-gray-900 border">
                            Age {ageRange}
                          </td>
                          {filteredWeeks.map((_, idx) => {
                            const globalIdx = startWeekIndex + idx;
                            return (
                              <td
                                key={idx}
                                className="px-4 py-2 text-center text-sm text-gray-700 border"
                              >
                                {currentData.age[ageRange][globalIdx]}
                              </td>
                            );
                          })}
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              )}
            </div>
          </div>
        </div>
      </div>
    );
  }

  // Main Dashboard (Full view)
  return (
    <div className="min-h-screen bg-gradient-to-br from-blue-50 to-indigo-100 p-8">
      <div className="max-w-7xl mx-auto">
        <div
          id="dashboard-content"
          className="bg-white rounded-lg shadow-xl p-8"
        >
          {/* Header */}
          <div className="flex items-center justify-between mb-6">
            <div>
              <h1 className="text-3xl font-bold text-gray-900">
                Defect Tracking Dashboard
              </h1>
              <div className="flex items-center space-x-2 mt-2">
                <HealthBadge />
              </div>
            </div>
            <div className="flex flex-wrap gap-2">
              <select
                value={viewMode}
                onChange={(e) => setViewMode(e.target.value)}
                className="border rounded px-3 py-2 text-sm"
              >
                <option value="full">Full View</option>
                <option value="executive">Executive</option>
              </select>
              <button
                onClick={() => setCompareMode(true)}
                className="bg-teal-600 hover:bg-teal-700 text-white px-4 py-2 rounded-lg text-sm"
              >
                Compare
              </button>
              <select
                value={selectedPlatform}
                onChange={(e) => setSelectedPlatform(e.target.value)}
                className="border rounded px-4 py-2 text-sm"
              >
                <option value="Firmware">Firmware</option>
                <option value="Hardware">Hardware</option>
                <option value="Vision Platform">Vision Platform</option>
              </select>
              <div className="relative">
                <button
                  onClick={() => setShowDateRangePicker(!showDateRangePicker)}
                  className="bg-blue-600 hover:bg-blue-700 text-white px-4 py-2 rounded-lg text-sm"
                >
                  📅{' '}
                  {dateRangePreset === 'all'
                    ? 'All Weeks'
                    : dateRangePreset === 'last4'
                    ? 'Last 4 Weeks'
                    : dateRangePreset === 'quarter'
                    ? 'Quarter'
                    : 'Half Year'}
                </button>
                {showDateRangePicker && (
                  <div className="absolute right-0 mt-2 w-64 bg-white rounded-lg shadow-xl p-4 z-50 border">
                    <h3 className="font-semibold mb-3 text-gray-900">
                      Quick Filters
                    </h3>
                    <div className="space-y-2">
                      <button
                        onClick={() => {
                          applyDateRangePreset('all');
                          setShowDateRangePicker(false);
                        }}
                        className={`w-full text-left px-3 py-2 rounded ${
                          dateRangePreset === 'all'
                            ? 'bg-blue-100 text-blue-800'
                            : 'hover:bg-gray-100'
                        }`}
                      >
                        All Weeks ({weeks.length})
                      </button>
                      <button
                        onClick={() => {
                          applyDateRangePreset('last4');
                          setShowDateRangePicker(false);
                        }}
                        className={`w-full text-left px-3 py-2 rounded ${
                          dateRangePreset === 'last4'
                            ? 'bg-blue-100 text-blue-800'
                            : 'hover:bg-gray-100'
                        }`}
                      >
                        Last 4 Weeks
                      </button>
                      <button
                        onClick={() => {
                          applyDateRangePreset('quarter');
                          setShowDateRangePicker(false);
                        }}
                        className={`w-full text-left px-3 py-2 rounded ${
                          dateRangePreset === 'quarter'
                            ? 'bg-blue-100 text-blue-800'
                            : 'hover:bg-gray-100'
                        }`}
                      >
                        Current Quarter (13 weeks)
                      </button>
                      <button
                        onClick={() => {
                          applyDateRangePreset('half');
                          setShowDateRangePicker(false);
                        }}
                        className={`w-full text-left px-3 py-2 rounded ${
                          dateRangePreset === 'half'
                            ? 'bg-blue-100 text-blue-800'
                            : 'hover:bg-gray-100'
                        }`}
                      >
                        Half Year (26 weeks)
                      </button>
                    </div>
                    <div className="mt-3 pt-3 border-t">
                      <p className="text-xs text-gray-600 mb-2">Active Range</p>
                      <div className="text-xs text-gray-700 bg-gray-50 p-2 rounded">
                        {filteredWeeks[0]} to{' '}
                        {filteredWeeks[filteredWeeks.length - 1]} (
                        {filteredWeeks.length} weeks)
                      </div>
                    </div>
                  </div>
                )}
              </div>
              {editMode ? (
                <button
                  onClick={() => setEditMode(false)}
                  className="bg-orange-600 hover:bg-orange-700 text-white px-4 py-2 rounded-lg text-sm"
                >
                  View Mode
                </button>
              ) : (
                <button
                  onClick={() => setEditMode(true)}
                  className="bg-green-600 hover:bg-green-700 text-white px-4 py-2 rounded-lg text-sm"
                >
                  Edit Mode
                </button>
              )}
              <button
                onClick={downloadExcel}
                disabled={downloading}
                className="bg-indigo-600 hover:bg-indigo-700 text-white px-4 py-2 rounded-lg text-sm"
              >
                {downloading ? '...' : 'Excel'}
              </button>
              <button
                onClick={printView}
                className="bg-blue-600 hover:bg-blue-700 text-white px-4 py-2 rounded-lg text-sm"
              >
                Print
              </button>
              <button
                onClick={downloadScreenshot}
                disabled={downloadingScreenshot}
                className="bg-purple-600 hover:bg-purple-700 text-white px-4 py-2 rounded-lg text-sm"
              >
                {downloadingScreenshot ? '...' : 'Screenshot'}
              </button>
            </div>
          </div>

          {/* Edit Mode Controls */}
          {editMode && (
            <div className="mb-6 p-4 bg-orange-50 rounded-lg border-l-4 border-orange-400">
              <h3 className="font-semibold text-orange-900 mb-3">
                Manage Weeks
              </h3>
              <div className="flex space-x-3">
                <input
                  type="text"
                  value={newWeek}
                  onChange={(e) => setNewWeek(e.target.value)}
                  placeholder="e.g., 10-Nov-25"
                  className="flex-1 px-4 py-2 border rounded"
                />
                <button
                  onClick={addNewWeek}
                  className="bg-green-600 hover:bg-green-700 text-white px-6 py-2 rounded font-semibold"
                >
                  Add Week
                </button>
                <button
                  onClick={removeLastWeek}
                  className="bg-red-600 hover:bg-red-700 text-white px-6 py-2 rounded font-semibold"
                >
                  Remove Last
                </button>
              </div>
            </div>
          )}

          {/* Key Insights Panel */}
          <div className="mb-6 bg-gradient-to-r from-blue-50 to-indigo-50 p-4 rounded-lg border border-blue-200">
            <h3 className="font-semibold text-gray-900 mb-3 flex items-center">
              <svg
                className="w-5 h-5 mr-2 text-blue-600"
                fill="none"
                stroke="currentColor"
                viewBox="0 0 24 24"
              >
                <path
                  strokeLinecap="round"
                  strokeLinejoin="round"
                  strokeWidth={2}
                  d="M13 16h-1v-4h-1m1-4h.01M21 12a9 9 0 11-18 0 9 9 0 0118 0z"
                />
              </svg>
              Key Insights
            </h3>
            <div className="grid grid-cols-1 md:grid-cols-3 gap-3">
              {insights.map((insight, idx) => {
                const colors = {
                  success: 'bg-green-50 border-green-300 text-green-800',
                  warning: 'bg-yellow-50 border-yellow-300 text-yellow-800',
                  critical: 'bg-red-50 border-red-300 text-red-800',
                  info: 'bg-blue-50 border-blue-300 text-blue-800',
                };
                return (
                  <div
                    key={idx}
                    className={`p-3 rounded border ${colors[insight.type]}`}
                  >
                    <div className="text-sm font-medium">{insight.text}</div>
                  </div>
                );
              })}
            </div>
          </div>

          {/* Metrics */}
          <div className="grid grid-cols-1 md:grid-cols-4 gap-6 mb-8">
            <div className="bg-gradient-to-br from-blue-50 to-blue-100 p-6 rounded-lg border-l-4 border-blue-500">
              <div className="flex items-center">
                <span className="text-sm font-medium text-blue-800">
                  Test Success Rate
                </span>
                <InfoTooltip text="Percentage of test cases that passed successfully" />
              </div>
              <div className="text-3xl font-bold text-blue-900">
                {metrics.passRate}%
              </div>
            </div>

            <div className="bg-gradient-to-br from-green-50 to-green-100 p-6 rounded-lg border-l-4 border-green-500">
              <div className="flex items-center">
                <span className="text-sm font-medium text-green-800">
                  Total Fixed
                </span>
                <InfoTooltip text="Total defects that have been fixed" />
              </div>
              <div className="text-3xl font-bold text-green-900">
                {metrics.totalFixed}
              </div>
              <div
                className={`text-sm ${
                  metrics.fixedChange > 0 ? 'text-green-600' : 'text-red-600'
                }`}
              >
                {metrics.fixedChange > 0 ? '↑' : '↓'}{' '}
                {Math.abs(metrics.fixedChange)} vs last week
              </div>
            </div>

            <div className="bg-gradient-to-br from-purple-50 to-purple-100 p-6 rounded-lg border-l-4 border-purple-500">
              <div className="flex items-center">
                <span className="text-sm font-medium text-purple-800">
                  MTTR (Days)
                </span>
                <InfoTooltip text="Mean Time to Resolution - average days per defect fix" />
              </div>
              <div className="text-3xl font-bold text-purple-900">
                {metrics.mttr}
              </div>
            </div>

            <div className="bg-gradient-to-br from-red-50 to-red-100 p-6 rounded-lg border-l-4 border-red-500">
              <div className="flex items-center">
                <span className="text-sm font-medium text-red-800">
                  Remaining Open
                </span>
                <InfoTooltip text="Defects still open and not yet resolved" />
              </div>
              <div className="text-3xl font-bold text-red-900">
                {metrics.remainingOpen}
              </div>
              <div
                className={`text-sm ${
                  metrics.openChange > 0 ? 'text-red-600' : 'text-green-600'
                }`}
              >
                {metrics.openChange > 0 ? '↑' : '↓'}{' '}
                {Math.abs(metrics.openChange)} vs last week
              </div>
            </div>
          </div>

          {/* Defect Status Table */}
          <div className="mb-8">
            <div className="flex items-center justify-between mb-4">
              <h2 className="text-xl font-semibold text-gray-800">
                Defect Status{' '}
                {editMode && (
                  <span className="text-sm text-orange-600">
                    (Click to Edit)
                  </span>
                )}
              </h2>
              <button
                onClick={() => setShowDefectStatusTable(!showDefectStatusTable)}
                className="bg-gray-600 hover:bg-gray-700 text-white px-4 py-2 rounded-lg text-sm flex items-center space-x-2"
              >
                <span>{showDefectStatusTable ? 'Hide' : 'Show'} Table</span>
                <svg
                  className={`w-4 h-4 transform transition-transform ${
                    showDefectStatusTable ? 'rotate-180' : ''
                  }`}
                  fill="none"
                  stroke="currentColor"
                  viewBox="0 0 24 24"
                >
                  <path
                    strokeLinecap="round"
                    strokeLinejoin="round"
                    strokeWidth={2}
                    d="M19 9l-7 7-7-7"
                  />
                </svg>
              </button>
            </div>

            {showDefectStatusTable && (
              <div className="overflow-x-auto">
                <table className="min-w-full divide-y divide-gray-200 border">
                  <thead className="bg-gray-50">
                    <tr>
                      <th className="px-6 py-3 text-left text-xs font-medium text-gray-700 uppercase border">
                        Status
                      </th>
                      {filteredWeeks.map((week, idx) => (
                        <th
                          key={idx}
                          className="px-6 py-3 text-center text-xs font-medium text-gray-700 uppercase border"
                        >
                          {week}
                        </th>
                      ))}
                    </tr>
                  </thead>
                  <tbody className="bg-white divide-y divide-gray-200">
                    {Object.keys(currentData.defects).map(
                      (status, statusIdx) => {
                        let bgColor =
                          status === 'Open'
                            ? 'bg-yellow-50'
                            : status === 'Fixed'
                            ? 'bg-green-50'
                            : status === 'Closed'
                            ? 'bg-blue-50'
                            : 'bg-orange-50';
                        return (
                          <tr key={statusIdx} className={bgColor}>
                            <td className="px-6 py-4 whitespace-nowrap text-sm font-semibold text-gray-900 border">
                              {status}
                            </td>
                            {filteredWeeks.map((_, idx) => {
                              const globalIdx = startWeekIndex + idx;
                              return (
                                <td
                                  key={idx}
                                  className="px-6 py-4 whitespace-nowrap text-sm text-gray-700 border text-center"
                                >
                                  {editMode ? (
                                    <input
                                      type="number"
                                      value={
                                        currentData.defects[status][globalIdx]
                                      }
                                      onChange={(e) =>
                                        handleCellChange(
                                          'defects',
                                          status,
                                          globalIdx,
                                          e.target.value
                                        )
                                      }
                                      className="w-16 px-2 py-1 text-center border rounded"
                                      min="0"
                                    />
                                  ) : (
                                    currentData.defects[status][globalIdx]
                                  )}
                                </td>
                              );
                            })}
                          </tr>
                        );
                      }
                    )}
                  </tbody>
                </table>
              </div>
            )}
          </div>

          {/* Charts Grid */}
          <div className="grid grid-cols-1 md:grid-cols-2 gap-6 mb-8">
            {/* Defect Status by Week Bar Chart */}
            <div className="bg-gray-50 p-6 rounded-lg">
              <div className="flex items-center justify-between mb-4">
                <div className="flex items-center">
                  <h2 className="text-xl font-semibold text-gray-800">
                    Defect Status by Week
                  </h2>
                  <InfoTooltip text="Interactive bar chart showing defect status over time" />
                </div>
                <select
                  value={defectStatusChartView}
                  onChange={(e) => setDefectStatusChartView(e.target.value)}
                  className="border rounded px-2 py-1 text-sm"
                >
                  <option value="cumulative">Cumulative</option>
                  <option value="weekly">Weekly</option>
                </select>
              </div>
              <ResponsiveContainer width="100%" height={300}>
                <BarChart data={getDefectStatusBarData()}>
                  <CartesianGrid strokeDasharray="3 3" />
                  <XAxis dataKey="week" />
                  <YAxis />
                  <Tooltip />
                  <Legend />
                  <Bar dataKey="Open" fill="#EF4444" />
                  <Bar dataKey="Fixed" fill="#10B981" />
                  <Bar dataKey="Closed" fill="#6366F1" />
                  <Bar dataKey="Fix Later" fill="#F59E0B" />
                </BarChart>
              </ResponsiveContainer>
            </div>

            {/* Priority Breakdown Pie Chart */}
            <div className="bg-gray-50 p-6 rounded-lg">
              <div className="flex items-center justify-between mb-4">
                <div className="flex items-center">
                  <h2 className="text-xl font-semibold text-gray-800">
                    Priority Breakdown
                  </h2>
                  <InfoTooltip text="Distribution of defects by priority level" />
                </div>
                <div className="flex items-center space-x-2">
                  <select
                    value={severityView}
                    onChange={(e) => setSeverityView(e.target.value)}
                    className="border rounded px-2 py-1 text-sm"
                  >
                    <option value="cumulative">Cumulative</option>
                    <option value="weekly">Weekly</option>
                  </select>
                  {severityView === 'weekly' && (
                    <select
                      value={severityWeek}
                      onChange={(e) => setSeverityWeek(e.target.value)}
                      className="border rounded px-2 py-1 text-sm"
                    >
                      {weeks.map((week) => (
                        <option key={week} value={week}>
                          {week}
                        </option>
                      ))}
                    </select>
                  )}
                </div>
              </div>
              <ResponsiveContainer width="100%" height={300}>
                <PieChart>
                  <Pie
                    data={getSeverityData()}
                    cx="50%"
                    cy="50%"
                    labelLine={true}
                    label={({ name, value }) => `${name}: ${value}`}
                    outerRadius={100}
                    fill="#8884d8"
                    dataKey="value"
                  >
                    {getSeverityData().map((entry, index) => (
                      <Cell
                        key={`cell-${index}`}
                        fill={severityColors[index % severityColors.length]}
                      />
                    ))}
                  </Pie>
                  <Tooltip />
                  <Legend />
                </PieChart>
              </ResponsiveContainer>
            </div>

            {/* Test Case Results Pie Chart */}
            <div className="bg-gray-50 p-6 rounded-lg">
              <div className="flex items-center justify-between mb-4">
                <div className="flex items-center">
                  <h2 className="text-xl font-semibold text-gray-800">
                    Test Case Results
                  </h2>
                  <InfoTooltip text="Pass/Fail distribution of test cases" />
                </div>
                <div className="flex items-center space-x-2">
                  <select
                    value={testCaseView}
                    onChange={(e) => setTestCaseView(e.target.value)}
                    className="border rounded px-2 py-1 text-sm"
                  >
                    <option value="cumulative">Cumulative</option>
                    <option value="weekly">Weekly</option>
                  </select>
                  {testCaseView === 'weekly' && (
                    <select
                      value={testCaseWeek}
                      onChange={(e) => setTestCaseWeek(e.target.value)}
                      className="border rounded px-2 py-1 text-sm"
                    >
                      {weeks.map((week) => (
                        <option key={week} value={week}>
                          {week}
                        </option>
                      ))}
                    </select>
                  )}
                </div>
              </div>
              <ResponsiveContainer width="100%" height={300}>
                <PieChart>
                  <Pie
                    data={getTestCaseData()}
                    cx="50%"
                    cy="50%"
                    labelLine={true}
                    label={({ name, value }) => `${name}: ${value}`}
                    outerRadius={100}
                    fill="#8884d8"
                    dataKey="value"
                  >
                    {getTestCaseData().map((entry, index) => (
                      <Cell key={`cell-${index}`} fill={entry.color} />
                    ))}
                  </Pie>
                  <Tooltip />
                  <Legend />
                </PieChart>
              </ResponsiveContainer>
            </div>

            {/* Defect Status Pie Chart */}
            <div className="bg-gray-50 p-6 rounded-lg">
              <div className="flex items-center justify-between mb-4">
                <div className="flex items-center">
                  <h2 className="text-xl font-semibold text-gray-800">
                    Defect Status Distribution
                  </h2>
                  <InfoTooltip text="Current status of all defects" />
                </div>
                <div className="flex items-center space-x-2">
                  <select
                    value={statusView}
                    onChange={(e) => setStatusView(e.target.value)}
                    className="border rounded px-2 py-1 text-sm"
                  >
                    <option value="cumulative">Cumulative</option>
                    <option value="weekly">Weekly</option>
                  </select>
                  {statusView === 'weekly' && (
                    <select
                      value={statusWeek}
                      onChange={(e) => setStatusWeek(e.target.value)}
                      className="border rounded px-2 py-1 text-sm"
                    >
                      {weeks.map((week) => (
                        <option key={week} value={week}>
                          {week}
                        </option>
                      ))}
                    </select>
                  )}
                </div>
              </div>
              <ResponsiveContainer width="100%" height={300}>
                <PieChart>
                  <Pie
                    data={getStatusData()}
                    cx="50%"
                    cy="50%"
                    labelLine={true}
                    label={({ name, value }) => `${name}: ${value}`}
                    outerRadius={100}
                    fill="#8884d8"
                    dataKey="value"
                  >
                    {getStatusData().map((entry, index) => (
                      <Cell
                        key={`cell-${index}`}
                        fill={statusColors[index % statusColors.length]}
                      />
                    ))}
                  </Pie>
                  <Tooltip />
                  <Legend />
                </PieChart>
              </ResponsiveContainer>
            </div>

            {/* Age Analysis Pie Chart */}
            <div className="bg-gray-50 p-6 rounded-lg">
              <div className="flex items-center mb-4">
                <h2 className="text-xl font-semibold text-gray-800">
                  Age Analysis
                </h2>
                <InfoTooltip text="How long defects have been open" />
              </div>
              <ResponsiveContainer width="100%" height={300}>
                <PieChart>
                  <Pie
                    data={getAgeData()}
                    cx="50%"
                    cy="50%"
                    labelLine={true}
                    label={({ name, value }) => `${name}: ${value}`}
                    outerRadius={100}
                    fill="#8884d8"
                    dataKey="value"
                  >
                    {getAgeData().map((entry, index) => (
                      <Cell
                        key={`cell-${index}`}
                        fill={
                          ['#10B981', '#FBBF24', '#F97316', '#DC2626'][index]
                        }
                      />
                    ))}
                  </Pie>
                  <Tooltip />
                  <Legend />
                </PieChart>
              </ResponsiveContainer>
            </div>

            {/* Burndown Chart */}
            <div className="bg-gray-50 p-6 rounded-lg">
              <div className="flex items-center mb-4">
                <h2 className="text-xl font-semibold text-gray-800">
                  Burndown Chart
                </h2>
                <InfoTooltip text="Shows ideal vs actual defect resolution rate. Ideal line (dashed) shows expected progress at constant pace. Actual line (solid) shows real remaining work. If actual is above ideal, you're behind schedule. If below, you're ahead." />
              </div>
              <ResponsiveContainer width="100%" height={300}>
                <LineChart data={burndownData}>
                  <CartesianGrid strokeDasharray="3 3" />
                  <XAxis dataKey="week" />
                  <YAxis />
                  <Tooltip />
                  <Legend />
                  <Line
                    type="monotone"
                    dataKey="Ideal"
                    stroke="#9CA3AF"
                    strokeDasharray="5 5"
                    strokeWidth={2}
                  />
                  <Line
                    type="monotone"
                    dataKey="Actual"
                    stroke="#EF4444"
                    strokeWidth={3}
                    dot={{ fill: '#EF4444', r: 6 }}
                  />
                </LineChart>
              </ResponsiveContainer>
            </div>

            {/* Priority Trend Bar Chart */}
            <div className="bg-gray-50 p-6 rounded-lg">
              <div className="flex items-center mb-4">
                <h2 className="text-xl font-semibold text-gray-800">
                  Priority Trend Over Time
                </h2>
                <InfoTooltip text="Weekly priority distribution trends" />
              </div>
              <ResponsiveContainer width="100%" height={300}>
                <BarChart
                  data={filteredWeeks.map((week, idx) => {
                    const globalIdx = startWeekIndex + idx;
                    return {
                      week,
                      P1: currentData.priority['P1'][globalIdx],
                      P2: currentData.priority['P2'][globalIdx],
                      P3: currentData.priority['P3'][globalIdx],
                      'P4/P5': currentData.priority['P4/P5'][globalIdx],
                    };
                  })}
                >
                  <CartesianGrid strokeDasharray="3 3" />
                  <XAxis dataKey="week" />
                  <YAxis />
                  <Tooltip />
                  <Legend />
                  <Bar dataKey="P1" stackId="a" fill="#DC2626" />
                  <Bar dataKey="P2" stackId="a" fill="#F97316" />
                  <Bar dataKey="P3" stackId="a" fill="#FBBF24" />
                  <Bar dataKey="P4/P5" stackId="a" fill="#84CC16" />
                </BarChart>
              </ResponsiveContainer>
            </div>
          </div>

          {/* Found vs Fixed with Trend Prediction */}
          <div className="mb-8 bg-gray-50 p-6 rounded-lg">
            <div className="flex items-center mb-4">
              <h2 className="text-xl font-semibold text-gray-800">
                Defects Found vs Fixed with Trend Prediction
              </h2>
              <InfoTooltip text="Shows cumulative defects found (red) vs fixed (green). The Predicted line (blue dashed) uses linear regression to forecast future trends based on historical fix rate. This helps predict when all defects might be resolved." />
            </div>
            <ResponsiveContainer width="100%" height={400}>
              <ComposedChart data={foundVsFixedData}>
                <CartesianGrid strokeDasharray="3 3" />
                <XAxis dataKey="week" />
                <YAxis />
                <Tooltip />
                <Legend />
                <Line
                  type="monotone"
                  dataKey="Found"
                  stroke="#EF4444"
                  strokeWidth={3}
                  dot={{ fill: '#EF4444', r: 6 }}
                />
                <Line
                  type="monotone"
                  dataKey="Fixed"
                  stroke="#10B981"
                  strokeWidth={3}
                  dot={{ fill: '#10B981', r: 6 }}
                />
                <Line
                  type="monotone"
                  data={trendLine}
                  dataKey="Predicted"
                  stroke="#3B82F6"
                  strokeDasharray="5 5"
                  strokeWidth={2}
                  name="Trend"
                />
              </ComposedChart>
            </ResponsiveContainer>
          </div>

          {/* Weekly Tracking Data */}
          <div className="mb-8">
            <div className="flex items-center justify-between mb-4">
              <div className="flex items-center">
                <h2 className="text-xl font-semibold text-gray-800">
                  Weekly Tracking Data{' '}
                  {editMode && (
                    <span className="text-sm text-orange-600">
                      (Click to Edit)
                    </span>
                  )}
                </h2>
                <InfoTooltip text="All data shown is cumulative - each week includes the sum of all previous weeks plus the current week's data" />
              </div>
              <button
                onClick={() => setShowWeeklyData(!showWeeklyData)}
                className="bg-gray-600 hover:bg-gray-700 text-white px-4 py-2 rounded-lg text-sm flex items-center space-x-2"
              >
                <span>{showWeeklyData ? 'Hide' : 'Show'} Data</span>
                <svg
                  className={`w-4 h-4 transform transition-transform ${
                    showWeeklyData ? 'rotate-180' : ''
                  }`}
                  fill="none"
                  stroke="currentColor"
                  viewBox="0 0 24 24"
                >
                  <path
                    strokeLinecap="round"
                    strokeLinejoin="round"
                    strokeWidth={2}
                    d="M19 9l-7 7-7-7"
                  />
                </svg>
              </button>
            </div>

            {showWeeklyData && (
              <div className="overflow-x-auto">
                <table className="min-w-full divide-y divide-gray-200 border">
                  <thead className="bg-gray-50">
                    <tr>
                      <th className="px-4 py-3 text-left text-xs font-medium text-gray-700 uppercase border">
                        Category
                      </th>
                      {filteredWeeks.map((week, idx) => (
                        <th
                          key={idx}
                          className="px-4 py-3 text-center text-xs font-medium text-gray-700 uppercase border"
                        >
                          {week}
                        </th>
                      ))}
                    </tr>
                  </thead>
                  <tbody className="bg-white divide-y divide-gray-200">
                    <tr className="bg-blue-50">
                      <td className="px-4 py-2 font-semibold text-sm text-gray-900 border">
                        Total Test Cases
                      </td>
                      {filteredWeeks.map((_, idx) => {
                        const globalIdx = startWeekIndex + idx;
                        return (
                          <td
                            key={idx}
                            className="px-4 py-2 text-center text-sm text-gray-700 border"
                          >
                            {editMode ? (
                              <input
                                type="number"
                                value={currentData.testCases.total[globalIdx]}
                                onChange={(e) =>
                                  handleCellChange(
                                    'testCases',
                                    'total',
                                    globalIdx,
                                    e.target.value
                                  )
                                }
                                className="w-16 px-2 py-1 text-center border rounded"
                                min="0"
                              />
                            ) : (
                              currentData.testCases.total[globalIdx]
                            )}
                          </td>
                        );
                      })}
                    </tr>
                    <tr className="bg-green-50">
                      <td className="px-4 py-2 font-semibold text-sm text-gray-900 border">
                        Test Cases Passed
                      </td>
                      {filteredWeeks.map((_, idx) => {
                        const globalIdx = startWeekIndex + idx;
                        return (
                          <td
                            key={idx}
                            className="px-4 py-2 text-center text-sm text-gray-700 border"
                          >
                            {editMode ? (
                              <input
                                type="number"
                                value={currentData.testCases.passed[globalIdx]}
                                onChange={(e) =>
                                  handleCellChange(
                                    'testCases',
                                    'passed',
                                    globalIdx,
                                    e.target.value
                                  )
                                }
                                className="w-16 px-2 py-1 text-center border rounded"
                                min="0"
                              />
                            ) : (
                              currentData.testCases.passed[globalIdx]
                            )}
                          </td>
                        );
                      })}
                    </tr>
                    <tr className="bg-red-50">
                      <td className="px-4 py-2 font-semibold text-sm text-gray-900 border">
                        Test Cases Failed
                      </td>
                      {filteredWeeks.map((_, idx) => {
                        const globalIdx = startWeekIndex + idx;
                        return (
                          <td
                            key={idx}
                            className="px-4 py-2 text-center text-sm text-gray-700 border"
                          >
                            {editMode ? (
                              <input
                                type="number"
                                value={currentData.testCases.failed[globalIdx]}
                                onChange={(e) =>
                                  handleCellChange(
                                    'testCases',
                                    'failed',
                                    globalIdx,
                                    e.target.value
                                  )
                                }
                                className="w-16 px-2 py-1 text-center border rounded"
                                min="0"
                              />
                            ) : (
                              currentData.testCases.failed[globalIdx]
                            )}
                          </td>
                        );
                      })}
                    </tr>
                    {Object.keys(currentData.priority).map((priority) => (
                      <tr key={priority} className="bg-orange-50">
                        <td className="px-4 py-2 font-semibold text-sm text-gray-900 border">
                          Priority {priority}
                        </td>
                        {filteredWeeks.map((_, idx) => {
                          const globalIdx = startWeekIndex + idx;
                          return (
                            <td
                              key={idx}
                              className="px-4 py-2 text-center text-sm text-gray-700 border"
                            >
                              {editMode ? (
                                <input
                                  type="number"
                                  value={
                                    currentData.priority[priority][globalIdx]
                                  }
                                  onChange={(e) =>
                                    handleCellChange(
                                      'priority',
                                      priority,
                                      globalIdx,
                                      e.target.value
                                    )
                                  }
                                  className="w-16 px-2 py-1 text-center border rounded"
                                  min="0"
                                />
                              ) : (
                                currentData.priority[priority][globalIdx]
                              )}
                            </td>
                          );
                        })}
                      </tr>
                    ))}
                    {Object.keys(currentData.age).map((ageRange) => (
                      <tr key={ageRange} className="bg-purple-50">
                        <td className="px-4 py-2 font-semibold text-sm text-gray-900 border">
                          Age {ageRange}
                        </td>
                        {filteredWeeks.map((_, idx) => {
                          const globalIdx = startWeekIndex + idx;
                          return (
                            <td
                              key={idx}
                              className="px-4 py-2 text-center text-sm text-gray-700 border"
                            >
                              {editMode ? (
                                <input
                                  type="number"
                                  value={currentData.age[ageRange][globalIdx]}
                                  onChange={(e) =>
                                    handleCellChange(
                                      'age',
                                      ageRange,
                                      globalIdx,
                                      e.target.value
                                    )
                                  }
                                  className="w-16 px-2 py-1 text-center border rounded"
                                  min="0"
                                />
                              ) : (
                                currentData.age[ageRange][globalIdx]
                              )}
                            </td>
                          );
                        })}
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            )}
          </div>
        </div>
      </div>
    </div>
  );
}

export default ComprehensiveDefectTracker;
