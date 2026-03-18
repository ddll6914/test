/**
 * Chart Tool - Chart.js + node-canvas 기반 차트 이미지 생성 CLI
 *
 * 사용법:
 *   node tools/chart_tool.js --bar --data '<JSON>' --title "제목" --output output/chart.png
 *   node tools/chart_tool.js --pie --data '<JSON>' --title "제목" --output output/chart.png
 *   node tools/chart_tool.js --line --data '<JSON>' --title "제목" --output output/chart.png
 *
 * JSON 데이터 형식:
 *   [{"label": "항목명", "value": 1234}, ...]
 *
 * 옵션:
 *   --width <px>     차트 너비 (기본: 800)
 *   --height <px>    차트 높이 (기본: 500)
 *   --xlabel <text>  X축 라벨
 *   --ylabel <text>  Y축 라벨
 */

var { ChartJSNodeCanvas } = require("chartjs-node-canvas");
var fs = require("fs");
var path = require("path");

var args = process.argv.slice(2);

function getArg(name) {
  var idx = args.indexOf(name);
  if (idx === -1) return null;
  return args[idx + 1] || null;
}

function hasFlag(name) {
  return args.indexOf(name) !== -1;
}

// --- Chart type ---
var chartType = null;
if (hasFlag("--bar")) chartType = "bar";
else if (hasFlag("--pie")) chartType = "pie";
else if (hasFlag("--line")) chartType = "line";

if (!chartType) {
  console.log("Chart Tool - Chart.js CLI");
  console.log("");
  console.log("Usage:");
  console.log("  node chart_tool.js --bar --data '<JSON>' --title \"Title\" --output chart.png");
  console.log("  node chart_tool.js --pie --data '<JSON>' --title \"Title\" --output chart.png");
  console.log("  node chart_tool.js --line --data '<JSON>' --title \"Title\" --output chart.png");
  console.log("");
  console.log("JSON format: [{\"label\": \"Name\", \"value\": 1234}, ...]");
  console.log("");
  console.log("Options:");
  console.log("  --width <px>     Chart width (default: 800)");
  console.log("  --height <px>    Chart height (default: 500)");
  console.log("  --xlabel <text>  X-axis label");
  console.log("  --ylabel <text>  Y-axis label");
  process.exit(0);
}

var jsonStr = getArg("--data");
if (!jsonStr) {
  jsonStr = fs.readFileSync(0, "utf-8");
}

var data;
try {
  data = JSON.parse(jsonStr);
} catch (e) {
  console.error("ERROR: Invalid JSON - " + e.message);
  process.exit(1);
}

var title = getArg("--title") || "";
var outputPath = getArg("--output") || "chart.png";
var width = parseInt(getArg("--width") || "800", 10);
var height = parseInt(getArg("--height") || "500", 10);
var xlabel = getArg("--xlabel") || "";
var ylabel = getArg("--ylabel") || "";

var COLORS = [
  "#2563EB", "#F59E0B", "#10B981", "#EF4444", "#8B5CF6",
  "#EC4899", "#06B6D4", "#F97316", "#6366F1", "#14B8A6",
  "#84CC16", "#E11D48", "#0EA5E9", "#A855F7", "#D97706"
];

var labels = data.map(function (d) { return d.label; });
var values = data.map(function (d) { return d.value; });
var colors = data.map(function (_, i) { return COLORS[i % COLORS.length]; });

var chartCanvas = new ChartJSNodeCanvas({
  width: width,
  height: height,
  backgroundColour: "white"
});

var config = {
  type: chartType,
  data: {
    labels: labels,
    datasets: [{
      label: title,
      data: values,
      backgroundColor: colors,
      borderColor: chartType === "line" ? COLORS[0] : colors,
      borderWidth: chartType === "line" ? 2 : 1,
      fill: false
    }]
  },
  options: {
    plugins: {
      title: {
        display: !!title,
        text: title,
        font: { size: 18, weight: "bold" }
      },
      legend: {
        display: chartType === "pie"
      }
    }
  }
};

// bar/line axes config
if (chartType !== "pie") {
  config.options.scales = {
    x: {
      title: { display: !!xlabel, text: xlabel }
    },
    y: {
      beginAtZero: true,
      title: { display: !!ylabel, text: ylabel },
      ticks: {
        callback: function (value) {
          if (value >= 1000000) return (value / 1000000).toFixed(1) + "M";
          if (value >= 1000) return (value / 1000).toFixed(0) + "K";
          return value;
        }
      }
    }
  };
}

async function run() {
  // output 디렉토리 자동 생성
  var dir = path.dirname(outputPath);
  if (dir && !fs.existsSync(dir)) {
    fs.mkdirSync(dir, { recursive: true });
  }

  var buffer = await chartCanvas.renderToBuffer(config);
  fs.writeFileSync(outputPath, buffer);
  console.log("OK: Chart saved to " + outputPath + " (" + buffer.length + " bytes)");
}

run().catch(function (e) {
  console.error("ERROR: " + e.message);
  process.exit(1);
});
