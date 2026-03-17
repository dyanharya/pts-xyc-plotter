let cleanedData = []; // Store cleaned data globally for export
let filteredData = []; // Store filtered data for display
let rangeFilteredData = []; // Store data after range filtering
let firstTimestamp = null; // Store first timestamp for time calculations
let currentGaussianSettings = []; // Store current Gaussian filter settings as an array
let currentMedianSettings = []; // Store current Median filter settings as an array
let whpData = []; // Store whp data after xlsx file is uploaded
let whpStartTime = null; // Store first whp start time
let whpInterval = 0; // Store initial whp interval
let currentShiftX = 0;
let currentShiftY = 0;
let wellConfigShapes = [];
let currentGlobalShift = 0;
let currentDepthShiftMeters = 0;
let currentResampleRate = null;
const DEPTH_PASS_SPEED_THRESHOLD = 0.001;

// Function to find column index by name
function findColumnIndex(headers, columnName) {
	return headers.findIndex((header) => header.toLowerCase().includes(columnName.toLowerCase()));
}

// Function to validate columns (no enforcement, just logging warnings)
function validateColumns(headers, format) {
	const expectedColumns =
		format === "formatted"
			? ["dd/mm/yyyy", "time", "depth", "temperature", "pressure", "tool speed", "line tension"]
			: [
					"pressure",
					"rotational speed",
					"xrtd temp",
					"caliper-x",
					"caliper-y",
					"well depth",
					"line speed",
					"line tension"
				];
	const missingColumns = expectedColumns.filter((column) => findColumnIndex(headers, column) === -1);

	if (missingColumns.length > 0) {
		console.warn(`The following expected columns are missing: ${missingColumns.join(", ")}`);
	}
	return true; // Always return true to proceed
}

// Utility to safely parse float or return null
function parseValue(row, index) {
	return index !== -1 ? (isNaN(parseFloat(row[index])) ? null : parseFloat(row[index])) : null;
}

function applyAllActiveFilters(sourceData) {
	let nextData = [...sourceData];

	currentGaussianSettings.forEach((filter) => {
		nextData = applyGaussianFilterToData(nextData, filter.column, filter.sigma, filter.windowSize);
	});

	currentMedianSettings.forEach((filter) => {
		nextData = applyMedianFilterToData(nextData, filter.column, filter.windowSize);
	});

	return nextData;
}

function getOriginalSampleRate() {
	if (cleanedData.length < 2) {
		return null;
	}

	const deltaSeconds = (cleanedData[1].DateTime - cleanedData[0].DateTime) / 1000;
	if (!Number.isFinite(deltaSeconds) || deltaSeconds <= 0) {
		return null;
	}

	return Math.round(1 / deltaSeconds);
}

function getActiveSourceData() {
	if (cleanedData.length === 0) {
		return [];
	}

	if (currentResampleRate === null) {
		return [...cleanedData];
	}

	const originalRate = getOriginalSampleRate();
	if (!originalRate) {
		return [...cleanedData];
	}

	const step = Math.max(1, Math.floor(originalRate / currentResampleRate));
	return cleanedData.filter((_, index) => index % step === 0);
}

function rebuildFilteredData() {
	rangeFilteredData = applyExistingRangeFilterTo(getActiveSourceData());
	filteredData = applyAllActiveFilters(rangeFilteredData);
}

function clampOrNull(value, min, max) {
	if (value === null || Number.isNaN(value)) {
		return null;
	}

	return Math.min(Math.max(value, min), max);
}

function normalizeCell(value) {
	const text = String(value ?? "").trim();

	if (text.startsWith('="') && text.endsWith('"')) {
		return text.slice(2, -1);
	}

	if (text.startsWith("'")) {
		return text.slice(1);
	}

	return text;
}

function formatTimeForExport(value) {
	const text = normalizeCell(value);
	return text ? ` ${text}` : "";
}

function parseLocalDateTime(dateValue, timeValue) {
	const dateText = normalizeCell(dateValue);
	const timeText = normalizeCell(timeValue);

	if (!dateText || !timeText) {
		return null;
	}

	const dateParts = dateText.split(/[\/-]/).map((part) => part.trim());
	if (dateParts.length !== 3) {
		return null;
	}

	let year;
	let month;
	let day;

	if (dateParts[0].length === 4) {
		[year, month, day] = dateParts.map(Number);
	} else {
		const first = Number(dateParts[0]);
		const second = Number(dateParts[1]);
		const third = Number(dateParts[2]);

		year = third;
		if (first > 12) {
			day = first;
			month = second;
		} else if (second > 12) {
			month = first;
			day = second;
		} else {
			day = first;
			month = second;
		}
	}

	const timeMatch = timeText.match(/^(\d{1,2}):(\d{2}):(\d{2})(?:\.(\d{1,3}))?$/);
	if (!timeMatch) {
		return null;
	}

	const hours = Number(timeMatch[1]);
	const minutes = Number(timeMatch[2]);
	const seconds = Number(timeMatch[3]);
	const milliseconds = Number((timeMatch[4] || "0").padEnd(3, "0"));

	return new Date(year, month - 1, day, hours, minutes, seconds, milliseconds);
}

function createCleanedRow({
	rowId,
	iso8601,
	dateTime,
	date,
	time,
	depth,
	temperature,
	pressure,
	frequency,
	speed,
	deltaTime,
	tension,
	whp,
	caliperX,
	caliperY
}) {
	return {
		RowId: rowId,
		ISO8601: iso8601,
		DateTime: dateTime,
		Date: date,
		Time: time,
		Depth: depth,
		Temperature: temperature,
		Pressure: pressure,
		Frequency: frequency,
		Speed: speed,
		DeltaTime: deltaTime,
		Tension: tension,
		WHP: whp,
		CaliperX: caliperX,
		CaliperY: caliperY,
		OriginalDepth: depth,
		OriginalSpeed: speed,
		OriginalTension: tension,
		OriginalPressure: pressure,
		OriginalTemperature: temperature,
		OriginalFrequency: frequency,
		OriginalCaliperX: caliperX,
		OriginalCaliperY: caliperY
	};
}

function isFormattedExportHeaderRow(headers) {
	return (
		headers.some((header) => normalizeCell(header).toLowerCase() === "dd/mm/yyyy") &&
		findColumnIndex(headers, "depth") !== -1 &&
		findColumnIndex(headers, "line tension") !== -1
	);
}

function isRawPtsHeaderRow(headers) {
	return (
		findColumnIndex(headers, "pressure") !== -1 &&
		findColumnIndex(headers, "xrtd temp") !== -1 &&
		findColumnIndex(headers, "well depth") !== -1
	);
}

function detectCsvFormat(data) {
	const maxRowsToScan = Math.min(data.length, 20);

	for (let index = 0; index < maxRowsToScan; index++) {
		const row = (data[index] || []).map((cell) => normalizeCell(cell));
		if (row.length === 0) {
			continue;
		}

		if (isFormattedExportHeaderRow(row)) {
			return {
				format: "formatted",
				headers: row,
				headerRowIndex: index,
				dataStartIndex: index + 1
			};
		}

		if (isRawPtsHeaderRow(row)) {
			return {
				format: "raw",
				headers: row,
				headerRowIndex: index,
				dataStartIndex: index + 3
			};
		}
	}

	return null;
}

// Function to clean and parse CSV data
function cleanData(data, formatInfo) {
	const headers = formatInfo.headers;
	const dataStartIndex = formatInfo.dataStartIndex;
	const isoIndex = formatInfo.format === "formatted" ? -1 : 0;
	const dateIndex = formatInfo.format === "formatted" ? 0 : 1;
	const timeIndex = formatInfo.format === "formatted" ? 1 : 2;
	const pressureIndex = findColumnIndex(headers, "pressure");
	const frequencyIndex =
		formatInfo.format === "formatted"
			? findColumnIndex(headers, "frequency")
			: findColumnIndex(headers, "rotational speed");
	const temperatureIndex =
		formatInfo.format === "formatted" ? findColumnIndex(headers, "temperature") : findColumnIndex(headers, "xrtd temp");
	const depthIndex = findColumnIndex(headers, "depth");
	const speedIndex =
		formatInfo.format === "formatted" ? findColumnIndex(headers, "tool speed") : findColumnIndex(headers, "line speed");
	const tensionIndex = findColumnIndex(headers, "line tension");
	const calxIndex = findColumnIndex(headers, "caliper-x");
	const calyIndex = findColumnIndex(headers, "caliper-y");
	const whpIndex = findColumnIndex(headers, "whp");
	const deltaTimeIndex = findColumnIndex(headers, "delta time");

	firstTimestamp = null;

	return data
		.slice(dataStartIndex)
		.map((row, index) => {
			if (!row[dateIndex] || !row[timeIndex]) return null;

			const formattedDate = normalizeCell(row[dateIndex]);
			const time = normalizeCell(row[timeIndex]);
			const dateTime = formatInfo.format === "formatted" ? null : normalizeCell(row[isoIndex]);
			const currentTimestamp =
				formatInfo.format === "formatted" ? parseLocalDateTime(formattedDate, time) : new Date(dateTime);

			if (!(currentTimestamp instanceof Date) || isNaN(currentTimestamp)) {
				return null;
			}

			if (!firstTimestamp) firstTimestamp = currentTimestamp;
			const deltaTime =
				formatInfo.format === "formatted" && deltaTimeIndex !== -1
					? parseValue(row, deltaTimeIndex) ?? (currentTimestamp - firstTimestamp) / (1000 * 3600)
					: (currentTimestamp - firstTimestamp) / (1000 * 3600);
			const depth = parseValue(row, depthIndex);
			const temperature = parseValue(row, temperatureIndex);
			const pressure = parseValue(row, pressureIndex);
			const frequency = parseValue(row, frequencyIndex);
			const speed = parseValue(row, speedIndex);
			const tension = parseValue(row, tensionIndex);
			const whp = parseValue(row, whpIndex);
			const calX = parseValue(row, calxIndex);
			const calY = parseValue(row, calyIndex);

			return createCleanedRow({
				rowId: `${formatInfo.format}-${index}`,
				iso8601: dateTime || currentTimestamp.toISOString(),
				dateTime: currentTimestamp,
				date: formattedDate,
				time: time,
				depth: depth,
				temperature: temperature,
				pressure: pressure,
				frequency: frequency,
				speed: speed,
				deltaTime: deltaTime,
				tension: tension,
				whp: whp,
				caliperX: calX,
				caliperY: calY
			});
		})
		.filter((row) => row);
}

function resampleData() {
	if (cleanedData.length === 0) {
		alert("No data to resample. Upload CSV first.");
		return;
	}

	const targetRate = parseInt(document.getElementById("resampleRate").value);
	if (![1, 2, 4, 8].includes(targetRate)) return;

	const originalRate = getOriginalSampleRate();
	if (!originalRate) {
		alert("Not enough valid timing data to resample.");
		return;
	}

	const step = Math.floor(originalRate / targetRate);
	if (step < 1) {
		alert("Cannot upscale to a higher frequency than original.");
		return;
	}

	currentResampleRate = targetRate;
	rebuildFilteredData();

	refreshDataViews();
	updateActiveFiltersDisplay();
	document.getElementById("activeSampleRate").textContent = `${targetRate} s/sec`;
	document.getElementById("statusMessage").textContent =
		`Data resampled from ${originalRate} s/sec to ${targetRate} s/sec.`;
}

function resetResample() {
	if (cleanedData.length === 0) {
		alert("No data loaded.");
		return;
	}

	currentResampleRate = null;
	rebuildFilteredData();

	refreshDataViews();
	updateActiveFiltersDisplay();
	document.getElementById("activeSampleRate").textContent = "Original";
	document.getElementById("statusMessage").textContent = "Sampling reset to original dataset.";
}

function applyExistingRangeFilterTo(sourceData) {
	const minDepth = parseFloat(document.getElementById("minDepth").value);
	const maxDepth = parseFloat(document.getElementById("maxDepth").value);
	const startTime = document.getElementById("startTime").value;
	const endTime = document.getElementById("endTime").value;

	return sourceData.filter((row) => {
		let depthValid = true;
		if (!isNaN(minDepth) && row.Depth !== null && row.Depth < minDepth) depthValid = false;
		if (!isNaN(maxDepth) && row.Depth !== null && row.Depth > maxDepth) depthValid = false;

		let timeValid = true;
		if (startTime) {
			const [startHours, startMinutes] = startTime.split(":").map(Number);
			const [rowHours, rowMinutes] = row.Time.split(":").map(Number);
			if (rowHours < startHours || (rowHours === startHours && rowMinutes < startMinutes)) timeValid = false;
		}
		if (endTime) {
			const [endHours, endMinutes] = endTime.split(":").map(Number);
			const [rowHours, rowMinutes] = row.Time.split(":").map(Number);
			if (rowHours > endHours || (rowHours === endHours && rowMinutes > endMinutes)) timeValid = false;
		}

		return depthValid && timeValid;
	});
}

// Gaussian kernel function
function gaussianKernel(size, sigma) {
	const kernel = [];
	const mean = Math.floor(size / 2);
	let sum = 0;

	for (let i = 0; i < size; i++) {
		const x = i - mean;
		kernel[i] = Math.exp(-0.5 * Math.pow(x / sigma, 2)) / (sigma * Math.sqrt(2 * Math.PI));
		sum += kernel[i];
	}

	// Normalize the kernel
	for (let i = 0; i < size; i++) {
		kernel[i] /= sum;
	}

	return kernel;
}

// Apply Gaussian filter to data
function applyGaussianFilterToData(data, column, sigma, windowSize) {
	if (!column || !sigma || !windowSize) return data;

	const kernel = gaussianKernel(windowSize, sigma);
	const halfWindow = Math.floor(windowSize / 2);
	const result = data.map((d) => ({ ...d }));

	for (let i = 0; i < data.length; i++) {
		let sum = 0;
		let weightSum = 0;

		for (let j = -halfWindow; j <= halfWindow; j++) {
			const index = i + j;
			if (index >= 0 && index < data.length && data[index][column] !== null) {
				const weight = kernel[j + halfWindow];
				sum += data[index][column] * weight;
				weightSum += weight;
			}
		}

		if (weightSum > 0) {
			result[i][column] = sum / weightSum;
		}
	}

	return result;
}

// Function to apply range filters
function applyRangeFilters() {
	if (cleanedData.length === 0) {
		alert("No data available to filter. Please upload a CSV file first.");
		return;
	}

	rebuildFilteredData();

	refreshDataViews();
	updateActiveFiltersDisplay();
	document.getElementById("statusMessage").textContent =
		`Range filters applied. Showing ${filteredData.length} of ${getActiveSourceData().length} data points.`;
}

// Function to reset range filters
function resetRangeFilters() {
	document.getElementById("minDepth").value = "";
	document.getElementById("maxDepth").value = "";
	document.getElementById("startTime").value = "";
	document.getElementById("endTime").value = "";

	rebuildFilteredData();

	refreshDataViews();
	updateActiveFiltersDisplay();
	document.getElementById("statusMessage").textContent = "Range filters reset. Showing all data points.";
}

// Legacy copy retained only to avoid editing mojibake-bearing lines in place
function applyGaussianFilterLegacy() {
	if (cleanedData.length === 0) {
		alert("No data available to filter. Please upload a CSV file first.");
		return;
	}

	const column = document.getElementById("gaussianColumn").value;
	const sigma = parseFloat(document.getElementById("gaussianSigma").value);
	const windowSize = parseInt(document.getElementById("gaussianWindow").value);

	if (!column) {
		alert("Please select a column to apply Gaussian filter.");
		return;
	}

	// Remove any existing filter for this column
	currentGaussianSettings = currentGaussianSettings.filter((f) => f.column !== column);

	// Add the new filter
	currentGaussianSettings.push({
		column: column,
		sigma: sigma,
		windowSize: windowSize
	});

	filteredData = applyAllActiveFilters(rangeFilteredData);

	refreshDataViews();
	updateActiveFiltersDisplay();
	document.getElementById("statusMessage").textContent =
		`Gaussian filter applied to ${column} (σ=${sigma}, window=${windowSize}).`;
}

// Function to reset filters
function resetFilters() {
	document.getElementById("gaussianColumn").value = "";
	document.getElementById("medianColumn").value = "";

	// Reset all inputs
	document.getElementById("gaussianSigma").value = "1.0";
	document.getElementById("gaussianWindow").value = "5";
	document.getElementById("medianWindow").value = "5";

	// Disable inputs
	document.getElementById("gaussianSigma").disabled = true;
	document.getElementById("gaussianWindow").disabled = true;
	document.getElementById("medianWindow").disabled = true;

	currentGaussianSettings = [];
	currentMedianSettings = [];

	filteredData = applyAllActiveFilters(rangeFilteredData);
	refreshDataViews();
	updateActiveFiltersDisplay();
}

// Legacy copy retained only to avoid editing mojibake-bearing lines in place
function updateActiveFiltersDisplayLegacy() {
	const filtersList = document.getElementById("activeFiltersList");
	const allFilters = [
		...currentGaussianSettings.map(
			(f) => `<span class="active-filter-item">Gaussian ${f.column} (σ=${f.sigma}, win=${f.windowSize})</span>`
		),
		...currentMedianSettings.map(
			(f) => `<span class="active-filter-item">Median ${f.column} (win=${f.windowSize})</span>`
		)
	];
	filtersList.innerHTML = allFilters.length > 0 ? allFilters.join("") : "None";
}

// Function to apply Median filter
function applyMedianFilterToData(data, column, windowSize) {
	if (!column || !windowSize) return data;
	const halfWindow = Math.floor(windowSize / 2);
	const result = data.map((d) => ({ ...d }));

	for (let i = 0; i < data.length; i++) {
		const windowValues = [];
		for (let j = -halfWindow; j <= halfWindow; j++) {
			const index = i + j;
			if (index >= 0 && index < data.length && data[index][column] !== null) {
				windowValues.push(data[index][column]);
			}
		}

		if (windowValues.length > 0) {
			windowValues.sort((a, b) => a - b);
			const mid = Math.floor(windowValues.length / 2);
			result[i][column] =
				windowValues.length % 2 ? windowValues[mid] : (windowValues[mid - 1] + windowValues[mid]) / 2;
		}
	}
	return result;
}

// Apply Median Filter
function applyMedianFilter() {
	if (cleanedData.length === 0) {
		alert("No data available to filter. Please upload a CSV file first.");
		return;
	}

	const column = document.getElementById("medianColumn").value;
	const windowSize = parseInt(document.getElementById("medianWindow").value);

	if (!column) {
		alert("Please select a column to apply Median filter.");
		return;
	}

	// Remove existing median filters for this column
	currentMedianSettings = currentMedianSettings.filter((f) => f.column !== column);

	currentMedianSettings.push({
		column: column,
		windowSize: windowSize
	});

	filteredData = applyAllActiveFilters(rangeFilteredData);

	refreshDataViews();
	updateActiveFiltersDisplay();
	document.getElementById("statusMessage").textContent = `Median filter applied to ${column} (window=${windowSize}).`;
}

// Function to update all plots
function updatePlots() {
	createPlot1(filteredData);
	createPlot2(filteredData);
	createPlot3(filteredData);
}

function refreshDataViews() {
	updateDataTable(filteredData);
	updatePlots();
}

function resetPlot1Axes() {
	Plotly.relayout("plot1", {
		"xaxis.autorange": true,
		"yaxis.autorange": true,
		"yaxis2.autorange": true,
		"yaxis3.autorange": true
	});
}

function resetPlot2Axes() {
	Plotly.relayout("plot2", {
		"xaxis.autorange": false,
		"xaxis.range": [0, 300],
		"xaxis2.autorange": false,
		"xaxis2.range": [-30, 30],
		"yaxis.autorange": "reversed"
	});
}

function resetPlot3Axes() {
	Plotly.relayout("plot3", {
		"xaxis.autorange": false,
		"xaxis.range": [-20, 20],
		"xaxis2.autorange": false,
		"xaxis2.range": [20, -20],
		"yaxis.autorange": "reversed"
	});
}

function bindManualPlotReset(plotId, resetFn) {
	const plotElement = document.getElementById(plotId);
	if (!plotElement || plotElement.dataset.manualResetBound === "true") {
		return;
	}

	plotElement.addEventListener("dblclick", (event) => {
		const target = event.target;
		if (!(target instanceof Element)) {
			return;
		}

		if (target.closest(".modebar") || target.closest(".legend")) {
			return;
		}

		if (!target.closest(".svg-container")) {
			return;
		}

		resetFn();
	});

	plotElement.dataset.manualResetBound = "true";
}

function getDepthPassSelection() {
	return {
		showDown: document.getElementById("showDownPass")?.checked ?? true,
		showUp: document.getElementById("showUpPass")?.checked ?? true
	};
}

function getDepthPassDirection(speed) {
	if (speed === null || Number.isNaN(speed) || Math.abs(speed) < DEPTH_PASS_SPEED_THRESHOLD) {
		return null;
	}

	return speed > 0 ? "down" : "up";
}

function buildDepthPassSeries(data, direction, getX) {
	const series = {
		x: [],
		y: []
	};
	let segmentOpen = false;

	data.forEach((row) => {
		const rowDirection = getDepthPassDirection(row.Speed);
		const xValue = getX(row);

		if (row.Depth === null || rowDirection !== direction || xValue === null || Number.isNaN(xValue)) {
			if (segmentOpen) {
				series.x.push(null);
				series.y.push(null);
				segmentOpen = false;
			}
			return;
		}

		series.x.push(xValue);
		series.y.push(row.Depth);
		segmentOpen = true;
	});

	return series;
}

function buildDepthPassTrace(data, options) {
	const series = buildDepthPassSeries(data, options.direction, options.getX);
	if (!series.x.some((value) => value !== null)) {
		return null;
	}

	return {
		x: series.x,
		y: series.y,
		mode: "lines",
		name: options.name,
		xaxis: options.xaxis,
		yaxis: "y",
		connectgaps: false,
		line: {
			color: options.color,
			dash: options.dash
		}
	};
}

function formatTableValue(value) {
	if (value === null || typeof value === "undefined" || value === "") {
		return "";
	}

	if (value instanceof Date && !Number.isNaN(value)) {
		return value.toISOString();
	}

	return String(value);
}

function escapeHtml(value) {
	return String(value)
		.replace(/&/g, "&amp;")
		.replace(/</g, "&lt;")
		.replace(/>/g, "&gt;")
		.replace(/"/g, "&quot;")
		.replace(/'/g, "&#39;");
}

function formatDateFromDateTime(dateTime) {
	const day = String(dateTime.getDate()).padStart(2, "0");
	const month = String(dateTime.getMonth() + 1).padStart(2, "0");
	const year = dateTime.getFullYear();
	return `${day}/${month}/${year}`;
}

function formatDateForDisplay(row) {
	if (row.DateTime instanceof Date && !Number.isNaN(row.DateTime)) {
		return formatDateFromDateTime(row.DateTime);
	}

	if (typeof row.ISO8601 === "string") {
		const isoDatePart = row.ISO8601.split("T")[0];
		const isoParts = isoDatePart.split("-");
		if (isoParts.length === 3) {
			const [year, month, day] = isoParts;
			return `${day}/${month}/${year}`;
		}
	}

	return formatTableValue(row.Date);
}

function getTableColumns() {
	return [
		{ label: "Date", getValue: (row) => formatDateForDisplay(row) },
		{ label: "Time", getValue: (row) => row.Time },
		{ label: "Depth (m)", getValue: (row) => row.Depth },
		{ label: "Temperature (degC)", getValue: (row) => row.Temperature },
		{ label: "Pressure (barA)", getValue: (row) => row.Pressure },
		{ label: "Frequency (hz)", getValue: (row) => row.Frequency },
		{ label: "Tool Speed (m/s)", getValue: (row) => row.Speed },
		{ label: "Delta Time (h)", getValue: (row) => row.DeltaTime },
		{ label: "Line Tension (lb)", getValue: (row) => row.Tension },
		{ label: "WHP (barG)", getValue: (row) => row.WHP },
		{ label: "Caliper-X (in)", getValue: (row) => row.CaliperX },
		{ label: "Caliper-Y (in)", getValue: (row) => row.CaliperY }
	];
}

function updateDataTable(data) {
	const table = document.getElementById("inputDataTable");
	if (!table) {
		return;
	}

	const thead = table.querySelector("thead");
	const tbody = table.querySelector("tbody");
	const columns = getTableColumns();
	const caption = document.getElementById("dataTableCaption");

	if (caption) {
		caption.textContent = "Showing the current plotted dataset";
	}
	thead.innerHTML = `<tr>${columns.map((column) => `<th>${column.label}</th>`).join("")}</tr>`;

	if (!data || data.length === 0) {
		tbody.innerHTML = '<tr><td class="data-table-empty" colspan="12">No rows to display for the current selection.</td></tr>';
		return;
	}

	tbody.innerHTML = data
		.map(
			(row) =>
				`<tr>${columns
					.map((column) => `<td>${escapeHtml(formatTableValue(column.getValue(row)))}</td>`)
					.join("")}</tr>`
		)
		.join("");
}

// Function to create the first plot
function createPlot1(data) {
	const traces = [
		{
			x: data.map((d) => d.DateTime),
			y: data.map((d) => d.Depth),
			mode: "lines",
			name: "Depth (m)",
			yaxis: "y1"
		},
		{
			x: data.map((d) => d.DateTime),
			y: data.map((d) => d.Speed),
			mode: "lines",
			name: "Speed (m/s)",
			yaxis: "y3"
		},
		{
			x: data.map((d) => d.DateTime),
			y: data.map((d) => d.Tension),
			mode: "lines",
			name: "Tension (lb)",
			yaxis: "y1"
		},
		{
			x: data.map((d) => d.DateTime),
			y: data.map((d) => d.Pressure),
			mode: "lines",
			name: "Pressure (barA)",
			yaxis: "y2"
		},
		{
			x: data.map((d) => d.DateTime),
			y: data.map((d) => d.Temperature),
			mode: "lines",
			name: "Temperature (°C)",
			yaxis: "y2"
		},
		{
			x: data.map((d) => d.DateTime),
			y: data.map((d) => d.Frequency),
			mode: "lines",
			name: "Frequency (hz)",
			yaxis: "y2"
		},
		{
			x: data.map((d) => d.DateTime),
			y: data.map((d) => d.WHP),
			mode: "lines",
			name: "WHP (barG)",
			yaxis: "y2"
		},
		{
			x: data.map((d) => d.DateTime),
			y: data.map((d) => d.CaliperX),
			mode: "lines",
			name: "Caliper-X (in)",
			yaxis: "y2"
		},
		{
			x: data.map((d) => d.DateTime),
			y: data.map((d) => d.CaliperY),
			mode: "lines",
			name: "Caliper-Y (in)",
			yaxis: "y2"
		}
	];
	traces[4].name = "Temperature (degC)";

	const layout = {
		title: {
			text: "Time Based Plot",
			x: 0
		},
		margin: {
			l: 20,
			r: 20,
			t: 50,
			b: 60
		},
		xaxis: {
			title: {
				text: "Time"
			},
			showgrid: true,
			automargin: true,
			tickangle: 0
		},
		yaxis: {
			title: {
				text: "Depth - Tension - Speed",
				standoff: 5
			},
			side: "left",
			showgrid: false,
			zeroline: false,
			automargin: true
		},
		yaxis2: {
			title: {
				text: "Pres - Temp - Freq - Cali",
				standoff: 10
			},
			overlaying: "y",
			side: "right",
			position: 1.0,
			pad: { l: 0, r: 40 }
		},
		yaxis3: {
			title: {
				text: ""
			},
			overlaying: "y",
			side: "left",
			showgrid: false,
			zeroline: false,
			automargin: true,
			showticklabels: false,
			ticks: '',
		},
		legend: {
			x: 1.07,
			y: 0.5,
			xanchor: "left",
			bgcolor: "rgba(255,255,255,0.8)",
			font: {
				size: 12
			}
		}
	};

	Plotly.newPlot("plot1", traces, layout, {
		editable: true,
		doubleClick: "reset+autosize",
		edits: {
			axisTitleText: false,
			legendText: false
		}
	});
}

// Function to create the second plot
function createPlot2(data) {
	const traces = [
		{
			x: data.map((d) => clampOrNull(d.Pressure, 0, 300)),
			y: data.map((d) => d.Depth),
			mode: "lines",
			name: "Pressure (barA)",
			xaxis: "x",
			yaxis: "y"
		},
		{
			x: data.map((d) => clampOrNull(d.Temperature, 0, 350)),
			y: data.map((d) => d.Depth),
			mode: "lines",
			name: "Temperature (°C)",
			xaxis: "x",
			yaxis: "y"
		},
		{
			x: data.map((d) => d.Frequency),
			y: data.map((d) => d.Depth),
			mode: "lines",
			name: "Frequency (hz)",
			xaxis: "x2",
			yaxis: "y"
		}
	];
	traces[1].name = "Temperature (degC)";

	const layout = {
		title: {
			text: "Depth Based Plot",
			x: 0
		},
		yaxis: {
			title: {
				text: "Depth (m)"
			},
			autorange: "reversed",
			showgrid: true
		},
		xaxis: {
			title: {
				text: "Pressure - Temperature"
			},
			range: [0, 300]
		},
		xaxis2: {
			title: {
				text: "Frequency"
			},
			overlaying: "x",
			side: "top",
			range: [-30, 30]
		}
	};

	Plotly.newPlot("plot2", traces, layout, {
		editable: true,
		doubleClick: "reset+autosize",
		edits: {
			axisTitleText: false,
			legendText: false
		}
	});
}

// Function to create the third plot
function createPlot3(data) {
	const traces = [
		{
			x: data.map((d) => d.CaliperX),
			y: data.map((d) => d.Depth),
			mode: "lines",
			name: "Caliper-X (inches)",
			xaxis: "x2",
			yaxis: "y"
		},
		{
			x: data.map((d) => d.CaliperY),
			y: data.map((d) => d.Depth),
			mode: "lines",
			name: "Caliper-Y (inches)",
			xaxis: "x",
			yaxis: "y"
		}
	];

	const layout = {
		title: {
			text: "Caliper Plot",
			x: 0
		},
		yaxis: {
			title: {
				text: "Depth (m)"
			},
			autorange: "reversed",
			showgrid: true
		},
		xaxis: {
			title: {
				text: "Caliper-Y"
			},
			range: [-20, 20],
			side: "bottom"
		},
		xaxis2: {
			title: {
				text: "Caliper-X"
			},
			range: [20, -20],
			overlaying: "x",
			side: "top"
		},
		shapes: [...wellConfigShapes]
	};

	const config = {
		editable: true,
		doubleClick: "reset+autosize",
		edits: {
			shapePosition: false,
			shapeSize: false,
			axisTitleText: false,
			legendText: false
		}
	};

	Plotly.newPlot("plot3", traces, layout, config);
}

// Function to export data as CSV
function exportDataToCSV() {
	const dataToExport = filteredData.length > 0 ? filteredData : cleanedData;

	if (dataToExport.length === 0) {
		alert("No data available to export. Please upload and process a CSV file first.");
		return;
	}

	let metadata = [
		["Contractor:"],
		["Well Name:"],
		["Well Status:"],
		["Pre-WHP:"],
		["Post-WHP:"],
		["Tool Serial:"],
		["Spinner:"],
		["Depth Reference:"],
		["Data Version:"],
		[""]
	];

	let headers = [
		"dd/mm/yyyy",
		"Time",
		"Depth (m)",
		"Temperature (degC)",
		"Pressure (barA)",
		"Frequency (hz)",
		"Tool Speed (m/s)",
		"Delta Time (h)",
		"Line Tension (lb)",
		"WHP (barG)",
		"Caliper-X (in)",
		"Caliper-Y (in)"
	];

	function toDDMMYYYYfromRow(row) {
		if (typeof row.ISO8601 === "string") {
			const isoDatePart = row.ISO8601.split("T")[0];
			const isoParts = isoDatePart.split("-");
			if (isoParts.length === 3) {
				const [year, month, day] = isoParts;
				return `${day}/${month}/${year}`;
			}
		}

		if (row.DateTime instanceof Date && !isNaN(row.DateTime)) {
			const day = String(row.DateTime.getDate()).padStart(2, "0");
			const month = String(row.DateTime.getMonth() + 1).padStart(2, "0");
			const year = row.DateTime.getFullYear();
			return `${day}/${month}/${year}`;
		}

		const dateParts = String(row.Date || "").trim().split(/[\/-]/);
		if (dateParts.length === 3 && dateParts[2].length === 4) {
			const [first, second, year] = dateParts;
			const day = parseInt(first, 10) > 12 ? first : second;
			const month = parseInt(first, 10) > 12 ? second : first;
			return `${String(day).padStart(2, "0")}/${String(month).padStart(2, "0")}/${year}`;
		}

		return String(row.Date || "").trim();
	}

	let csvRows = dataToExport.map((row) => [
		toDDMMYYYYfromRow(row),
		formatTimeForExport(row.Time),
		row.Depth,
		row.Temperature,
		row.Pressure,
		row.Frequency,
		row.Speed,
		row.DeltaTime,
		row.Tension,
		row.WHP,
		row.CaliperX,
		row.CaliperY
	]);

	let finalCsvArray = [...metadata, headers, ...csvRows];
	let csv = Papa.unparse(finalCsvArray);

	let blob = new Blob([csv], {
		type: "text/csv;charset=utf-8;"
	});
	let link = document.createElement("a");
	link.href = URL.createObjectURL(blob);
	link.download = "formatted_data.csv";
	link.click();
}

// Function to parse Excel datetime
function parseExcelDateTime(excelValue) {
	if (typeof excelValue === "number") {
		const date = XLSX.SSF.parse_date_code(excelValue);
		return new Date(date.y, date.m - 1, date.d, date.H, date.M, date.S);
	}
	const [datePart, timePart] = excelValue.split(" ");
	const [day, month, year] = datePart.split("/");
	const [hours, minutes, seconds] = timePart.split(":");
	return new Date(year, month - 1, day, hours, minutes, seconds);
}

// Function to handle WHP file upload
document.getElementById("whpFile").addEventListener("change", function (e) {
	const file = e.target.files[0];
	if (!file) return;

	const reader = new FileReader();
	reader.onload = function (e) {
		try {
			const data = new Uint8Array(e.target.result);
			const workbook = XLSX.read(data, {
				type: "array"
			});
			const sheet = workbook.Sheets["Data"];

			// Parse start time and interval
			whpStartTime = parseExcelDateTime(sheet["B8"].v);
			whpInterval = sheet["B7"].v;

			// Parse WHP values
			whpData = [];
			let row = 15;
			while (sheet[`B${row}`]) {
				whpData.push(parseFloat(sheet[`B${row}`].v));
				row++;
			}

			document.getElementById("whpStatus").textContent = `Loaded ${whpData.length} WHP values. Ready to merge.`;
			document.getElementById("mergeButton").disabled = false;
		} catch (error) {
			document.getElementById("whpStatus").textContent = "Error parsing WHP file. Check file format.";
			console.error("WHP Parsing Error:", error);
		}
	};
	reader.readAsArrayBuffer(file);
});

// Function to merge WHP data
function mergeWHP() {
	if (!whpData.length || !cleanedData.length) {
		alert("Please load both CSV and WHP files first.");
		return;
	}

	// Calculate time for each WHP value
	const whpTimes = whpData.map((_, i) => new Date(whpStartTime.getTime() + i * whpInterval * 1000));

	// Merge WHP data with closest CSV timestamps
	cleanedData.forEach((row) => {
		const csvTime = row.DateTime.getTime();
		let closestIndex = 0;
		let minDiff = Infinity;

		whpTimes.forEach((whpTime, index) => {
			const diff = Math.abs(whpTime - csvTime);
			if (diff < minDiff) {
				minDiff = diff;
				closestIndex = index;
			}
		});

		// Allow 0.5 second tolerance
		if (minDiff <= 500) {
			row.WHP = whpData[closestIndex];
		}
	});

	// Update filtered data and plots
	applyRangeFilters();
	document.getElementById("whpStatus").textContent = `Merged ${whpData.length} WHP values successfully!`;
	document.getElementById("mergeButton").disabled = true;
}

function applyGlobalShifts() {
	// Get shift values
	currentGlobalShift = parseInt(document.getElementById("globalSampleShift").value) || 0;
	currentDepthShiftMeters = parseFloat(document.getElementById("depthVerticalShift").value) || 0;

	// Apply sample shift to ALL parameters
	cleanedData.forEach((row, index) => {
		const sourceIndex = index - currentGlobalShift;
		const validSource = sourceIndex >= 0 && sourceIndex < cleanedData.length;

		// Shift all three parameters from source index
		row.Depth = validSource ? cleanedData[sourceIndex].OriginalDepth : null;
		row.Speed = validSource ? cleanedData[sourceIndex].OriginalSpeed : null;
		row.Tension = validSource ? cleanedData[sourceIndex].OriginalTension : null;
	});

	// Apply vertical depth shift AFTER sample shift
	cleanedData.forEach((row) => {
		if (row.Depth !== null) {
			row.Depth += currentDepthShiftMeters;
		}
	});

	applyRangeFilters();
	updateGlobalShiftsDisplay();
}

// Reset function
function resetGlobalShifts() {
	currentGlobalShift = 0;
	currentDepthShiftMeters = 0;

	// Reset to original values for ALL parameters
	cleanedData.forEach((row) => {
		row.Depth = row.OriginalDepth;
		row.Speed = row.OriginalSpeed;
		row.Tension = row.OriginalTension;
	});

	// Clear both input fields
	document.getElementById("globalSampleShift").value = "";
	document.getElementById("depthVerticalShift").value = "";

	applyRangeFilters();
	document.getElementById("activeGlobalShifts").textContent = "None";
}

// Updated display function
function updateGlobalShiftsDisplay() {
	const shifts = [];
	if (currentGlobalShift !== 0) shifts.push(`Samples: ${currentGlobalShift}`);
	if (currentDepthShiftMeters !== 0) shifts.push(`Depth: ${currentDepthShiftMeters.toFixed(2)}m`);

	const display = shifts.length > 0 ? shifts.join(", ") : "None";
	document.getElementById("activeGlobalShifts").textContent = display;
}

function plotWellConfig() {
	// Get input values
	const casingOD = parseFloat(document.getElementById("casingOD").value);
	const casingID = parseFloat(document.getElementById("casingID").value);
	const tol1 = parseFloat(document.getElementById("tol1").value);
	const liner1OD = parseFloat(document.getElementById("liner1OD").value);
	const liner1ID = parseFloat(document.getElementById("liner1ID").value);
	const tol2 = parseFloat(document.getElementById("tol2").value);
	const liner2OD = parseFloat(document.getElementById("liner2OD").value);
	const liner2ID = parseFloat(document.getElementById("liner2ID").value);

	// Validate mandatory casing parameters
	if (isNaN(casingOD) || isNaN(casingID)) {
		alert("Casing OD and Casing ID are required.");
		return;
	}

	// Check if Liner1 parameters are provided
	const hasLiner1 = !isNaN(liner1OD) && !isNaN(liner1ID);
	if (hasLiner1 && isNaN(tol1)) {
		alert("TOL#1 is required when Liner#1 OD and ID are provided.");
		return;
	}

	// Get max depth from CSV data
	if (cleanedData.length === 0) {
		alert("No CSV data available. Upload a CSV file first.");
		return;
	}

	const maxDepth = cleanedData
  		.map((d) => d.Depth)
  		.filter((d) => d !== null)
  		.reduce((max, current) => Math.max(max, current), -Infinity);

	// Define casing end: TOL1 (if valid) or maxDepth
	let casingEnd = hasLiner1 ? tol1 : isNaN(tol1) ? maxDepth : tol1;
	casingEnd = Math.min(casingEnd, maxDepth); // Ensure casing does not exceed max depth

	// Build sections
	const sections = [];

	// 1. Casing Section (0 to casingEnd)
	sections.push({
		od: casingOD,
		id: casingID,
		start: 0,
		end: casingEnd,
		color: "rgba(0, 100, 255, 0.1)"
	});

	// 2. Liner1 Section (if provided)
	if (hasLiner1) {
		const liner1End = isNaN(tol2) ? maxDepth : Math.min(tol2, maxDepth);
		sections.push({
			od: liner1OD,
			id: liner1ID,
			start: casingEnd,
			end: liner1End,
			color: "rgba(0, 200, 0, 0.1)"
		});
	}

	// 3. Liner2 Section (if TOL2 and parameters are provided)
	if (!isNaN(tol2) && !isNaN(liner2OD) && !isNaN(liner2ID)) {
		const liner2Start = Math.min(tol2, maxDepth);
		if (liner2Start < maxDepth) {
			sections.push({
				od: liner2OD,
				id: liner2ID,
				start: liner2Start,
				end: maxDepth,
				color: "rgba(255, 50, 0, 0.1)"
			});
		}
	}

	// Create mirrored shapes for Caliper-X (x) and Caliper-Y (x2)
	const shapes = [];
	sections.forEach((section) => {
		const x0 = Math.min(section.id, section.od);
		const x1 = Math.max(section.id, section.od);

		// Primary axis (Caliper-X)
		shapes.push({
			type: "rect",
			xref: "x",
			yref: "y",
			x0: x0,
			x1: x1,
			y0: section.start,
			y1: section.end,
			fillcolor: section.color,
			line: {
				width: 0
			},
			editable: false,
			layer: "below"
		});

		// Mirrored axis (Caliper-Y)
		shapes.push({
			type: "rect",
			xref: "x2",
			yref: "y",
			x0: x0,
			x1: x1,
			y0: section.start,
			y1: section.end,
			fillcolor: section.color,
			line: {
				width: 0
			},
			editable: false,
			layer: "below"
		});
	});

	// Store shapes globally
	wellConfigShapes = shapes;
	// Update Plot 3 with new configuration
	Plotly.relayout("plot3", {
		shapes: [...wellConfigShapes],
		edits: {
			shapePosition: false
		}
	});
}

// Function to apply shift on caliper and update plot 3
function applyShift() {
	const caliper = document.getElementById("caliperShiftSelect").value;
	const shiftValue = parseFloat(document.getElementById("shiftValue").value);

	if (!caliper || isNaN(shiftValue)) {
		alert("Please select a caliper and enter a valid shift value.");
		return;
	}

	// Update shift values
	if (caliper === "CaliperX") {
		currentShiftX += shiftValue;
	} else {
		currentShiftY += shiftValue;
	}

	// Apply shift to cleanedData
	cleanedData.forEach((row) => {
		if (row.OriginalCaliperX !== null) {
			row.CaliperX = row.OriginalCaliperX + currentShiftX;
		}
		if (row.OriginalCaliperY !== null) {
			row.CaliperY = row.OriginalCaliperY + currentShiftY;
		}
	});

	// Reapply active filters and update plots
	applyRangeFilters();
	document.getElementById("statusMessage").textContent =
		`Shift applied: ${caliper} ${shiftValue >= 0 ? "+" : ""}${shiftValue.toFixed(2)} inches`;
	updateShiftDisplay();
}

function resetShift() {
	currentShiftX = 0;
	currentShiftY = 0;

	// Reset to original values
	cleanedData.forEach((row) => {
		if (row.OriginalCaliperX !== null) {
			row.CaliperX = row.OriginalCaliperX;
		}
		if (row.OriginalCaliperY !== null) {
			row.CaliperY = row.OriginalCaliperY;
		}
	});

	// Reapply active filters and update plots
	applyRangeFilters();
	document.getElementById("statusMessage").textContent = "Caliper shifts reset to original values";
	document.getElementById("activeShiftList").innerHTML = "None";
}

// Function to update shift display
function updateShiftDisplay() {
	const shiftList = document.getElementById("activeShiftList");
	const shifts = [];

	if (currentShiftX !== 0) {
		shifts.push(`Caliper-X: ${currentShiftX.toFixed(2)}"`);
	}
	if (currentShiftY !== 0) {
		shifts.push(`Caliper-Y: ${currentShiftY.toFixed(2)}"`);
	}

	shiftList.innerHTML =
		shifts.length > 0 ? shifts.map((s) => `<span class="active-filter-item">${s}</span>`).join("") : "None";
}

function exportWellcadInput() {
	if (filteredData.length === 0) {
		alert("No data available to export. Please apply filters first.");
		return;
	}

	const casingID = parseFloat(document.getElementById("casingID").value);
	const casingOD = parseFloat(document.getElementById("casingOD").value);
	const tol1 = parseFloat(document.getElementById("tol1").value);
	const liner1ID = parseFloat(document.getElementById("liner1ID").value);
	const liner1OD = parseFloat(document.getElementById("liner1OD").value);
	const tol2 = parseFloat(document.getElementById("tol2").value);
	const liner2ID = parseFloat(document.getElementById("liner2ID").value);
	const liner2OD = parseFloat(document.getElementById("liner2OD").value);
	const hasLiner1 = !isNaN(liner1ID) && !isNaN(liner1OD);
	const hasLiner2 = !isNaN(liner2ID) && !isNaN(liner2OD);

	if (isNaN(casingID) || isNaN(casingOD)) {
		alert("Casing ID and Casing OD are required for WellCAD export.");
		return;
	}

	if (!isNaN(tol1) && !hasLiner1) {
		alert("Enter Liner#1 ID and OD before exporting data below TOL#1.");
		return;
	}

	if (!isNaN(tol2) && !hasLiner2) {
		alert("Enter Liner#2 ID and OD before exporting data below TOL#2.");
		return;
	}

	let csvRows = [];
	let cumulativeVolumeLiters = 0;

	csvRows.push([
		"Depth",
		"X",
		"Y",
		"Temperature",
		"Minimum ID",
		"Cumulative Scale Volume",
		"Well ID",
		"Well OD",
		"Well ID#1",
		"Well OD#1"
	]);
	csvRows.push(["m", "in", "in", "degC", "in", "liters", "in", "in", "in", "in"]);

	const validData = filteredData
		.filter((d) => d.CaliperX != null && d.CaliperY != null && d.Depth != null)
		.sort((a, b) => a.Depth - b.Depth);

	if (validData.length < 2) {
		alert("Not enough valid depth data to calculate.");
		return;
	}

	const minDepth = validData[0].Depth;
	const maxDepth = validData[validData.length - 1].Depth;
	const avgInterval = (maxDepth - minDepth) / (validData.length - 1);
	const avgIntervalInches = avgInterval * 39.3701;

	function interpolate(depth, key) {
		for (let i = 0; i < validData.length - 1; i++) {
			const d0 = validData[i];
			const d1 = validData[i + 1];
			if (depth >= d0.Depth && depth <= d1.Depth) {
				const ratio = (depth - d0.Depth) / (d1.Depth - d0.Depth);
				const val0 = d0[key];
				const val1 = d1[key];
				return val0 + ratio * (val1 - val0);
			}
		}
		return validData[validData.length - 1][key]; // fallback
	}

	for (let depth = minDepth; depth <= maxDepth; depth += avgInterval) {
		const calX = interpolate(depth, "CaliperX");
		const calY = interpolate(depth, "CaliperY");
		const temp = interpolate(depth, "Temperature");

		const minID = Math.min(calX, calY);
		const measuredArea = (Math.PI / 4) * calX * calY;

		let nominalID = casingID;
		let nominalOD = casingOD;
		if (!isNaN(tol2) && hasLiner2 && depth > tol2) {
			nominalID = liner2ID;
			nominalOD = liner2OD;
		} else if (!isNaN(tol1) && hasLiner1 && depth > tol1) {
			nominalID = liner1ID;
			nominalOD = liner1OD;
		}

		const nominalArea = (Math.PI / 4) * Math.pow(nominalID, 2);
		let deltaArea = nominalArea - measuredArea;
		if (deltaArea < 0) deltaArea = 0;

		const volumeIn3 = deltaArea * avgIntervalInches;
		const volumeLiters = volumeIn3 * 0.0163871;
		cumulativeVolumeLiters += volumeLiters;

		csvRows.push([
			depth.toFixed(3),
			calX.toFixed(3),
			calY.toFixed(3),
			temp != null ? temp.toFixed(2) : "",
			minID.toFixed(3),
			cumulativeVolumeLiters.toFixed(3),
			nominalID.toFixed(3),
			nominalOD.toFixed(3),
			nominalID.toFixed(3),
			nominalOD.toFixed(3)
		]);
	}

	const csvContent = csvRows.map((e) => e.join(",")).join("\n");
	const blob = new Blob([csvContent], {
		type: "text/csv;charset=utf-8;"
	});
	const link = document.createElement("a");
	link.href = URL.createObjectURL(blob);
	link.download = "wellcad_input_scale_volume.csv";
	link.click();
}

// Enable/disable Gaussian filter parameters based on column selection
document.getElementById("gaussianColumn").addEventListener("change", function () {
	const columnSelected = this.value !== "";
	document.getElementById("gaussianSigma").disabled = !columnSelected;
	document.getElementById("gaussianWindow").disabled = !columnSelected;
});

document.getElementById("medianColumn").addEventListener("change", function () {
	const columnSelected = this.value !== "";
	document.getElementById("medianWindow").disabled = !columnSelected;
});

document.querySelector('label[for="gaussianSigma"]').textContent = "Sigma:";

document.querySelectorAll(".collapsible-toggle").forEach((toggle) => {
	toggle.addEventListener("click", () => {
		const content = toggle.nextElementSibling;
		content.classList.toggle("collapsed");
		toggle.classList.toggle("collapsed");
	});
});

// Main function to handle file upload and processing
document.getElementById("csvFile").addEventListener("change", function (event) {
	const file = event.target.files[0];
	if (!file) return;

	document.getElementById("statusMessage").textContent = "Processing CSV file...";

	Papa.parse(file, {
		worker: true, // parse in a Web Worker
		skipEmptyLines: "greedy", // ignore empty junk rows
		dynamicTyping: false, // reduces some overhead
		complete: function (results) {
			const formatInfo = detectCsvFormat(results.data);
			if (!formatInfo) {
				document.getElementById("statusMessage").textContent =
					"Could not detect a supported CSV format. Use a raw PTS export or a formatted_data export.";
				return;
			}

			validateColumns(formatInfo.headers, formatInfo.format); // Log warnings for missing columns

			cleanedData = cleanData(results.data, formatInfo); // Store cleaned data globally
			if (cleanedData.length === 0) {
				alert("No valid data found in the CSV file.");
				return;
			}

			// Reset all filters
			rangeFilteredData = [...cleanedData];
			filteredData = [...cleanedData];
			currentResampleRate = null;
			currentGaussianSettings = [];
			currentMedianSettings = [];
			currentShiftX = 0;
			currentShiftY = 0;
			currentGlobalShift = 0;
			currentDepthShiftMeters = 0;
			wellConfigShapes = [];

			// Auto-set filter ranges based on data
			const depths = cleanedData.map((d) => d.Depth).filter((d) => d !== null);
			if (depths.length > 0) {
				let minDepth = depths[0];
				let maxDepth = depths[0];
				for (let i = 1; i < depths.length; i++) {
					const d = depths[i];
					if (d < minDepth) minDepth = d;
					if (d > maxDepth) maxDepth = d;
				}
				document.getElementById("minDepth").placeholder = minDepth.toFixed(1);
				document.getElementById("maxDepth").placeholder = maxDepth.toFixed(1);
			}

			// Auto-set time range
			const times = cleanedData.map((d) => d.Time);
			if (times.length > 0) {
				document.getElementById("startTime").placeholder = times[0];
				document.getElementById("endTime").placeholder = times[times.length - 1];
			}

			// Reset filter controls
			document.getElementById("minDepth").value = "";
			document.getElementById("maxDepth").value = "";
			document.getElementById("startTime").value = "";
			document.getElementById("endTime").value = "";
			document.getElementById("gaussianColumn").value = "";
			document.getElementById("gaussianSigma").value = "1.0";
			document.getElementById("gaussianWindow").value = "5";
			document.getElementById("medianColumn").value = "";
			document.getElementById("medianWindow").value = "5";
			document.getElementById("gaussianSigma").disabled = true;
			document.getElementById("gaussianWindow").disabled = true;
			document.getElementById("medianWindow").disabled = true;
			document.getElementById("globalSampleShift").value = "";
			document.getElementById("depthVerticalShift").value = "";
			document.getElementById("caliperShiftSelect").value = "";
			document.getElementById("shiftValue").value = "";
			document.getElementById("activeSampleRate").textContent = "Original";
			document.getElementById("activeGlobalShifts").textContent = "None";
			document.getElementById("activeShiftList").innerHTML = "None";

			// Create plots with all data initially
			filteredData = applyAllActiveFilters(rangeFilteredData);
			refreshDataViews();
			updateActiveFiltersDisplay();

			document.getElementById("statusMessage").textContent =
				formatInfo.format === "formatted"
					? "Formatted CSV processed successfully!"
					: "CSV file processed successfully!";
			document.getElementById("mergeButton").disabled = !(cleanedData.length && whpData.length);
		},
		error: function (error) {
			document.getElementById("statusMessage").textContent =
				"Error parsing CSV file. Please check the file format.";
			console.error("CSV Parsing Error:", error);
		}
	});
});

function updateActiveFiltersDisplay() {
	const filtersList = document.getElementById("activeFiltersList");
	const allFilters = [
		...currentGaussianSettings.map(
			(f) =>
				`<span class="active-filter-item">Gaussian ${f.column} (sigma=${f.sigma}, win=${f.windowSize})</span>`
		),
		...currentMedianSettings.map(
			(f) => `<span class="active-filter-item">Median ${f.column} (win=${f.windowSize})</span>`
		)
	];

	filtersList.innerHTML = allFilters.length > 0 ? allFilters.join("") : "None";
}

function applyGaussianFilter() {
	if (cleanedData.length === 0) {
		alert("No data available to filter. Please upload a CSV file first.");
		return;
	}

	const column = document.getElementById("gaussianColumn").value;
	const sigma = parseFloat(document.getElementById("gaussianSigma").value);
	const windowSize = parseInt(document.getElementById("gaussianWindow").value);

	if (!column) {
		alert("Please select a column to apply Gaussian filter.");
		return;
	}

	currentGaussianSettings = currentGaussianSettings.filter((f) => f.column !== column);
	currentGaussianSettings.push({
		column: column,
		sigma: sigma,
		windowSize: windowSize
	});

	filteredData = applyAllActiveFilters(rangeFilteredData);

	refreshDataViews();
	updateActiveFiltersDisplay();
	document.getElementById("statusMessage").textContent =
		`Gaussian filter applied to ${column} (sigma=${sigma}, window=${windowSize}).`;
}

function updateDepthPassPlot() {
	createPlot2(filteredData);
	createPlot3(filteredData);
}

// Live override keeps the depth plot pass-split behavior in one place.
function createPlot2(data) {
	const traces = [];
	const { showDown, showUp } = getDepthPassSelection();
	if (showDown) {
		const downTraces = [
			buildDepthPassTrace(data, {
				direction: "down",
				getX: (d) => clampOrNull(d.Pressure, 0, 300),
				name: "Pressure (Down Pass)",
				xaxis: "x",
				color: "#1f77b4",
				dash: "solid"
			}),
			buildDepthPassTrace(data, {
				direction: "down",
				getX: (d) => clampOrNull(d.Temperature, 0, 350),
				name: "Temperature (Down Pass)",
				xaxis: "x",
				color: "#d62728",
				dash: "solid"
			}),
			buildDepthPassTrace(data, {
				direction: "down",
				getX: (d) => d.Frequency,
				name: "Frequency (Down Pass)",
				xaxis: "x2",
				color: "#2ca02c",
				dash: "solid"
			})
		].filter(Boolean);

		traces.push(...downTraces);
	}

	if (showUp) {
		const upTraces = [
			buildDepthPassTrace(data, {
				direction: "up",
				getX: (d) => clampOrNull(d.Pressure, 0, 300),
				name: "Pressure (Up Pass)",
				xaxis: "x",
				color: "#1f77b4",
				dash: "dash"
			}),
			buildDepthPassTrace(data, {
				direction: "up",
				getX: (d) => clampOrNull(d.Temperature, 0, 350),
				name: "Temperature (Up Pass)",
				xaxis: "x",
				color: "#d62728",
				dash: "dash"
			}),
			buildDepthPassTrace(data, {
				direction: "up",
				getX: (d) => d.Frequency,
				name: "Frequency (Up Pass)",
				xaxis: "x2",
				color: "#2ca02c",
				dash: "dash"
			})
		].filter(Boolean);

		traces.push(...upTraces);
	}

	const layout = {
		title: {
			text: "Depth Based Plot",
			x: 0
		},
		yaxis: {
			title: {
				text: "Depth (m)"
			},
			autorange: "reversed",
			showgrid: true
		},
		xaxis: {
			title: {
				text: "Pressure - Temperature"
			},
			range: [0, 300]
		},
		xaxis2: {
			title: {
				text: "Frequency"
			},
			overlaying: "x",
			side: "top",
			range: [-30, 30]
		},
		annotations:
			traces.length === 0
				? [
						{
							x: 0.5,
							y: 0.5,
							xref: "paper",
							yref: "paper",
							text: "Select an up pass or down pass to display depth data.",
							showarrow: false,
							font: {
								size: 14,
								color: "#5b6570"
							}
						}
					]
				: []
	};

	Plotly.newPlot("plot2", traces, layout, {
		editable: true,
		doubleClick: "reset+autosize",
		edits: {
			axisTitleText: false,
			legendText: false
		}
	});
}

// Live override keeps the caliper plot pass-split behavior in one place.
function createPlot3(data) {
	const traces = [];
	const { showDown, showUp } = getDepthPassSelection();

	if (showDown) {
		const downTraces = [
			buildDepthPassTrace(data, {
				direction: "down",
				getX: (d) => d.CaliperX,
				name: "Caliper-X (Down Pass)",
				xaxis: "x2",
				color: "#1f77b4",
				dash: "solid"
			}),
			buildDepthPassTrace(data, {
				direction: "down",
				getX: (d) => d.CaliperY,
				name: "Caliper-Y (Down Pass)",
				xaxis: "x",
				color: "#d62728",
				dash: "solid"
			})
		].filter(Boolean);

		traces.push(...downTraces);
	}

	if (showUp) {
		const upTraces = [
			buildDepthPassTrace(data, {
				direction: "up",
				getX: (d) => d.CaliperX,
				name: "Caliper-X (Up Pass)",
				xaxis: "x2",
				color: "#1f77b4",
				dash: "dash"
			}),
			buildDepthPassTrace(data, {
				direction: "up",
				getX: (d) => d.CaliperY,
				name: "Caliper-Y (Up Pass)",
				xaxis: "x",
				color: "#d62728",
				dash: "dash"
			})
		].filter(Boolean);

		traces.push(...upTraces);
	}

	const layout = {
		title: {
			text: "Caliper Plot",
			x: 0
		},
		yaxis: {
			title: {
				text: "Depth (m)"
			},
			autorange: "reversed",
			showgrid: true
		},
		xaxis: {
			title: {
				text: "Caliper-Y"
			},
			range: [-20, 20],
			side: "bottom"
		},
		xaxis2: {
			title: {
				text: "Caliper-X"
			},
			range: [20, -20],
			overlaying: "x",
			side: "top"
		},
		shapes: [...wellConfigShapes],
		annotations:
			traces.length === 0
				? [
						{
							x: 0.5,
							y: 0.5,
							xref: "paper",
							yref: "paper",
							text: "Select an up pass or down pass to display caliper data.",
							showarrow: false,
							font: {
								size: 14,
								color: "#5b6570"
							}
						}
					]
				: []
	};

	const config = {
		editable: true,
		doubleClick: "reset+autosize",
		edits: {
			shapePosition: false,
			shapeSize: false,
			axisTitleText: false,
			legendText: false
		}
	};

	Plotly.newPlot("plot3", traces, layout, config);
}

document.getElementById("showDownPass").addEventListener("change", updateDepthPassPlot);
document.getElementById("showUpPass").addEventListener("change", updateDepthPassPlot);

bindManualPlotReset("plot1", resetPlot1Axes);
bindManualPlotReset("plot2", resetPlot2Axes);
bindManualPlotReset("plot3", resetPlot3Axes);
