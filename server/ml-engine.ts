import * as XLSX from "xlsx";
import type { IStorage } from "./storage";

interface EnergyDataPoint {
  timestamp: Date;
  energyValue: number;
  hour: number;
  isWeekend: boolean;
  temperature: number;
  occupancy: number;
}

// Enhanced historian file processing
export async function processHistorianFile(workbook: XLSX.WorkBook, storage: IStorage): Promise<number> {
  let recordsProcessed = 0;
  
  for (const sheetName of workbook.SheetNames) {
    const sheet = workbook.Sheets[sheetName];
    let data: any[] = XLSX.utils.sheet_to_json(sheet);
    const tableMatch = sheetName.match(/\d+/);
    const tableNumber = tableMatch ? parseInt(tableMatch[0]) : 1;

    // If object-mode returned no rows (headers not in first row), try matrix mode detection
    if (!Array.isArray(data) || data.length === 0) {
      const matrix: any[][] = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: null });
      if (matrix && matrix.length > 0) {
        // Scan first N rows to detect which columns look like timestamp vs numeric energy
        const rowsToScan = Math.min(200, matrix.length);
        const colCount = Math.max(...matrix.slice(0, rowsToScan).map(r => r.length));
        const dateScores: number[] = Array(colCount).fill(0);
        const numericScores: number[] = Array(colCount).fill(0);

        for (let r = 0; r < rowsToScan; r++) {
          const row = matrix[r] || [];
          for (let c = 0; c < colCount; c++) {
            const v = row[c];
            // date-like
            if (v instanceof Date || (typeof v === 'string' && !isNaN(new Date(v).getTime()))) {
              dateScores[c] += 1;
            }
            // excel serial
            if (typeof v === 'number' && v > 20000 && v < 60000) {
              dateScores[c] += 0.5;
            }
            // numeric
            const num = typeof v === 'number' ? v : (typeof v === 'string' ? parseFloat(v) : NaN);
            if (!isNaN(num)) {
              numericScores[c] += Math.min(Math.abs(num), 1_000_000) > 0 ? 1 : 0;
            }
          }
        }

        const tsCol = dateScores.indexOf(Math.max(...dateScores));
        const energyCol = numericScores
          .map((score, idx) => ({ score, idx }))
          .filter(x => x.idx !== tsCol)
          .sort((a, b) => b.score - a.score)[0]?.idx ?? -1;

        if (tsCol >= 0 && energyCol >= 0) {
          data = matrix
            .map(row => {
              const tsVal = row[tsCol];
              const enVal = row[energyCol];
              if (tsVal == null || enVal == null) return null;
              return { __timestamp: tsVal, __energy: enVal };
            })
            .filter(Boolean) as any[];
        }
      }
    }

    for (const row of data as any[]) {
      try {
        // Try known header names first
        let timestampValue = 
          row['Timestamp'] || row['Date'] || row['DateTime'] || row['Time'] ||
          row['timestamp'] || row['date'] || row['datetime'] || row['time'] ||
          row['__timestamp'];

        let energyValue = 
          row['Energy'] || row['Value'] || row['kWh'] || row['Consumption'] || 
          row['Total Electric Usage (C)'] || row['Electric'] || row['Usage'] ||
          row['energy'] || row['value'] || row['kwh'] || row['consumption'] ||
          row['__energy'];

        // Final per-row fallback: scan cells to find first date-like and first numeric value
        if ((timestampValue === undefined || timestampValue === null) || (energyValue === undefined || energyValue === null)) {
          const entries = Object.entries(row) as [string, any][];
          if (timestampValue === undefined || timestampValue === null) {
            for (const [_, v] of entries) {
              if (v instanceof Date) { timestampValue = v; break; }
              if (typeof v === 'string' && !isNaN(new Date(v).getTime())) { timestampValue = v; break; }
              if (typeof v === 'number' && v > 20000 && v < 60000) {
                const jsDate = new Date(Math.round((v - 25569) * 86400 * 1000));
                if (!isNaN(jsDate.getTime())) { timestampValue = jsDate; break; }
              }
            }
          }
          if (energyValue === undefined || energyValue === null) {
            for (const [k, v] of entries) {
              if (v === timestampValue) continue;
              const num = typeof v === 'number' ? v : (typeof v === 'string' ? parseFloat(v) : NaN);
              if (!isNaN(num)) { energyValue = num; break; }
            }
          }
        }

        if (timestampValue && energyValue !== undefined && energyValue !== null) {
          const timestamp = new Date(timestampValue);
          if (!isNaN(timestamp.getTime()) && !isNaN(parseFloat(energyValue))) {
            await storage.createEnergyRecord({
              timestamp,
              tableNumber,
              year: timestamp.getFullYear(),
              energyValue: parseFloat(energyValue),
              metadata: JSON.stringify({ sheetName, source: 'historian_import' }),
            });
            recordsProcessed++;
          }
        }
      } catch (error) {
        console.error('Error processing historian row:', error);
      }
    }
  }
  return recordsProcessed;
}

// Enhanced schedule file processing
export async function processScheduleFile(workbook: XLSX.WorkBook, storage: IStorage): Promise<number> {
  let recordsProcessed = 0;
  
  for (const sheetName of workbook.SheetNames) {
    const sheet = workbook.Sheets[sheetName];
    const data = XLSX.utils.sheet_to_json(sheet);

    for (const row of data as any[]) {
      try {
        const startTimeValue = 
          row['Start Time'] || row['StartTime'] || row['Begin'] || row['Start'] ||
          row['start_time'] || row['starttime'] || row['begin'];

        const endTimeValue = 
          row['End Time'] || row['EndTime'] || row['End'] || row['Finish'] ||
          row['end_time'] || row['endtime'] || row['end'];

        const activityName = 
          row['Activity'] || row['Event'] || row['Class'] || row['Title'] || 
          row['activity'] || row['event'] || row['class'] || row['title'] ||
          row['Name'] || row['name'] || 'Class Activity';

        const location = row['Location'] || row['Room'] || row['Building'] ||
          row['location'] || row['room'] || row['building'];

        const occupancy = row['Occupancy'] || row['Count'] || row['Enrollment'] ||
          row['occupancy'] || row['count'] || row['enrollment'];

        if (startTimeValue && endTimeValue) {
          const startTime = new Date(startTimeValue);
          const endTime = new Date(endTimeValue);

          if (!isNaN(startTime.getTime()) && !isNaN(endTime.getTime())) {
            await storage.createScheduleActivity({
              startTime,
              endTime,
              activityName,
              location: location || null,
              occupancyCount: occupancy ? parseInt(occupancy) : null,
            });
            recordsProcessed++;
          }
        }
      } catch (error) {
        console.error('Error processing schedule row:', error);
      }
    }
  }
  return recordsProcessed;
}

// Weather file processing with persistence
export async function processWeatherFile(workbook: XLSX.WorkBook, storage: IStorage): Promise<number> {
  let recordsProcessed = 0;
  
  for (const sheetName of workbook.SheetNames) {
    const sheet = workbook.Sheets[sheetName];
    const data = XLSX.utils.sheet_to_json(sheet);

    for (const row of data as any[]) {
      try {
        const timestampValue = 
          row['Timestamp'] || row['Date'] || row['DateTime'] || row['Time'] ||
          row['timestamp'] || row['date'] || row['datetime'];

        const temperature = 
          row['Temperature'] || row['Temp'] || row['temperature'] || row['temp'] ||
          row['Outdoor Temperature'] || row['Outside Temp'];

        const humidity = 
          row['Humidity'] || row['humidity'] || row['Relative Humidity'] || row['RH'];

        if (timestampValue && temperature !== undefined) {
          const timestamp = new Date(timestampValue);
          const temp = parseFloat(temperature);

          if (!isNaN(timestamp.getTime()) && !isNaN(temp)) {
            await storage.createWeatherRecord({
              timestamp,
              temperature: temp,
              humidity: humidity ? parseFloat(humidity) : null,
            });
            recordsProcessed++;
          }
        }
      } catch (error) {
        console.error('Error processing weather row:', error);
      }
    }
  }
  return recordsProcessed;
}

async function getWeatherForTimestamp(timestamp: Date, storage: IStorage): Promise<number> {
  const weather = await storage.getWeatherForDate(timestamp);
  
  if (weather) {
    return weather.temperature;
  }
  
  // Fallback: seasonal simulation
  const month = timestamp.getMonth();
  return 45 + (month * 3) + Math.random() * 10;
}

// Statistical baseline model with multi-factor prediction
export async function trainPredictiveModel(storage: IStorage): Promise<void> {
  try {
    const energyRecords = await storage.getEnergyRecords(1000);
    const scheduleActivities = await storage.getScheduleActivities();

    if (energyRecords.length === 0) {
      console.log('No energy records available for training');
      return;
    }

    // Build comprehensive feature set
    const dataPoints: EnergyDataPoint[] = await Promise.all(
      energyRecords.map(async (record) => {
        const hour = record.timestamp.getHours();
        const dayOfWeek = record.timestamp.getDay();
        const isWeekend = dayOfWeek === 0 || dayOfWeek === 6;
        const occupancy = calculateOccupancy(record.timestamp, scheduleActivities);
        const temperature = await getWeatherForTimestamp(record.timestamp, storage);

        return {
          timestamp: record.timestamp,
          energyValue: record.energyValue,
          hour,
          isWeekend,
          temperature,
          occupancy,
        };
      })
    );

    // Build feature-based baseline model
    const hourlyBaselines = calculateHourlyBaselines(dataPoints);
    const weekdayBaselines = calculateWeekdayBaselines(dataPoints);
    const occupancyImpact = calculateOccupancyImpact(dataPoints);
    const temperatureImpact = calculateTemperatureImpact(dataPoints);

    // Generate predictions
    for (const point of dataPoints) {
      const hourlyBaseline = hourlyBaselines.get(point.hour) || 1000;
      const weekdayFactor = weekdayBaselines.get(point.isWeekend ? 'weekend' : 'weekday') || 1;
      const occupancyFactor = 1 + (point.occupancy || 0) * occupancyImpact;
      const tempFactor = 1 + ((point.temperature || 70) - 70) * temperatureImpact;
      
      const predicted = hourlyBaseline * weekdayFactor * occupancyFactor * tempFactor;
      const residual = point.energyValue - predicted;

      await storage.createPrediction({
        timestamp: point.timestamp,
        predictedEnergy: predicted,
        actualEnergy: point.energyValue,
        residual,
        hour: point.hour,
        isWeekend: point.isWeekend,
        temperature: point.temperature,
        occupancy: point.occupancy,
      });
    }

    console.log(`Trained model on ${dataPoints.length} data points`);
  } catch (error) {
    console.error('Error in predictive model:', error);
    throw error;
  }
}

function calculateOccupancy(timestamp: Date, activities: any[]): number {
  let occupancy = 0;
  for (const activity of activities) {
    const start = new Date(activity.startTime);
    const end = new Date(activity.endTime);
    if (timestamp >= start && timestamp <= end) {
      occupancy += activity.occupancyCount || 25;
    }
  }
  return Math.min(occupancy, 100);
}

function calculateHourlyBaselines(dataPoints: EnergyDataPoint[]): Map<number, number> {
  const hourlyData = new Map<number, number[]>();
  dataPoints.forEach(point => {
    if (!hourlyData.has(point.hour)) hourlyData.set(point.hour, []);
    hourlyData.get(point.hour)!.push(point.energyValue);
  });
  
  const baselines = new Map<number, number>();
  hourlyData.forEach((values, hour) => {
    const sorted = values.slice().sort((a, b) => a - b);
    const median = sorted[Math.floor(sorted.length / 2)];
    baselines.set(hour, median);
  });
  return baselines;
}

function calculateWeekdayBaselines(dataPoints: EnergyDataPoint[]): Map<string, number> {
  const weekdayData: number[] = [];
  const weekendData: number[] = [];
  
  dataPoints.forEach(point => {
    if (point.isWeekend) weekendData.push(point.energyValue);
    else weekdayData.push(point.energyValue);
  });
  
  const weekdayAvg = weekdayData.length > 0 
    ? weekdayData.reduce((sum, val) => sum + val, 0) / weekdayData.length 
    : 1000;
  const weekendAvg = weekendData.length > 0 
    ? weekendData.reduce((sum, val) => sum + val, 0) / weekendData.length 
    : 800;
  
  return new Map([
    ['weekday', 1.0],
    ['weekend', weekdayAvg > 0 ? weekendAvg / weekdayAvg : 0.75],
  ]);
}

function calculateOccupancyImpact(dataPoints: EnergyDataPoint[]): number {
  const validPoints = dataPoints.filter(p => p.occupancy > 0);
  if (validPoints.length < 10) return 0.005;
  
  const avgEnergy = validPoints.reduce((sum, p) => sum + p.energyValue, 0) / validPoints.length;
  const avgOccupancy = validPoints.reduce((sum, p) => sum + p.occupancy, 0) / validPoints.length;
  
  return avgOccupancy > 0 ? (avgEnergy / avgOccupancy) * 0.001 : 0.005;
}

function calculateTemperatureImpact(dataPoints: EnergyDataPoint[]): number {
  const validPoints = dataPoints.filter(p => p.temperature !== undefined);
  if (validPoints.length < 10) return 0.01;
  
  const tempRange = Math.max(...validPoints.map(p => p.temperature)) - 
                    Math.min(...validPoints.map(p => p.temperature));
  
  return tempRange > 0 ? 0.015 : 0.01;
}

// Deterministic anomaly detection
export async function detectAnomalies(storage: IStorage): Promise<void> {
  try {
    const predictions = await storage.getPredictions(200);
    if (predictions.length === 0) return;
    
    const residuals = predictions
      .filter(p => p.residual !== null && p.residual !== undefined)
      .map(p => p.residual!);
    
    if (residuals.length === 0) return;
    
    const mean = residuals.reduce((sum, r) => sum + r, 0) / residuals.length;
    const variance = residuals.reduce((sum, r) => sum + Math.pow(r - mean, 2), 0) / residuals.length;
    const stdDev = Math.sqrt(variance);
    
    const thresholds = {
      low: mean + 1.5 * stdDev,
      medium: mean + 2.0 * stdDev,
      high: mean + 2.5 * stdDev,
      critical: mean + 3.0 * stdDev,
    };
    
    for (const prediction of predictions) {
      if (prediction.residual && prediction.residual > thresholds.low && prediction.residual > 0) {
        const wasteAmount = prediction.residual;
        
        let severity: 'low' | 'medium' | 'high' | 'critical';
        if (wasteAmount >= thresholds.critical) severity = 'critical';
        else if (wasteAmount >= thresholds.high) severity = 'high';
        else if (wasteAmount >= thresholds.medium) severity = 'medium';
        else severity = 'low';
        
        await storage.createAnomaly({
          timestamp: prediction.timestamp,
          actualEnergy: prediction.actualEnergy || 0,
          predictedEnergy: prediction.predictedEnergy,
          wasteAmount,
          severity,
          estimatedCost: wasteAmount * 0.12,
        });
      }
    }

    console.log(`Detected ${await storage.getAnomalies(1000).then(a => a.length)} anomalies`);
  } catch (error) {
    console.error('Error in anomaly detection:', error);
    throw error;
  }
}
