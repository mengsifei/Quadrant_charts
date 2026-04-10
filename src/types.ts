export interface DataPoint {
  [key: string]: any;
}

export interface ChartConfig {
  xAxisKey: string;
  yAxisKey: string;
  labelKey: string;
  categoryKey?: string;
  groupByKeys: string[];
  sizeKey?: string;
  title: string;
}

export interface PointOverride {
  color?: string;
  hidden?: boolean;
}

export interface QuadrantData {
  points: DataPoint[];
  xMean: number;
  yMean: number;
  xLabel: string;
  yLabel: string;
}
