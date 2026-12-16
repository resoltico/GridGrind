package dev.erst.gridgrind.engine.charts.source.fixture;

import dev.erst.gridgrind.engine.charts.ChartAdapter;

/** Negative control for the direction between chart sources and plot adapters. */
public record ArchitectureChartSourceDependsOnPlot(Class<ChartAdapter> plotAdapterType) {}
