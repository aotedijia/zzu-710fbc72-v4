# Synthetic Demo Paper: Adaptive Thermal-Aware Scheduling for Edge Spectroscopy Nodes

## Abstract
We present a synthetic benchmark study evaluating Adaptive Thermal-Aware Scheduling (ATAS) on low-power edge spectroscopy nodes. Across 4 synthetic laboratory workloads, ATAS reduces peak junction temperature by 11.4 C while maintaining 98.6% spectral acquisition throughput compared with a fixed-duty baseline.

## 1. Motivation & Problem Statement
Portable Raman and fluorescence spectrometers operated in field environments suffer thermal drift when continuous acquisition exceeds passive dissipation limits. Fixed-duty throttling degrades signal-to-noise ratio (SNR) during transient events.

## 2. Method Overview
ATAS combines a lightweight 2-state RC thermal observer with event-triggered frame integration. Integration windows expand during low-temperature windows and compress proportionally when predicted junction temperature approaches 62 C.

## 3. Experimental Results (Synthetic Benchmark)
Table 1: Synthetic comparison across 4 workload profiles (n = 30 runs each).
- Fixed-Duty Baseline: Peak Temp 74.2 C, Throughput 84.1%, Mean SNR 26.4 dB
- Reactive Cutoff: Peak Temp 66.8 C, Throughput 91.2%, Mean SNR 28.9 dB
- ATAS (Ours): Peak Temp 62.8 C, Throughput 98.6%, Mean SNR 31.7 dB

Figure 1: Thermal trajectory and SNR retention over a 60-minute continuous field-emulation cycle.

## 4. Limitations & Scope
Current validation uses synthetic thermal-chamber emulation rather than outdoor multi-day deployment; battery aging effects are modeled linearly and left for future hardware trials.
