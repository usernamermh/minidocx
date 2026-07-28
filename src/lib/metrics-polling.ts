export type MetricsPollingState = {
  enabled: boolean;
  visible: boolean;
  hasDocument: boolean;
};

export function shouldPollMetrics(state: MetricsPollingState): boolean {
  return state.enabled && state.visible && state.hasDocument;
}
