// Engine initialization is separate from each document-operation deadline.
// A cold desktop runtime can take longer than the SDK's five-second default.
export const SDK_STARTUP_TIMEOUT_MS = 30_000;
